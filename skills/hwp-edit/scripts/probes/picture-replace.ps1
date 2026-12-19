# Replacing a picture in place: walk the control list (HeadCtrl, Next, CtrlID), take the picture's anchor
# (GetAnchorPos), delete it (DeleteCtrl), insert a new picture at the anchor (SetPos, InsertPicture), and
# copy the old placement items onto it. Also records that assigning the old Properties set whole brings
# the old image back.
# Ledger: references/verified-api.md (Replacing a picture in place).
function Invoke-HwpProbe {
    param($Hwp)
    Add-Type -AssemblyName System.Drawing
    function Add-ProbeText([string]$Text) { $s = $Hwp.HParameterSet.HInsertText; $Hwp.HAction.GetDefault('InsertText', $s.HSet) | Out-Null; $s.Text = $Text; $Hwp.HAction.Execute('InsertText', $s.HSet) | Out-Null }
    function New-ProbePng([string]$Name, [int]$Red, [int]$Green, [int]$Blue) {
        $path = Join-Path ([IO.Path]::GetTempPath()) ("hwp-probe-$Name-" + [Guid]::NewGuid().ToString('N') + '.png')
        $bitmap = [Drawing.Bitmap]::new(200, 50); $canvas = [Drawing.Graphics]::FromImage($bitmap); $canvas.Clear([Drawing.Color]::FromArgb($Red, $Green, $Blue)); $canvas.Dispose()
        $bitmap.Save($path, [Drawing.Imaging.ImageFormat]::Png); $bitmap.Dispose()
        return $path
    }
    function Set-ProbeProps($Ctrl, [hashtable]$Items) { $p = $Ctrl.Properties; foreach ($k in $Items.Keys) { $p.SetItem($k, $Items[$k]) }; $Ctrl.Properties = $p }
    function Get-ProbePictureXml {
        # One entry per picture, keyed by size: placement and a short hash of its image data.
        $xml = Read-HwpXmlDocument $Hwp
        $sha = [Security.Cryptography.SHA256]::Create()
        $map = [ordered]@{}
        foreach ($pic in $xml.SelectNodes('//PICTURE')) {
            $size = $pic.SelectSingleNode('./SHAPEOBJECT/SIZE'); $pos = $pic.SelectSingleNode('./SHAPEOBJECT/POSITION')
            $bin = $pic.SelectSingleNode('.//IMAGE').GetAttribute('BinItem'); $data = $xml.SelectSingleNode("//BINDATA[@Id='$bin']")
            $map["$($size.GetAttribute('Width'))x$($size.GetAttribute('Height'))"] = [ordered]@{
                placement = "$($pos.GetAttribute('TreatAsChar'))|$($pos.GetAttribute('VertRelTo'))/$($pos.GetAttribute('VertOffset'))|$($pos.GetAttribute('HorzRelTo'))/$($pos.GetAttribute('HorzOffset'))"
                data = if ($null -ne $data) { [Convert]::ToHexString($sha.ComputeHash([Text.Encoding]::ASCII.GetBytes($data.InnerText))).Substring(0, 12) } else { 'none' }
            }
        }
        return $map
    }
    function Get-ProbePictures {
        $list = [Collections.Generic.List[object]]::new()
        $ctrl = $Hwp.HeadCtrl
        while ($null -ne $ctrl) {
            if ([string]$ctrl.CtrlID -ceq 'gso') {
                $anchor = $ctrl.GetAnchorPos(0); $props = $ctrl.Properties
                $list.Add([pscustomobject]@{ Ctrl = $ctrl; List = [int]$anchor.Item('List'); Para = [int]$anchor.Item('Para'); Pos = [int]$anchor.Item('Pos')
                    Size = "$($props.Item('Width'))x$($props.Item('Height'))" })
            }
            $ctrl = $ctrl.Next
        }
        return ,$list.ToArray()
    }
    $placementItems = 'TreatAsChar', 'AffectsLine', 'VertRelTo', 'VertAlign', 'VertOffset', 'HorzRelTo', 'HorzAlign', 'HorzOffset', 'FlowWithText', 'AllowOverlap',
        'WidthRelTo', 'Width', 'HeightRelTo', 'Height', 'ProtectSize', 'TextWrap', 'TextFlow', 'OutsideMarginLeft', 'OutsideMarginRight', 'OutsideMarginTop', 'OutsideMarginBottom'
    $blue = New-ProbePng 'blue' 70 130 180; $pink = New-ProbePng 'pink' 244 143 177
    $out = [ordered]@{}
    try {
        # A: inline in the first paragraph; B: floating in the second; C: inline in a table cell.
        Add-ProbeText 'inline '
        $a = $Hwp.InsertPicture($blue, $true, 0, $false, $false, 0, 0, 0); Set-ProbeProps $a @{ Width = 15000; Height = 3750; TreatAsChar = 1 }
        $Hwp.HAction.Run('BreakPara') | Out-Null; Add-ProbeText 'floating '
        $b = $Hwp.InsertPicture($blue, $true, 0, $false, $false, 0, 0, 0)
        Set-ProbeProps $b @{ Width = 9000; Height = 3000; TreatAsChar = 0; VertRelTo = 2; VertOffset = 500; HorzRelTo = 2; HorzOffset = 1000; TextWrap = 1 }
        $Hwp.HAction.Run('BreakPara') | Out-Null
        $create = $Hwp.HParameterSet.HTableCreation
        $Hwp.HAction.GetDefault('TableCreate', $create.HSet) | Out-Null
        $create.Rows = 1; $create.Cols = 1; $create.TableProperties.TreatAsChar = 1
        $Hwp.HAction.Execute('TableCreate', $create.HSet) | Out-Null
        $c = $Hwp.InsertPicture($blue, $true, 0, $false, $false, 0, 0, 0); Set-ProbeProps $c @{ Width = 6000; Height = 6000; TreatAsChar = 1 }

        $before = Get-ProbePictureXml
        $pictures = Get-ProbePictures
        $out.before = $before
        $out.anchors = @($pictures | ForEach-Object { "$($_.Size) at $($_.List)/$($_.Para)/$($_.Pos)" })

        # Replace each, last first: B and C by copying placement items, A by assigning the old set whole.
        $returns = [ordered]@{}
        foreach ($p in @($pictures | Sort-Object List, Para, Pos -Descending)) {
            $props = $p.Ctrl.Properties
            $deleted = [bool]$Hwp.DeleteCtrl($p.Ctrl)
            $moved = [bool]$Hwp.SetPos($p.List, $p.Para, $p.Pos)
            $new = $Hwp.InsertPicture($pink, $true, 0, $false, $false, 0, 0, 0)
            if ($p.Size -ceq '15000x3750') {
                $new.Properties = $props
            } else {
                $newProps = $new.Properties
                foreach ($item in $placementItems) { $newProps.SetItem($item, $props.Item($item)) }
                $new.Properties = $newProps
            }
            $returns[$p.Size] = "deleteCtrl=$deleted setPos=$moved newCtrlId=$([string]$new.CtrlID)"
        }
        $out.returns = $returns
        $after = Get-ProbePictureXml
        $out.after = $after
        $picturesAfter = Get-ProbePictures
        $out.anchorsAfter = @($picturesAfter | ForEach-Object { "$($_.Size) at $($_.List)/$($_.Para)/$($_.Pos)" })

        $out.checks = [ordered]@{
            threePicturesFound = ($pictures.Count -eq 3)
            cellPictureAnchoredInItsCell = (@($pictures | Where-Object { $_.Size -ceq '6000x6000' -and $_.List -gt 0 }).Count -eq 1)
            deleteAndSetPosReturnTrue = (@($returns.Values | Where-Object { $_ -notlike 'deleteCtrl=True setPos=True newCtrlId=gso' }).Count -eq 0)
            anchorsKept = ((@($out.anchors) -join ';') -ceq (@($out.anchorsAfter) -join ';'))
            placementKept = (@($before.Keys | Where-Object { -not $after.Contains($_) -or $after[$_].placement -cne $before[$_].placement }).Count -eq 0)
            floatingStaysFloating = ($after['9000x3000'].placement -ceq 'false|Para/500|Column/1000')
            itemCopyGivesNewImage = ($after['9000x3000'].data -cne $before['9000x3000'].data -and $after['6000x6000'].data -cne $before['6000x6000'].data)
            wholeSetBringsOldImageBack = ($after['15000x3750'].data -ceq $before['15000x3750'].data)
        }
    } finally { Remove-Item -LiteralPath $blue, $pink -ErrorAction SilentlyContinue }
    return $out
}
