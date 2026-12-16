# Moving a whole paragraph as a block without the clipboard: Export-HwpBlock (GetTextFile ... 'saveblock')
# and Import-HwpBlock (SetTextFile ... 'insertfile'), in HWP and HWPML2X formats. What shapes the copy keeps,
# whether edited HWPML text goes in, whether shape lists grow, and whether SelectText clamps an overrun end.
# Ledger: references/verified-api.md (Moving blocks without the clipboard).
function Invoke-HwpProbe {
    param($Hwp)
    function Add-ProbeText([string]$Text) {
        $insert = $Hwp.HParameterSet.HInsertText
        $Hwp.HAction.GetDefault('InsertText', $insert.HSet) | Out-Null
        $insert.Text = $Text
        $Hwp.HAction.Execute('InsertText', $insert.HSet) | Out-Null
    }
    function Set-ProbeParagraph([int]$Align) {
        $set = $Hwp.HParameterSet.HParaShape
        $Hwp.HAction.GetDefault('ParagraphShape', $set.HSet) | Out-Null
        $set.AlignType = $Align
        $Hwp.HAction.Execute('ParagraphShape', $set.HSet) | Out-Null
    }
    function Set-ProbeChar([int]$Bold, [int]$Color) {
        $set = $Hwp.HParameterSet.HCharShape
        $Hwp.HAction.GetDefault('CharShape', $set.HSet) | Out-Null
        $set.HSet.SetItem('Bold', $Bold)
        $set.HSet.SetItem('TextColor', $Color)
        $Hwp.HAction.Execute('CharShape', $set.HSet) | Out-Null
    }
    function Get-ProbeState {
        $xml = Read-HwpXmlDocument $Hwp
        [ordered]@{
            charShapes = $xml.SelectNodes('//CHARSHAPELIST/CHARSHAPE').Count
            paraShapes = $xml.SelectNodes('//PARASHAPELIST/PARASHAPE').Count
            paragraphs = @($xml.SelectNodes('//BODY/SECTION/P') | ForEach-Object {
                [ordered]@{
                    text = -join @($_.SelectNodes('./TEXT/CHAR') | ForEach-Object { $_.InnerText })
                    paraShape = $_.GetAttribute('ParaShape')
                    paraShapeContent = ($xml.SelectSingleNode("//PARASHAPELIST/PARASHAPE[@Id='$($_.GetAttribute('ParaShape'))']").OuterXml -replace ' Id="\d+"', '')
                    charShapes = (@($_.SelectNodes('./TEXT')) | ForEach-Object { $_.GetAttribute('CharShape') }) -join ','
                }
            })
        }
    }
    function New-ProbeDocument {
        # Paragraph 0 holds the section/column controls, so the source paragraph is paragraph 1.
        $Hwp.Clear(1) | Out-Null
        Add-ProbeText 'head'
        $Hwp.HAction.Run('BreakPara') | Out-Null
        Set-ProbeParagraph 3
        Set-ProbeChar 1 255
        Add-ProbeText 'red bold '
        Set-ProbeChar 0 16711680
        Add-ProbeText 'blue'
        $Hwp.HAction.Run('BreakPara') | Out-Null
        Set-ProbeParagraph 1
        Set-ProbeChar 0 0
        Add-ProbeText 'target'
    }

    $sentinel = 'hwp-probe-' + [guid]::NewGuid().ToString('N')
    Set-Clipboard -Value $sentinel
    $runs = [ordered]@{}
    foreach ($format in 'HWP', 'HWPML2X') {
        New-ProbeDocument
        $before = Get-ProbeState
        $Hwp.HAction.Run('Cancel') | Out-Null
        if ($format -eq 'HWP') {
            # An end position past the paragraph end is not clamped.
            $overrunReturned = [bool]$Hwp.SelectText(1, 0, 1, 9999)
            $overrunBlock = Get-HwpTextExport $Hwp 'TEXT' 'saveblock'
            $Hwp.HAction.Run('Cancel') | Out-Null
        }
        # Whole paragraph 1, including its paragraph end, inserted at the start of paragraph 2.
        [void]$Hwp.SelectText(1, 0, 2, 0)
        $data = Export-HwpBlock $Hwp $format
        $Hwp.HAction.Run('Cancel') | Out-Null
        if ($format -eq 'HWPML2X') {
            $doc = New-Object Xml.XmlDocument; $doc.PreserveWhitespace = $true; $doc.XmlResolver = $null; $doc.LoadXml($data)
            $doc.SelectSingleNode('/HWPML/BODY/SECTION/P//CHAR').InnerText = 'edited '
            $data = $doc.OuterXml
        }
        [void]$Hwp.SetPos(0, 2, 0)
        Import-HwpBlock $Hwp $data $format
        $after = Get-ProbeState
        $runs[$format] = [ordered]@{ dataStart = $data.Substring(0, [Math]::Min(60, $data.Length)); before = $before; after = $after }
    }
    $clipboardUntouched = ((Get-Clipboard -Raw) -ceq $sentinel)

    $expectedCopy = @{ HWP = 'red bold blue'; HWPML2X = 'edited blue' }
    $checks = [ordered]@{
        overrunEndSelectsNothing = ($overrunBlock -ceq '')
        clipboardUntouched = $clipboardUntouched
    }
    foreach ($format in 'HWP', 'HWPML2X') {
        $b = $runs[$format].before; $a = $runs[$format].after
        $checks["${format}CopyKeepsShapes"] = ($a.paragraphs.Count -eq 4 -and $a.paragraphs[2].text -ceq $expectedCopy[$format] -and
            $a.paragraphs[2].paraShapeContent -ceq $a.paragraphs[1].paraShapeContent -and $a.paragraphs[2].charShapes -ceq $a.paragraphs[1].charShapes)
        $checks["${format}TargetKeptItsShapes"] = ($a.paragraphs[3].text -ceq 'target' -and $a.paragraphs[3].paraShape -ceq $b.paragraphs[2].paraShape)
    }
    # HWPML reuses the source's shape IDs; HWP adds a paragraph shape with the same content under a new ID.
    $ml = $runs['HWPML2X']; $hw = $runs['HWP']
    $checks['HWPML2XReusesShapeIds'] = ($ml.after.paragraphs[2].paraShape -ceq $ml.after.paragraphs[1].paraShape -and
        $ml.after.charShapes -eq $ml.before.charShapes -and $ml.after.paraShapes -eq $ml.before.paraShapes)
    $checks['HWPAddsDuplicateParaShape'] = ($hw.after.paraShapes -eq $hw.before.paraShapes + 1 -and
        $hw.after.paragraphs[2].paraShape -cne $hw.after.paragraphs[1].paraShape)
    return [ordered]@{
        overrunSelectReturned = $overrunReturned
        overrunBlock = $overrunBlock
        hwpParaShapesAdded = $hw.after.paraShapes - $hw.before.paraShapes
        runs = $runs
        checks = $checks
    }
}
