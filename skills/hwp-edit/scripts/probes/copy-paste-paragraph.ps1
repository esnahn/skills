# Copying a whole paragraph and pasting it before another: what shapes the copy keeps, how often Copy
# needs a retry, and whether SelectText clamps an end position past the paragraph end.
# Ledger: references/verified-api.md (Copying and pasting paragraphs).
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
    function Set-ProbeBold([int]$Bold) {
        $set = $Hwp.HParameterSet.HCharShape
        $Hwp.HAction.GetDefault('CharShape', $set.HSet) | Out-Null
        $set.HSet.SetItem('Bold', $Bold)
        $Hwp.HAction.Execute('CharShape', $set.HSet) | Out-Null
    }
    function Copy-ProbeBlock([int]$Attempts) {
        # Returns the attempt on which Copy returned True, or 0.
        for ($i = 1; $i -le $Attempts; $i++) {
            if ([bool]$Hwp.HAction.Run('Copy')) { return $i }
            Start-Sleep -Milliseconds 300
        }
        return 0
    }
    function Get-ProbeParagraphs {
        $xml = Read-HwpXmlDocument $Hwp
        @($xml.SelectNodes('//BODY/SECTION/P') | ForEach-Object {
            $runs = @($_.SelectNodes('./TEXT'))
            $shape = $xml.SelectSingleNode("//CHARSHAPELIST/CHARSHAPE[@Id='$($runs[0].GetAttribute('CharShape'))']")
            $para = $xml.SelectSingleNode("//PARASHAPELIST/PARASHAPE[@Id='$($_.GetAttribute('ParaShape'))']")
            [ordered]@{
                text = -join @($_.SelectNodes('./TEXT/CHAR') | ForEach-Object { $_.InnerText })
                paraShape = $_.GetAttribute('ParaShape')
                align = $para.GetAttribute('Align')
                charShape = $runs[0].GetAttribute('CharShape')
                bold = ($null -ne $shape.SelectSingleNode('./BOLD'))
            }
        })
    }

    # Paragraph 0 holds the section/column controls, so the source paragraph is paragraph 1.
    Add-ProbeText 'head'
    $Hwp.HAction.Run('BreakPara') | Out-Null
    Set-ProbeParagraph 3
    Set-ProbeBold 1
    Add-ProbeText 'source'
    $Hwp.HAction.Run('BreakPara') | Out-Null
    Set-ProbeParagraph 1
    Set-ProbeBold 0
    Add-ProbeText 'target'
    $before = @(Get-ProbeParagraphs)

    # An end position past the paragraph end is not clamped.
    $Hwp.HAction.Run('Cancel') | Out-Null
    $overrunReturned = [bool]$Hwp.SelectText(1, 0, 1, 9999)
    $overrunBlock = Get-HwpTextExport $Hwp 'TEXT' 'saveblock'
    $Hwp.HAction.Run('Cancel') | Out-Null

    # Whole paragraph 1, including its paragraph end, pasted at the start of paragraph 2.
    $selectReturned = [bool]$Hwp.SelectText(1, 0, 2, 0)
    $block = Get-HwpTextExport $Hwp 'TEXT' 'saveblock'
    $copyAttempt = Copy-ProbeBlock 5
    $Hwp.HAction.Run('Cancel') | Out-Null
    $setPosReturned = [bool]$Hwp.SetPos(0, 2, 0)
    $pasteReturned = [bool]$Hwp.HAction.Run('Paste')
    $after = @(Get-ProbeParagraphs)

    return [ordered]@{
        overrunSelectReturned = $overrunReturned
        overrunBlock = $overrunBlock
        selectReturned = $selectReturned
        block = $block
        copySucceededOnAttempt = $copyAttempt
        setPosReturned = $setPosReturned
        pasteReturned = $pasteReturned
        before = $before
        after = $after
        checks = [ordered]@{
            overrunEndSelectsNothing = ($overrunBlock -ceq '')
            blockIsWholeParagraph = ($block.TrimEnd("`r", "`n") -ceq 'source')
            copySucceeded = ($copyAttempt -gt 0)
            pasteReturned = $pasteReturned
            copyMatchesSourceShapes = ($after.Count -eq 4 -and $after[2].text -ceq 'source' -and
                $after[2].paraShape -ceq $after[1].paraShape -and $after[2].charShape -ceq $after[1].charShape)
            targetKeptItsShapes = ($after.Count -eq 4 -and $after[3].text -ceq 'target' -and $after[3].paraShape -ceq $before[2].paraShape)
        }
    }
}
