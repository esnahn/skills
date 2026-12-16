# Measuring a wrapped paragraph's laid-out lines through the caret (Measure-HwpParagraphLines:
# MoveLineEnd, MoveLineDown, MoveLineBegin, GetPosBySet): line count, line boundaries, last-line ratio.
# Ledger: references/verified-api.md (Measuring laid-out lines).
function Invoke-HwpProbe {
    param($Hwp)
    function Add-ProbeText([string]$Text) {
        $insert = $Hwp.HParameterSet.HInsertText
        $Hwp.HAction.GetDefault('InsertText', $insert.HSet) | Out-Null
        $insert.Text = $Text
        $Hwp.HAction.Execute('InsertText', $insert.HSet) | Out-Null
    }
    # Paragraph 0 holds the section/column controls; the measured paragraphs are 1 and 2.
    Add-ProbeText 'head'
    $Hwp.HAction.Run('BreakPara') | Out-Null
    $long = ('가나다라마바사아자차카타파하 ' * 12).Trim() + ' 끝'
    Add-ProbeText $long
    $Hwp.HAction.Run('BreakPara') | Out-Null
    Add-ProbeText 'one line'
    $Hwp.HAction.Run('BreakPara') | Out-Null
    Add-ProbeText 'tail'

    $wrapped = Measure-HwpParagraphLines $Hwp 1
    $single = Measure-HwpParagraphLines $Hwp 2
    $joined = -join @($wrapped.lines | ForEach-Object { $_.text })
    $contiguous = $true
    for ($i = 1; $i -lt $wrapped.lineCount; $i++) { if ($wrapped.lines[$i].begin -ne $wrapped.lines[$i - 1].end) { $contiguous = $false } }
    return [ordered]@{
        textLength = $long.Length
        wrapped = $wrapped
        single = $single
        checks = [ordered]@{
            wrappedHasSeveralLines = ($wrapped.lineCount -ge 3)
            linesAreContiguous = $contiguous
            linesCoverParagraph = ($wrapped.lines[0].begin -eq 0 -and $wrapped.lines[$wrapped.lineCount - 1].end -eq $long.Length)
            linesJoinToText = ($joined -ceq $long)
            lastLineIsTheEnd = ($wrapped.lines[$wrapped.lineCount - 1].text -ceq '끝')
            shortLastLineRatio = ($null -ne $wrapped.lastLineRatio -and $wrapped.lastLineRatio -lt 0.1)
            singleLine = ($single.lineCount -eq 1 -and $null -eq $single.lastLineRatio -and $single.lines[0].text -ceq 'one line')
        }
    }
}
