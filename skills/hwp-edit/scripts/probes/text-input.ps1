# InsertText, BreakLine, BreakPara, BreakPage: what each produces in the document structure.
# Ledger: references/verified-api.md (Text input and breaks).
function Invoke-HwpProbe {
    param($Hwp)
    Add-HwpText $Hwp 'first'
    $line = $Hwp.HAction.Run('BreakLine')
    Add-HwpText $Hwp 'second'
    $para = $Hwp.HAction.Run('BreakPara')
    Add-HwpText $Hwp 'third'
    $fixed = $Hwp.HAction.Run('InsertFixedWidthSpace')
    $nonBreaking = $Hwp.HAction.Run('InsertNonBreakingSpace')
    $page = $Hwp.HAction.Run('BreakPage')
    Add-HwpText $Hwp 'fourth'

    $paragraphs = @((Read-HwpXmlDocument $Hwp).SelectNodes('//BODY/SECTION/P'))
    $plain = Get-HwpTextExport $Hwp 'TEXT' ''
    return [ordered]@{
        runReturned = [ordered]@{ BreakLine = [bool]$line; BreakPara = [bool]$para; InsertFixedWidthSpace = [bool]$fixed; InsertNonBreakingSpace = [bool]$nonBreaking; BreakPage = [bool]$page }
        paragraphs = @($paragraphs | ForEach-Object {
            [ordered]@{
                text = (-join @($_.SelectNodes('./TEXT/CHAR') | ForEach-Object { foreach ($n in $_.ChildNodes) { if ($n.NodeType -eq 'Element') { "<$($n.Name)>" } else { $n.Value } } }))
                lineBreaks = $_.SelectNodes('.//LINEBREAK').Count
                pageBreakAttribute = $_.GetAttribute('PageBreak')
            }
        })
        pageCount = [int]$Hwp.PageCount
        plainText = $plain
        checks = [ordered]@{
            everyRunReturned = ([bool]$line -and [bool]$para -and [bool]$fixed -and [bool]$nonBreaking -and [bool]$page)
            breakLineStaysInParagraph = ($paragraphs.Count -eq 3 -and $paragraphs[0].SelectNodes('.//LINEBREAK').Count -eq 1)
            textExportDropsLineBreak = ($plain -like 'firstsecond*')
            specialSpacesAreElements = ($paragraphs.Count -eq 3 -and $null -ne $paragraphs[1].SelectSingleNode('.//FWSPACE') -and $null -ne $paragraphs[1].SelectSingleNode('.//NBSPACE'))
            breakPageMarksParagraph = ($paragraphs.Count -eq 3 -and $paragraphs[2].GetAttribute('PageBreak') -ceq 'true' -and [int]$Hwp.PageCount -eq 2)
        }
    }
}
