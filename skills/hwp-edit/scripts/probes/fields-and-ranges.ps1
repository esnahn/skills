# PutFieldText / MoveToField on a named cell holding two paragraphs; clearing a cell; deleting
# paragraph ranges with SelectText and MoveSelDocEnd. Ledger: references/verified-api.md
# (PutFieldText and MoveToField; Selecting and deleting ranges).
function Invoke-HwpProbe {
    param($Hwp)
    function Set-Align([int]$Align) { $p = $Hwp.HParameterSet.HParaShape; $Hwp.HAction.GetDefault('ParagraphShape', $p.HSet) | Out-Null; $p.AlignType = $Align; $Hwp.HAction.Execute('ParagraphShape', $p.HSet) | Out-Null }
    function Get-Top { @((Read-HwpXmlDocument $Hwp).SelectNodes('//BODY/SECTION/P') | ForEach-Object { (-join @($_.SelectNodes('./TEXT/CHAR') | ForEach-Object { $_.InnerText })) + $(if ($_.SelectSingleNode('./TEXT/TABLE')) { '[TABLE]' }) }) }
    $out = [ordered]@{}
    foreach ($t in 'p1','p2','p3') { Add-HwpText $Hwp $t; [void]$Hwp.HAction.Run('BreakPara') }
    New-HwpTable $Hwp 1 2
    # Named first cell with a left-aligned then a right-aligned paragraph.
    [void]$Hwp.SetCurFieldName('named', 1, '', '')
    Set-Align 1; Add-HwpText $Hwp 'left'; [void]$Hwp.HAction.Run('BreakPara'); Set-Align 2; Add-HwpText $Hwp 'right'
    [void]$Hwp.HAction.Run('TableRightCell'); Add-HwpText $Hwp 'unnamed'
    $Hwp.PutFieldText('named{{0}}', 'filled')
    $xml = Read-HwpXmlDocument $Hwp
    $cell = $xml.SelectSingleNode("//CELL[@Name='named']")
    $out.afterPutFieldText = @($cell.SelectNodes('./PARALIST/P') | ForEach-Object { (-join @($_.SelectNodes('./TEXT/CHAR') | ForEach-Object { $_.InnerText })) + ' align=' + $xml.SelectSingleNode("//PARASHAPE[@Id='$($_.GetAttribute('ParaShape'))']").GetAttribute('Align') })
    # Clear the unnamed cell: reach it from the named one, select the list, delete, type.
    $out.moveToField = [bool]$Hwp.MoveToField('named{{0}}', $true, $true, $false)
    [void]$Hwp.HAction.Run('TableRightCell')
    $out.clearReturns = @([bool]$Hwp.HAction.Run('MoveListBegin'), [bool]$Hwp.HAction.Run('MoveSelListEnd'), [bool]$Hwp.HAction.Run('Delete'))
    Add-HwpText $Hwp 'replaced'
    $out.secondCell = -join @((Read-HwpXmlDocument $Hwp).SelectNodes("//CELL[@ColAddr='1']//CHAR") | ForEach-Object { $_.InnerText })
    # The same through the helpers (hwp-document.ps1): a wrong expected text throws and leaves the cell alone.
    Enter-HwpCellFromField $Hwp 'named{{0}}' @('TableRightCell')
    $out.listTextWrong = try { Set-HwpListText $Hwp 'not this' 'x'; 'no error' } catch { $_.Exception.Message }
    Enter-HwpCellFromField $Hwp 'named{{0}}' @('TableRightCell')
    Set-HwpListText $Hwp 'replaced' 'helper'
    $out.secondCellByHelper = -join @((Read-HwpXmlDocument $Hwp).SelectNodes("//CELL[@ColAddr='1']//CHAR") | ForEach-Object { $_.InnerText })
    $out.badMove = try { Enter-HwpCellFromField $Hwp 'named{{0}}' @('MoveDocEnd'); 'no error' } catch { $_.Exception.Message }
    # GetFieldText reads a cell field back; some builds end it with U+0002.
    $out.getFieldText = ([string]$Hwp.GetFieldText('named{{0}}')).TrimEnd([char]2)
    $out.topBefore = Get-Top
    # Delete paragraphs 1-2 (p2, p3) with SelectText in the root list.
    [void]$Hwp.HAction.Run('MoveDocBegin')
    $out.selectText = [bool]$Hwp.SelectText(1, 0, 3, 0)
    [void]$Hwp.HAction.Run('Delete')
    $out.topAfterSelectText = Get-Top
    # From the end of paragraph 0, select to the document end and delete: no empty paragraph remains.
    [void]$Hwp.HAction.Run('MoveDocBegin'); [void]$Hwp.SelectText(1, 0, 1, 0)
    $out.moveLeftToPreviousEnd = [bool]$Hwp.HAction.Run('MoveLeft')
    [void]$Hwp.HAction.Run('MoveSelDocEnd'); [void]$Hwp.HAction.Run('Delete')
    $out.topAfterDocEndDelete = Get-Top
    $out.checks = [ordered]@{
        putFieldTextLeavesOneParagraphWithLastShape = ((@($out.afterPutFieldText) -join '|') -ceq 'filled align=Right')
        moveToFieldReturned = $out.moveToField
        cellClearedAndRetyped = ($out.secondCell -ceq 'replaced')
        helperRewritesCell = ($out.secondCellByHelper -ceq 'helper')
        helperRefusesWrongText = ($out.listTextWrong -like '*holds `[replaced`]*')
        helperRefusesNonCellMove = ($out.badMove -like '*not a cell move*')
        getFieldTextReadsCell = ($out.getFieldText -ceq 'filled')
        selectTextDeletesWholeParagraphs = ((@($out.topAfterSelectText) -join '|') -ceq 'p1|[TABLE]|')
        deleteToDocEndLeavesNoEmptyParagraph = ((@($out.topAfterDocEndDelete) -join '|') -ceq 'p1')
    }
    return $out
}
