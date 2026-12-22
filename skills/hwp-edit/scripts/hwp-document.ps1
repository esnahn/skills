# Document helpers: the only commands a task script or probe has besides $Hwp itself. New-HwpTaskModule
# (hancom-session.ps1) loads this file into their module, and task-lint rejects any other command of the
# skill's scripts. Self-contained: it uses nothing from hancom-session.ps1, which dot-sources it for the
# runners. Read text and HWPML back, measure laid-out lines, select a paragraph's text, move blocks, and
# the edits recorded in references/verified-api.md: type text, replace all, enter and rewrite a cell,
# replace pictures, make a table. Each throws when its check fails, so a task script stops at the first
# surprise. Helpers that return several items write them to the pipeline: wrap a call in @(...).
Set-StrictMode -Version Latest

function Add-HwpText($Hwp, [string]$Text) {
    # Types $Text at the caret (InsertText), taking the character shape there. One paragraph's text: break
    # paragraphs with $Hwp.HAction.Run('BreakPara').
    $set = $Hwp.HParameterSet.HInsertText
    $Hwp.HAction.GetDefault('InsertText', $set.HSet) | Out-Null
    $set.Text = $Text
    $Hwp.HAction.Execute('InsertText', $set.HSet) | Out-Null
}

function Get-HwpDocumentText($Hwp) {
    # The whole document's text (TEXT export, numeric references decoded). Inline elements such as line
    # breaks are dropped, so text on either side runs together.
    return ConvertFrom-HwpTextReference (Get-HwpTextExport $Hwp 'TEXT' '')
}

function Get-HwpTextCount([string]$Text, [string]$Find) {
    # How many times $Find occurs in $Text (case-sensitive, not overlapping).
    if (-not $Find) { throw 'Get-HwpTextCount: Find must not be empty.' }
    return ([regex]::Matches($Text, [regex]::Escape($Find))).Count
}

function Invoke-HwpReplaceAll($Hwp, [string]$Find, [string]$With, [int]$Expected) {
    # Replaces every occurrence of $Find in the document with $With (AllReplace over the whole document),
    # after confirming the document holds exactly $Expected occurrences, and confirms afterwards that they
    # are gone (AllReplace's return value follows the caret, not the result). Throws on either count.
    $before = Get-HwpTextCount (Get-HwpDocumentText $Hwp) $Find
    if ($before -ne $Expected) { throw "Invoke-HwpReplaceAll: [$Find] occurs $before times, expected $Expected." }
    if ($Expected -eq 0) { return }
    $set = $Hwp.HParameterSet.HFindReplace
    $Hwp.HAction.GetDefault('AllReplace', $set.HSet) | Out-Null
    $set.FindString = $Find; $set.ReplaceString = $With; $set.IgnoreMessage = 1; $set.Direction = 2
    $Hwp.HAction.Execute('AllReplace', $set.HSet) | Out-Null
    $left = Get-HwpTextCount (Get-HwpDocumentText $Hwp) $Find
    $fromWith = if ($With) { $Expected * (Get-HwpTextCount $With $Find) } else { 0 }
    if ($left -ne $fromWith) { throw "Invoke-HwpReplaceAll: [$Find] still occurs $left times after replacing." }
}

function Enter-HwpCellFromField($Hwp, [string]$Field, [string[]]$Moves = @()) {
    # Puts the caret in the cell named $Field ('<name>{{n}}', MoveToField), then takes each move in turn to
    # reach an unnamed neighbour: TableLowerCell, TableUpperCell, TableRightCell, TableLeftCell. A merged
    # cell is entered again on each row it spans (verified-api.md, Cell navigation and merging).
    $allowed = 'TableLowerCell', 'TableUpperCell', 'TableRightCell', 'TableLeftCell'
    foreach ($move in $Moves) { if ($move -cnotin $allowed) { throw "Enter-HwpCellFromField: $move is not a cell move ($($allowed -join ', '))." } }
    if (-not $Hwp.MoveToField($Field, $true, $true, $false)) { throw "Enter-HwpCellFromField: field $Field not found." }
    foreach ($move in $Moves) { if (-not $Hwp.HAction.Run($move)) { throw "Enter-HwpCellFromField: $move failed from $Field." } }
}

function Set-HwpListText($Hwp, [string]$Expected, [string]$Text) {
    # With the caret in a cell (or any list), replaces the list's whole text with $Text after confirming it
    # is $Expected (line breaks ignored, numeric references decoded); throws, changing nothing, when it is
    # not. The new text takes the list's first character shape. $Text is one paragraph's text.
    $Hwp.HAction.Run('Cancel') | Out-Null
    $Hwp.HAction.Run('MoveListBegin') | Out-Null
    $Hwp.HAction.Run('MoveSelListEnd') | Out-Null
    $got = ConvertFrom-HwpTextReference ((Get-HwpTextExport $Hwp 'TEXT' 'saveblock') -replace "[`r`n]", '')
    if ($got -cne ($Expected -replace "[`r`n]", '')) {
        $Hwp.HAction.Run('Cancel') | Out-Null
        throw "Set-HwpListText: the list holds [$got], expected [$Expected]."
    }
    if ($got) { $Hwp.HAction.Run('Delete') | Out-Null } else { $Hwp.HAction.Run('Cancel') | Out-Null }
    if ($Text) { Add-HwpText $Hwp $Text }
}

function Get-HwpDrawingObjects($Hwp) {
    # The document's drawing objects (CtrlID 'gso': pictures and other drawn shapes alike), in document
    # order, cells included: Ctrl, List, Para, Pos (its anchor, GetAnchorPos), Width, Height and Size
    # ('<Width>x<Height>', HWPUNIT), which matches the SIZE of the PICTURE elements in Read-HwpXmlDocument.
    $ctrl = $Hwp.HeadCtrl
    while ($null -ne $ctrl) {
        if ([string]$ctrl.CtrlID -ceq 'gso') {
            $anchor = $ctrl.GetAnchorPos(0); $props = $ctrl.Properties
            [pscustomobject]@{ Ctrl = $ctrl; List = [int]$anchor.Item('List'); Para = [int]$anchor.Item('Para'); Pos = [int]$anchor.Item('Pos')
                Width = [int]$props.Item('Width'); Height = [int]$props.Item('Height'); Size = "$($props.Item('Width'))x$($props.Item('Height'))" }
        }
        $ctrl = $ctrl.Next
    }
}

function Set-HwpPicture($Hwp, $Object, [string]$Path) {
    # Replaces the picture $Object (from Get-HwpDrawingObjects) with the image file $Path in place: same
    # anchor, size and placement (inline or floating, offsets, wrapping, outside margins). Replace several
    # last first (Sort-Object List, Para, Pos -Descending), or read the list again after each.
    if (-not [IO.File]::Exists($Path)) { throw "Set-HwpPicture: no image file $Path." }
    $old = $Object.Ctrl.Properties
    if (-not $Hwp.DeleteCtrl($Object.Ctrl)) { throw "Set-HwpPicture: could not delete the $($Object.Size) object." }
    if (-not $Hwp.SetPos($Object.List, $Object.Para, $Object.Pos)) { throw "Set-HwpPicture: could not return to $($Object.List)/$($Object.Para)/$($Object.Pos)." }
    $new = $Hwp.InsertPicture($Path, $true, 0, $false, $false, 0, 0, 0)
    if ($null -eq $new) { throw "Set-HwpPicture: InsertPicture returned nothing for $Path." }
    # Item by item: assigning the old Properties whole brings the old image back too.
    $props = $new.Properties
    foreach ($item in 'TreatAsChar', 'AffectsLine', 'VertRelTo', 'VertAlign', 'VertOffset', 'HorzRelTo', 'HorzAlign', 'HorzOffset', 'FlowWithText',
        'AllowOverlap', 'WidthRelTo', 'Width', 'HeightRelTo', 'Height', 'ProtectSize', 'TextWrap', 'TextFlow',
        'OutsideMarginLeft', 'OutsideMarginRight', 'OutsideMarginTop', 'OutsideMarginBottom') { $props.SetItem($item, $old.Item($item)) }
    $new.Properties = $props
}

function New-HwpTable($Hwp, [int]$Rows, [int]$Cols) {
    # A table of $Rows x $Cols default-size cells, treated as a character, at the caret, which ends in the
    # first cell; $Hwp.HAction.Run('MoveDocEnd') leaves it. Set column widths and row heights through the
    # action-object route instead (verified-api.md, TableCreate).
    $set = $Hwp.HParameterSet.HTableCreation
    $Hwp.HAction.GetDefault('TableCreate', $set.HSet) | Out-Null
    $set.Rows = $Rows; $set.Cols = $Cols; $set.TableProperties.TreatAsChar = 1
    if (-not $Hwp.HAction.Execute('TableCreate', $set.HSet)) { throw "New-HwpTable: TableCreate failed ($Rows x $Cols)." }
}
function Get-HwpTextExport($Hwp, [string]$Format, [string]$Option = '') {
    # GetTextFile exports to a non-HWP format. On a document that has used
    # 변경 내용 추적, Hancom first asks "선택한 파일 형식으로 저장할까요?" [저장(Y)/취소(N)],
    # which blocks a hidden automation process. The export is read-only, so answer
    # that one prompt with Yes/OK for the duration of the call and restore the mode.
    $old = $Hwp.SetMessageBoxMode(0x10010)
    try { return [string]$Hwp.GetTextFile($Format, $Option) }
    finally { [void]$Hwp.SetMessageBoxMode($old) }
}

function Get-HwpTextWidth([string]$Text) {
    # Rough width in full-width character units: Hangul, CJK and other wide characters 1, the rest 0.5.
    $width = 0.0
    foreach ($ch in $Text.ToCharArray()) {
        $c = [int]$ch
        $wide = ($c -ge 0x1100 -and $c -le 0x11FF) -or ($c -ge 0x2E80 -and $c -le 0xA4CF) -or ($c -ge 0xAC00 -and $c -le 0xD7A3) -or
            ($c -ge 0xF900 -and $c -le 0xFAFF) -or ($c -ge 0xFE30 -and $c -le 0xFE4F) -or ($c -ge 0xFF00 -and $c -le 0xFF60) -or ($c -ge 0xFFE0 -and $c -le 0xFFE6)
        $width += $(if ($wide) { 1.0 } else { 0.5 })
    }
    return $width
}

function Measure-HwpParagraphLines($Hwp, [int]$Para, [int]$List = 0) {
    # The laid-out lines of paragraph $Para in list $List (0 = body; for a cell, take List from
    # $Hwp.GetPosBySet() with the caret in it). Walks the caret line by line (MoveLineEnd, MoveLineDown,
    # MoveLineBegin) and returns each line's start/end position and text, the rough width of each line
    # (Get-HwpTextWidth), and lastLineRatio = last line width / widest line, for finding a short last line.
    # Moves the caret and clears any selection.
    $Hwp.HAction.Run('Cancel') | Out-Null
    if (-not $Hwp.SetPos($List, $Para, 0)) { throw "SetPos($List, $Para, 0) failed." }
    # First the line boundaries by caret alone (a position at a line end is also the next line's start,
    # so the caret is never set back to one), then each line's text by selection.
    $bounds = New-Object System.Collections.Generic.List[int[]]
    for ($i = 0; $i -lt 500; $i++) {
        $begin = [int]$Hwp.GetPosBySet().Item('Pos')
        $Hwp.HAction.Run('MoveLineEnd') | Out-Null
        $at = $Hwp.GetPosBySet()
        if ([int]$at.Item('List') -ne $List -or [int]$at.Item('Para') -ne $Para) { break }
        $bounds.Add([int[]]@($begin, [int]$at.Item('Pos')))
        if (-not $Hwp.HAction.Run('MoveLineDown')) { break }
        $Hwp.HAction.Run('MoveLineBegin') | Out-Null
        $at = $Hwp.GetPosBySet()
        if ([int]$at.Item('List') -ne $List -or [int]$at.Item('Para') -ne $Para -or [int]$at.Item('Pos') -le $begin) { break }
    }
    $lines = foreach ($b in $bounds) {
        $text = ''
        if ($b[1] -gt $b[0]) {
            $Hwp.HAction.Run('Cancel') | Out-Null
            [void]$Hwp.SelectText($Para, $b[0], $Para, $b[1])
            $text = ConvertFrom-HwpTextReference ((Get-HwpTextExport $Hwp 'TEXT' 'saveblock') -replace "[`r`n]", '')
        }
        [ordered]@{ begin = $b[0]; end = $b[1]; text = $text; width = (Get-HwpTextWidth $text.TrimEnd()) }
    }
    $Hwp.HAction.Run('Cancel') | Out-Null
    $lines = @($lines)
    $summary = Get-HwpLineSummary @($lines | ForEach-Object { $_.text })
    return [ordered]@{ list = $List; para = $Para; lineCount = $lines.Count; lastLineRatio = $summary.lastLineRatio; lines = $lines }
}

function Get-HwpLineSummary([string[]]$Lines) {
    # lineCount, lastLineRatio (last line width / widest line, by Get-HwpTextWidth of each line without
    # trailing spaces; null for one line) and lastLine. Measure-HwpParagraphLines and Inspect both use it.
    $widths = @(foreach ($line in $Lines) { Get-HwpTextWidth $line.TrimEnd() })
    $widest = 0.0; foreach ($w in $widths) { if ($w -gt $widest) { $widest = $w } }
    $ratio = if ($Lines.Count -ge 2 -and $widest -gt 0) { [Math]::Round($widths[$widths.Count - 1] / $widest, 3) } else { $null }
    return [ordered]@{ lineCount = $Lines.Count; lastLineRatio = $ratio; lastLine = $(if ($Lines.Count) { $Lines[$Lines.Count - 1] } else { '' }) }
}

function Export-HwpBlock($Hwp, [string]$Format = 'HWPML2X') {
    # The selected block as a document string: 'HWPML2X' (XML text that can be edited) or 'HWP' (base64).
    # Unlike Copy/Paste it does not touch the system clipboard. Insert it with Import-HwpBlock.
    $data = Get-HwpTextExport $Hwp $Format 'saveblock'
    if ([string]::IsNullOrEmpty($data)) { throw 'Export-HwpBlock: no block is selected.' }
    return $data
}

function Import-HwpBlock($Hwp, [string]$Data, [string]$Format = 'HWPML2X') {
    # Inserts a block from Export-HwpBlock at the caret; its paragraphs keep their paragraph and
    # character shapes (existing shape IDs are reused).
    if ([int]$Hwp.SetTextFile($Data, $Format, 'insertfile') -ne 1) { throw "Import-HwpBlock: SetTextFile($Format) failed." }
}

function ConvertFrom-HwpTextReference([string]$Text) {
    # The TEXT export writes some characters as numeric references ("•" as "&#8226;"); restore them. One
    # beyond U+FFFF comes as its two UTF-16 halves ("&#56192;&#56619;", Hancom's own "(인)" mark), so each
    # reference up to 65535 becomes one UTF-16 unit. A number that is no character stays as it is.
    return [regex]::Replace($Text, '&#(\d{1,7});', {
        param($m)
        $code = [int]$m.Groups[1].Value
        if ($code -le 0xFFFF) { [string][char]$code } elseif ($code -le 0x10FFFF) { [char]::ConvertFromUtf32($code) } else { $m.Value }
    })
}

function Read-HwpXmlDocument($Hwp) {
    # The open document as HWPML; task scripts and probes read shapes and structure back from it.
    $xml = New-Object Xml.XmlDocument
    $xml.PreserveWhitespace = $true
    $xml.XmlResolver = $null
    $xml.LoadXml((Get-HwpTextExport $Hwp 'HWPML2X' ''))
    return ,$xml
}

function Select-HwpParagraphText($Hwp, [int]$Para, [string]$Expected, [int]$Start = 0, [int]$MaxExtra = 8) {
    # Selects paragraph $Para of the current list from $Start to the end of its text and returns the end
    # position. Inline elements such as <LINEBREAK/> take a position but are missing from HWPML CHAR text,
    # so try the text length plus 0..MaxExtra and keep the block whose text, line breaks removed, matches.
    # The export of a block from position 0 also starts with the paragraph's bullet or number ("○ "), which
    # is not CHAR text either; from position 0 a short prefix before the whole expected text is accepted.
    # The TEXT export writes some characters as numeric references ("•" as "&#8226;"); they are decoded.
    $want = $Expected -replace "[`r`n]", ''
    for ($extra = 0; $extra -le $MaxExtra; $extra++) {
        $end = $Start + $want.Length + $extra
        $Hwp.HAction.Run('Cancel') | Out-Null
        $Hwp.SelectText($Para, $Start, $Para, $end) | Out-Null
        $got = ConvertFrom-HwpTextReference ((Get-HwpTextExport $Hwp 'TEXT' 'saveblock') -replace "[`r`n]", '')
        if ($got -ceq $want) { return $end }
        if ($Start -eq 0 -and $want.Length -gt 0 -and $got.Length -gt $want.Length -and $got.Length - $want.Length -le 16 -and
            $got.EndsWith($want, [StringComparison]::Ordinal)) { return $end }
    }
    $Hwp.HAction.Run('Cancel') | Out-Null
    throw "Paragraph $Para text did not match the expected text within $MaxExtra extra positions."
}
