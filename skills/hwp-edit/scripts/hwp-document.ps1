# Document helpers: the only commands a task script or probe has besides $Hwp itself. New-HwpTaskModule
# (hancom-session.ps1) loads this file into their module, and task-lint rejects any other command of the
# skill's scripts. Self-contained: it uses nothing from hancom-session.ps1, which dot-sources it for the
# runners. Read text and HWPML back, measure laid-out lines, select a paragraph's text, move blocks.
Set-StrictMode -Version Latest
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
    $widest = 0.0; foreach ($line in $lines) { if ($line.width -gt $widest) { $widest = $line.width } }
    $ratio = if ($lines.Count -ge 2 -and $widest -gt 0) { [Math]::Round($lines[$lines.Count - 1].width / $widest, 3) } else { $null }
    return [ordered]@{ list = $List; para = $Para; lineCount = $lines.Count; lastLineRatio = $ratio; lines = $lines }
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
    # The TEXT export writes some characters as numeric references ("•" as "&#8226;"); restore them.
    return [regex]::Replace($Text, '&#(\d+);', { param($m) [char]::ConvertFromUtf32([int]$m.Groups[1].Value) })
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
