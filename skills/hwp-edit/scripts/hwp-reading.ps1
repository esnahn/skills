# Reading for the runner (dot-source this file after hwp-document.ps1), all without Hancom, so tests can call
# it on fixture files (tests/hwp-edit). Not visible to task scripts, which cannot save HWPX. Sources:
# - HWPML (Read-HwpXmlDocument): body paragraph text, the table inventory, and table geometry.
# - A HWPX file Hancom has just saved: each body paragraph's laid-out lines (hp:lineseg), which Hancom writes
#   from its own layout, so only a file it saved in this run is current. Get-HwpParagraphLineReport turns
#   them into Inspect's paragraphLines.
# - A Fill plan (Read-Plan).
# - The document file itself, only to tell whether it holds tracked changes (Test-HwpTrackedChange, for
#   hwp-read.ps1).
Set-StrictMode -Version Latest

function Test-HwpTrackedChange([string]$Path) {
    # Whether the .hwp or .hwpx file $Path holds tracked changes, whose deleted text is still in the file:
    # .hwp by bit 14 of the FileHeader stream's properties, .hwpx by a hp:deleteBegin in any section.
    if ([IO.Path]::GetExtension($Path) -ieq '.hwpx') {
        Add-Type -AssemblyName System.IO.Compression
        $stream = [IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite, Delete')
        try {
            $zip = New-Object IO.Compression.ZipArchive($stream, [IO.Compression.ZipArchiveMode]::Read, $true)
            try {
                foreach ($entry in $zip.Entries) {
                    if ($entry.FullName -notmatch '^Contents/section\d+\.xml$') { continue }
                    $reader = New-Object IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
                    try { if ($reader.ReadToEnd().Contains('<hp:deleteBegin')) { return $true } } finally { $reader.Dispose() }
                }
            } finally { $zip.Dispose() }
        } finally { $stream.Dispose() }
        return $false
    }
    # The stream starts with this signature (32 bytes), then the version and the properties, 4 bytes each.
    $bytes = [IO.File]::ReadAllBytes($Path)
    $at = [Text.Encoding]::GetEncoding(28591).GetString($bytes).IndexOf('HWP Document File', [StringComparison]::Ordinal)
    if ($at -lt 0 -or $at + 40 -gt $bytes.Length) { throw "No HWP 5.0 FileHeader in $Path." }
    return ([BitConverter]::ToUInt32($bytes, $at + 36) -band 0x4000) -ne 0
}

function Read-Plan([string]$Path) {
    # A Fill plan from JSON, checked before Hancom starts; throws with the first problem found.
    if (-not $Path) { throw 'PlanPath is required.' }
    $plan = [IO.File]::ReadAllText((Resolve-Path -LiteralPath $Path).Path) | ConvertFrom-Json
    if (-not $plan -or -not ($plan.PSObject.Properties.Name -contains 'sourceSha256') -or
        [string]$plan.sourceSha256 -notmatch '^[0-9a-fA-F]{64}$') { throw 'Plan requires sourceSha256 (64 hex characters).' }
    if (-not ($plan.PSObject.Properties.Name -contains 'fields') -or $plan.fields -isnot [Array] -or $plan.fields.Count -eq 0) {
        throw 'Plan requires a nonempty fields array.'
    }
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
    foreach ($entry in $plan.fields) {
        foreach ($key in @('name','expected','text')) {
            if (-not ($entry.PSObject.Properties.Name -contains $key) -or $entry.$key -isnot [string]) { throw "Each field requires string $key." }
            if ($entry.$key.Contains([string][char]2)) { throw 'Field separator U+0002 is not allowed.' }
        }
        if ($entry.name -notmatch '^.+\{\{[0-9]+\}\}$' -or -not $seen.Add($entry.name)) { throw 'Use unique indexed field names, e.g. applicant{{0}}.' }
    }
    return $plan
}

function Get-NodePath($Node) {
    $parts = New-Object 'System.Collections.Generic.List[string]'
    while ($Node -is [Xml.XmlElement]) {
        $index = 1; $previous = $Node.PreviousSibling
        while ($null -ne $previous) { if ($previous.Name -eq $Node.Name) { $index++ }; $previous = $previous.PreviousSibling }
        $parts.Insert(0, ('{0}[{1}]' -f $Node.Name,$index)); $Node = $Node.ParentNode
    }
    return '/' + ($parts -join '/')
}

function Get-Geometry($Xml) {
    # Table nesting and sizes from HWPML, as one string to compare before and after an edit.
    $items = foreach ($node in $Xml.SelectNodes('//TABLE | //ROW | //CELL')) {
        $attributes = [ordered]@{}
        foreach ($attr in @($node.Attributes) | Sort-Object Name) {
            if ($attr.Name -in @('RowCount','ColCount','RowAddr','ColAddr','RowSpan','ColSpan','Width')) { $attributes[$attr.Name] = $attr.Value }
        }
        $cellSize = $node.SelectSingleNode('./CELLSIZE')
        if ($null -ne $cellSize -and $cellSize.HasAttribute('Width')) { $attributes['CellWidth'] = $cellSize.GetAttribute('Width') }
        [ordered]@{path=(Get-NodePath $node); tag=$node.Name; attributes=$attributes}
    }
    return ConvertTo-Json -InputObject @($items) -Depth 10 -Compress
}

function Get-HwpTableInventory($Xml) {
    # Each table of the HWPML with its directly owned cells: attributes, paragraph text, text runs with their
    # CHARSHAPE TextColor (0x00BBGGRR; blue = 16711680, red = 255), and nested-table count.
    $textColors = @{}
    foreach ($shape in $Xml.SelectNodes('//CHARSHAPELIST/CHARSHAPE')) { $textColors[$shape.GetAttribute('Id')] = $shape.GetAttribute('TextColor') }
    $tables = foreach ($table in $Xml.SelectNodes('//TABLE')) {
        $cells = foreach ($cell in $table.SelectNodes('./ROW/CELL')) {
            $attrs = [ordered]@{}; foreach ($attr in $cell.Attributes) { $attrs[$attr.Name] = $attr.Value }
            $paragraphs = foreach ($p in $cell.SelectNodes('./PARALIST/P')) {
                -join @($p.SelectNodes('./TEXT/CHAR') | ForEach-Object { $_.InnerText })
            }
            # Forms whose meaning is carried by colour, e.g. added vs tentative entries in a schedule table.
            $runs = foreach ($run in $cell.SelectNodes('./PARALIST/P/TEXT')) {
                $runText = -join @($run.SelectNodes('./CHAR') | ForEach-Object { $_.InnerText })
                if ($runText) { [ordered]@{text=$runText; textColor=[long]$textColors[$run.GetAttribute('CharShape')]} }
            }
            [ordered]@{path=(Get-NodePath $cell); attributes=$attrs; paragraphs=@($paragraphs); runs=@($runs); nestedTables=$cell.SelectNodes('.//TABLE').Count}
        }
        [ordered]@{path=(Get-NodePath $table); cells=@($cells)}
    }
    return @($tables)
}

function Get-HwpBodyParagraphText($Xml) {
    # The text of each body paragraph of the HWPML, all sections in order; index = COM paragraph number in list 0.
    return @(foreach ($p in $Xml.SelectNodes('/HWPML/BODY/SECTION/P')) { -join @($p.SelectNodes('./TEXT/CHAR') | ForEach-Object { $_.InnerText }) })
}

function Get-HwpParagraphLineReport([string[]]$BodyText, $Layout, [scriptblock]$MeasureCaret) {
    # Inspect's paragraphLines: for each body paragraph with text (index = COM paragraph number in list 0),
    # its line summary (Get-HwpLineSummary) with source 'hwpx', from $Layout (Read-HwpxParagraphLines). A
    # paragraph whose layout has lines = $null (an element with unverified positions) is measured by
    # & $MeasureCaret <para>, which returns that paragraph's line texts, and has source 'caret'. If $Layout does
    # not agree with $BodyText (paragraph count or any paragraph's text), every paragraph is measured that way
    # and Agrees is $false. Returns Agrees and Lines.
    $agrees = ($null -ne $Layout -and $Layout.Count -eq $BodyText.Count)
    for ($i = 0; $agrees -and $i -lt $Layout.Count; $i++) { $agrees = ($Layout[$i].text -ceq $BodyText[$i]) }
    $lines = for ($para = 0; $para -lt $BodyText.Count; $para++) {
        $paraText = $BodyText[$para]
        if (-not $paraText.Trim()) { continue }
        if ($agrees -and $null -ne $Layout[$para].lines) {
            $summary = Get-HwpLineSummary $Layout[$para].lines; $lineSource = 'hwpx'
        } else {
            $summary = Get-HwpLineSummary @(& $MeasureCaret $para); $lineSource = 'caret'
        }
        [ordered]@{para=$para; start=$paraText.Substring(0, [Math]::Min(30, $paraText.Length)); lineCount=$summary.lineCount;
            lastLineRatio=$summary.lastLineRatio; lastLine=$summary.lastLine; source=$lineSource}
    }
    return [pscustomobject]@{ Agrees = $agrees; Lines = @($lines) }
}

function Read-HwpxParagraphLines([string]$Path) {
    # Each body paragraph of a HWPX file, all sections in order (index = COM paragraph number in list 0):
    # text, starts (each line's hp:lineseg@textpos) and the text of each laid-out line, cut at those starts.
    # textpos counts COM positions: a character 1, hp:tab 8, hp:lineBreak 1, and 8 for each control (hp:secPr,
    # a child of hp:ctrl such as hp:colPr, hp:fieldBegin, hp:fieldEnd or hp:bookmark, and hp:tbl, whose cells
    # are not entered). The first line's textpos is 0 even where COM puts its start after leading controls (16).
    # A paragraph holding anything else has lines = $null and unknown = that element's name: its positions
    # are unverified (verified-api.md, Measuring laid-out lines).
    Add-Type -AssemblyName System.IO.Compression
    $sections = New-Object 'System.Collections.Generic.List[string]'
    # Hancom keeps the file it saved open; reading it needs to share it.
    $stream = [IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite, Delete')
    try {
        $zip = New-Object IO.Compression.ZipArchive($stream, [IO.Compression.ZipArchiveMode]::Read, $true)
        try {
            $entries = @($zip.Entries | Where-Object { $_.FullName -match '^Contents/section(\d+)\.xml$' } |
                Sort-Object { [int]([regex]::Match($_.FullName, '(\d+)\.xml$').Groups[1].Value) })
            if (-not $entries.Count) { throw "No Contents/section*.xml in $Path." }
            foreach ($entry in $entries) {
                $reader = New-Object IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
                try { $sections.Add($reader.ReadToEnd()) } finally { $reader.Dispose() }
            }
        } finally { $zip.Dispose() }
    } finally { $stream.Dispose() }

    $controls = @('colPr', 'fieldBegin', 'fieldEnd', 'bookmark')
    $element = [Xml.XmlNodeType]::Element
    $result = New-Object 'System.Collections.Generic.List[object]'
    foreach ($sectionXml in $sections) {
        $xml = New-Object Xml.XmlDocument
        $xml.PreserveWhitespace = $true
        $xml.XmlResolver = $null
        $xml.LoadXml($sectionXml)
        foreach ($p in $xml.DocumentElement.ChildNodes) {
            if ($p.LocalName -ne 'p') { continue }
            # The paragraph as (position, text) pieces; text is '' for anything that is not shown as text.
            $pieces = [Collections.Generic.List[object]]::new()
            $pos = 0; $unknown = $null; $starts = [Collections.Generic.List[int]]::new()
            foreach ($child in $p.ChildNodes) {
                if ($child.NodeType -ne $element) { continue }
                if ($child.LocalName -eq 'linesegarray') {
                    foreach ($seg in $child.ChildNodes) { if ($seg.LocalName -eq 'lineseg') { $starts.Add([int]$seg.GetAttribute('textpos')) } }
                    continue
                }
                if ($child.LocalName -ne 'run') { if (-not $unknown) { $unknown = $child.LocalName }; continue }
                foreach ($item in $child.ChildNodes) {
                    if ($item.NodeType -ne $element) { continue }
                    switch ($item.LocalName) {
                        't' {
                            foreach ($part in $item.ChildNodes) {
                                if ($part -is [Xml.XmlCharacterData]) {
                                    $pieces.Add(@($pos, $part.Value)); $pos += $part.Value.Length
                                } elseif ($part.LocalName -eq 'tab') { $pieces.Add(@($pos, "`t", 8)); $pos += 8 }
                                elseif ($part.LocalName -eq 'lineBreak') { $pos += 1 }
                                elseif ($part.NodeType -eq $element -and -not $unknown) { $unknown = $part.LocalName }
                            }
                        }
                        'secPr' { $pos += 8 }
                        'tbl' { $pos += 8 }
                        'ctrl' {
                            foreach ($control in $item.ChildNodes) {
                                if ($control.NodeType -ne $element) { continue }
                                if ($control.LocalName -in $controls) { $pos += 8 } elseif (-not $unknown) { $unknown = $control.LocalName }
                            }
                        }
                        default { if (-not $unknown) { $unknown = $item.LocalName } }
                    }
                }
            }
            $all = [Text.StringBuilder]::new()
            foreach ($piece in $pieces) { if ($piece.Count -eq 2) { [void]$all.Append($piece[1]) } }
            $text = $all.ToString()
            $lines = $null
            if (-not $unknown) {
                $lines = @(for ($i = 0; $i -lt $starts.Count; $i++) {
                    $from = $starts[$i]; $to = if ($i + 1 -lt $starts.Count) { $starts[$i + 1] } else { [int]::MaxValue }
                    $line = [Text.StringBuilder]::new()
                    foreach ($piece in $pieces) {
                        $at = [int]$piece[0]
                        if ($piece.Count -eq 3) { if ($at -ge $from -and $at -lt $to) { [void]$line.Append($piece[1]) }; continue }
                        # A text piece covers positions at .. at + length - 1; take the part inside the line.
                        $begin = [Math]::Max($from, $at); $end = [Math]::Min($to, $at + $piece[1].Length)
                        if ($end -gt $begin) { [void]$line.Append($piece[1].Substring($begin - $at, $end - $begin)) }
                    }
                    $line.ToString()
                })
            }
            $result.Add([ordered]@{ text = $text; starts = $starts.ToArray(); lines = $lines; unknown = $unknown })
        }
    }
    return ,$result.ToArray()
}

function Save-HwpxLayoutCopy($Hwp, [string]$Path) {
    # Saves the open document as HWPX at $Path for Read-HwpxParagraphLines. From then on the open document is
    # that file, and Hancom holds it until it opens or clears another: delete it after the run. Prompts are
    # answered with Yes/OK during the save, as in Get-HwpTextExport (none was seen, tracked changes included).
    $old = $Hwp.SetMessageBoxMode(0x10010)
    try { if (-not $Hwp.SaveAs($Path, 'HWPX', '')) { throw "SaveAs HWPX failed: $Path" } }
    finally { [void]$Hwp.SetMessageBoxMode($old) }
}
