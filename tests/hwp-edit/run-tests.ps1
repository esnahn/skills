# Tests of skills/hwp-edit/scripts/hwp-reading.ps1 on the fixtures of make-fixtures.ps1. No Hancom needed:
#   pwsh -NoProfile -File tests/hwp-edit/run-tests.ps1
# Exits 1 on any failure.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$scripts = Join-Path $PSScriptRoot '..\..\skills\hwp-edit\scripts'
. (Join-Path $scripts 'hwp-document.ps1')
. (Join-Path $scripts 'hwp-reading.ps1')
$fixtures = Join-Path $PSScriptRoot 'fixtures'

$failures = [Collections.Generic.List[string]]::new()
$passed = 0
function Test-That([string]$Name, [bool]$Condition, [string]$Detail = '') {
    if ($Condition) { $script:passed++ } else { $script:failures.Add($(if ($Detail) { "${Name}: $Detail" } else { $Name })) }
}

$layout = Read-HwpxParagraphLines (Join-Path $fixtures 'layout.hwpx')
$xml = [Xml.XmlDocument]::new()
$xml.XmlResolver = $null
$xml.LoadXml([IO.File]::ReadAllText((Join-Path $fixtures 'layout.hwpml.xml')))
$body = Get-HwpBodyParagraphText $xml
$expected = Get-Content -LiteralPath (Join-Path $fixtures 'layout.expected.json') -Raw | ConvertFrom-Json

# Body paragraphs: both sections in order, the same as the HWPML's.
Test-That 'paragraph count matches HWPML' ($layout.Count -eq $body.Count) "HWPX $($layout.Count), HWPML $($body.Count)"
for ($i = 0; $i -lt [Math]::Min($layout.Count, $body.Count); $i++) {
    Test-That "paragraph $i text matches HWPML" ($layout[$i].text -ceq $body[$i]) "HWPX [$($layout[$i].text)], HWPML [$($body[$i])]"
}

# Lines: each paragraph's line starts and text against the caret's (Measure-HwpParagraphLines at fixture time).
foreach ($want in $expected.paragraphs) {
    $got = $layout[$want.para]
    $name = "paragraph $($want.para)"
    if ($null -ne $got.unknown) {
        Test-That "$name is left to the caret" ($null -eq $got.lines -and $got.unknown -eq 'insertBegin') "unknown $($got.unknown)"
        continue
    }
    Test-That "$name line count" ($got.lines.Count -eq @($want.lines).Count) "HWPX $($got.lines.Count), caret $(@($want.lines).Count)"
    # The caret's first line starts after leading controls (16 in a section's first paragraph); textpos says 0.
    $begins = @($want.begins); $begins[0] = 0
    Test-That "$name line starts" ((@($got.starts) -join ',') -ceq ($begins -join ',')) "HWPX $(@($got.starts) -join ','), caret $($begins -join ',')"
    for ($k = 0; $k -lt [Math]::Min($got.lines.Count, @($want.lines).Count); $k++) {
        # The caret reads no text from a paragraph holding a bookmark; its line starts still agree.
        if (@($want.lines)[$k] -eq '') { continue }
        Test-That "$name line $k text" ($got.lines[$k] -ceq @($want.lines)[$k]) "HWPX [$($got.lines[$k])], caret [$(@($want.lines)[$k])]"
    }
}
$bookmark = $layout | Where-Object { $_.text -like '*abcdefghij*' -and $null -ne $_.lines -and $_.lines.Count -eq 3 } | Select-Object -Last 1
Test-That 'bookmark paragraph has line text' ($null -ne $bookmark -and $bookmark.lines[0].Length -gt 0)

# Line summary.
$summary = Get-HwpLineSummary @('가나다라', '가')
Test-That 'summary of a short last line' ($summary.lineCount -eq 2 -and $summary.lastLineRatio -eq 0.25 -and $summary.lastLine -ceq '가') ($summary | ConvertTo-Json -Compress)
$single = Get-HwpLineSummary @('one line')
Test-That 'summary of one line' ($single.lineCount -eq 1 -and $null -eq $single.lastLineRatio)

# Numeric references of the TEXT export: one unit, a character beyond U+FFFF as two halves or whole, no character.
Test-That 'reference to one unit' ((ConvertFrom-HwpTextReference 'a&#8226;b') -ceq "a$([char]0x2022)b")
Test-That 'reference as two surrogate halves' ((ConvertFrom-HwpTextReference '(&#56192;&#56619;)') -ceq "($([char]::ConvertFromUtf32(0xF012B)))")
Test-That 'reference beyond U+FFFF' ((ConvertFrom-HwpTextReference '&#128512;') -ceq [char]::ConvertFromUtf32(128512))
Test-That 'reference to no character is kept' ((ConvertFrom-HwpTextReference '&#9999999; &#99999999999;') -ceq '&#9999999; &#99999999999;')

# Tracked changes in the file (Test-HwpTrackedChange): only a deletion counts in HWPX (the fixture holds a
# tracked insertion), and bit 14 of the FileHeader properties in HWP.
$trackDir = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ('hwp-edit-tests-' + [Guid]::NewGuid().ToString('N')))).FullName
try {
    Test-That 'HWPX with an insertion only' (-not (Test-HwpTrackedChange (Join-Path $fixtures 'layout.hwpx')))
    $deleted = Join-Path $trackDir 'deleted.hwpx'
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::Open($deleted, 'Create')
    try {
        $writer = [IO.StreamWriter]::new($zip.CreateEntry('Contents/section1.xml').Open())
        $writer.Write('<hs:sec><hp:t><hp:deleteBegin Id="1" TcId="1"/>old<hp:deleteEnd Id="1" TcId="1" paraend="0"/>new</hp:t></hs:sec>'); $writer.Dispose()
    } finally { $zip.Dispose() }
    Test-That 'HWPX with a deletion' (Test-HwpTrackedChange $deleted)
    foreach ($case in @(@{ Props = 0x0001; Want = $false }, @{ Props = 0x4001; Want = $true })) {
        $bytes = [byte[]]::new(1024)
        [Text.Encoding]::ASCII.GetBytes('HWP Document File').CopyTo($bytes, 512)
        [BitConverter]::GetBytes([uint32]$case.Props).CopyTo($bytes, 512 + 36)
        $path = Join-Path $trackDir "props-$($case.Props).hwp"; [IO.File]::WriteAllBytes($path, $bytes)
        Test-That "HWP properties $($case.Props)" ((Test-HwpTrackedChange $path) -eq $case.Want)
    }
    $notHwp = Join-Path $trackDir 'other.hwp'; [IO.File]::WriteAllBytes($notHwp, [byte[]]::new(64))
    Test-That 'a file with no FileHeader is refused' ($(try { [void](Test-HwpTrackedChange $notHwp); $false } catch { $true }))
} finally { Remove-Item -LiteralPath $trackDir -Recurse -Force }

# Table inventory and geometry from HWPML.
$tables = @(Get-HwpTableInventory $xml)
Test-That 'one table' ($tables.Count -eq 1) "$($tables.Count) tables"
if ($tables.Count -eq 1) {
    $cells = @($tables[0].cells)
    Test-That 'two cells' ($cells.Count -eq 2) "$($cells.Count) cells"
    Test-That 'first cell text' ($cells.Count -ge 1 -and $cells[0].paragraphs[0] -ceq 'cell') "[$($cells[0].paragraphs -join '|')]"
    Test-That 'cell address' ($cells.Count -eq 2 -and $cells[1].attributes['ColAddr'] -eq '1' -and $cells[1].attributes['RowAddr'] -eq '0')
}
$geometry = Get-Geometry $xml | ConvertFrom-Json
Test-That 'geometry lists the table, row and cells' ((@($geometry | ForEach-Object { $_.tag }) -join ',') -ceq 'TABLE,ROW,CELL,CELL') (@($geometry | ForEach-Object { $_.tag }) -join ',')

# Inspect's paragraphLines (Get-HwpParagraphLineReport): the caret is stood in for by a scriptblock that
# records which paragraphs it was asked for.
$asked = [Collections.Generic.List[int]]::new()
$fakeCaret = { param($para) $asked.Add($para); @('caret line one', 'c') }
$report = Get-HwpParagraphLineReport $body $layout $fakeCaret
$unknownParas = @(for ($i = 0; $i -lt $layout.Count; $i++) { if ($null -eq $layout[$i].lines -and $body[$i].Trim()) { $i } })
Test-That 'fixture layout agrees with its HWPML' $report.Agrees
Test-That 'only paragraphs with unverified elements go to the caret' ((@($asked) -join ',') -ceq ($unknownParas -join ',')) "caret asked for $(@($asked) -join ','), expected $($unknownParas -join ',')"
Test-That 'one record per paragraph with text' ($report.Lines.Count -eq @($body | Where-Object { $_.Trim() }).Count) "$($report.Lines.Count) records"
foreach ($record in $report.Lines) {
    $want = if ($unknownParas -contains $record.para) { 'caret' } else { 'hwpx' }
    Test-That "paragraph $($record.para) source is $want" ($record.source -ceq $want) "got $($record.source)"
    Test-That "paragraph $($record.para) start is its first 30 characters" ($record.start -ceq $body[$record.para].Substring(0, [Math]::Min(30, $body[$record.para].Length)))
}
$hwpxRecord = $report.Lines | Where-Object { $_.source -eq 'hwpx' } | Select-Object -First 1
if ($null -ne $hwpxRecord) {
    $direct = Get-HwpLineSummary $layout[$hwpxRecord.para].lines
    Test-That 'a hwpx record carries the layout summary' ($hwpxRecord.lineCount -eq $direct.lineCount -and $hwpxRecord.lastLine -ceq $direct.lastLine)
}
$asked.Clear()
$disagreeing = Get-HwpParagraphLineReport @($body + 'one paragraph more') $layout $fakeCaret
Test-That 'a layout that disagrees with the HWPML is not trusted' (-not $disagreeing.Agrees -and @($disagreeing.Lines | Where-Object { $_.source -ne 'caret' }).Count -eq 0) "agrees $($disagreeing.Agrees)"
Test-That 'then every paragraph with text goes to the caret' ($asked.Count -eq $disagreeing.Lines.Count -and $asked.Count -gt 0)
$empty = Get-HwpParagraphLineReport @('', '   ') @() $fakeCaret
Test-That 'empty paragraphs are skipped' ($empty.Lines.Count -eq 0)

# Fill plans (Read-Plan), written to a temporary folder.
$planDir = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ('hwp-edit-tests-' + [Guid]::NewGuid().ToString('N')))).FullName
try {
    $hash = 'a' * 64
    function Test-Plan([string]$Name, [string]$Json, [string]$ExpectedError) {
        $path = Join-Path $planDir "$([Guid]::NewGuid().ToString('N')).json"
        [IO.File]::WriteAllText($path, $Json, [Text.UTF8Encoding]::new($false))
        $got = try { Read-Plan $path | Out-Null; '' } catch { $_.Exception.Message }
        Test-That "plan: $Name" ($got -ceq $ExpectedError) "got [$got], expected [$ExpectedError]"
    }
    Test-Plan 'valid' "{`"sourceSha256`":`"$hash`",`"fields`":[{`"name`":`"a{{0}}`",`"expected`":`"`",`"text`":`"x`"}]}" ''
    Test-Plan 'short hash' '{"sourceSha256":"abc","fields":[{"name":"a{{0}}","expected":"","text":"x"}]}' 'Plan requires sourceSha256 (64 hex characters).'
    Test-Plan 'no fields' "{`"sourceSha256`":`"$hash`",`"fields`":[]}" 'Plan requires a nonempty fields array.'
    Test-Plan 'missing text' "{`"sourceSha256`":`"$hash`",`"fields`":[{`"name`":`"a{{0}}`",`"expected`":`"`"}]}" 'Each field requires string text.'
    Test-Plan 'field separator' "{`"sourceSha256`":`"$hash`",`"fields`":[{`"name`":`"a{{0}}`",`"expected`":`"`",`"text`":`"x\u0002y`"}]}" 'Field separator U+0002 is not allowed.'
    Test-Plan 'name without index' "{`"sourceSha256`":`"$hash`",`"fields`":[{`"name`":`"a`",`"expected`":`"`",`"text`":`"x`"}]}" 'Use unique indexed field names, e.g. applicant{{0}}.'
    Test-Plan 'duplicate name' "{`"sourceSha256`":`"$hash`",`"fields`":[{`"name`":`"a{{0}}`",`"expected`":`"`",`"text`":`"x`"},{`"name`":`"a{{0}}`",`"expected`":`"`",`"text`":`"y`"}]}" 'Use unique indexed field names, e.g. applicant{{0}}.'
} finally { Remove-Item -LiteralPath $planDir -Recurse -Force }

# The ledger (references/verified-api.md) against the files it names: every Index row leads to an entry,
# every probe path exists, every probe is named by an entry, and every document helper is in the Index.
# It records what was run, on the builds listed; nothing here asks for more builds.
$skill = Join-Path $PSScriptRoot '..\..\skills\hwp-edit'
$repo = Join-Path $PSScriptRoot '..\..'
$ledgerLines = [IO.File]::ReadAllLines((Join-Path $skill 'references\verified-api.md'))
$headings = @($ledgerLines | Where-Object { $_ -match '^### ' } | ForEach-Object { $_.Substring(4) })
$section = ''; $indexNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal); $named = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
foreach ($line in $ledgerLines) {
    if ($line -match '^## (.+)$') { $section = $Matches[1]; continue }
    if ($section -eq 'Index' -and $line -match '^\| `' ) {
        $cells = $line.Trim('|').Split('|')
        $entry = $cells[1].Trim()
        Test-That "Index row leads to an entry: $entry" (@($headings | Where-Object { $_.StartsWith($entry, [StringComparison]::Ordinal) }).Count -ge 1 -or $entry -ceq 'Calling from PowerShell')
        foreach ($m in [regex]::Matches($cells[0], '`([^`(]+)')) { [void]$indexNames.Add($m.Groups[1].Value) }
    }
    if ($line -match '^- Probes?: (.+)$') {
        foreach ($m in [regex]::Matches($Matches[1], '`([^`]+\.ps1)`')) {
            $path = $m.Groups[1].Value
            $full = if ($path.StartsWith('tests/')) { Join-Path $repo $path } else { Join-Path $skill $path }
            Test-That "probe named in the ledger exists: $path" ([IO.File]::Exists($full))
            [void]$named.Add([IO.Path]::GetFileName($path))
        }
    }
}
foreach ($probe in Get-ChildItem -LiteralPath (Join-Path $skill 'scripts\probes') -Filter *.ps1) {
    Test-That "probe has a ledger entry: $($probe.Name)" ($named.Contains($probe.Name))
}
$documentAst = [Management.Automation.Language.Parser]::ParseFile((Join-Path $skill 'scripts\hwp-document.ps1'), [ref]$null, [ref]$null)
foreach ($definition in $documentAst.FindAll({ param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] }, $false)) {
    Test-That "document helper is in the ledger Index: $($definition.Name)" ($indexNames.Contains($definition.Name))
}

if ($failures.Count) {
    $failures | ForEach-Object { [Console]::Error.WriteLine("FAIL $_") }
    [Console]::Error.WriteLine("$($failures.Count) failed, $passed passed (fixtures from Hancom $($expected.hancomBuild)).")
    exit 1
}
Write-Output "All $passed checks passed (fixtures from Hancom $($expected.hancomBuild))."
