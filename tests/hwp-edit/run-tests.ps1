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

if ($failures.Count) {
    $failures | ForEach-Object { [Console]::Error.WriteLine("FAIL $_") }
    [Console]::Error.WriteLine("$($failures.Count) failed, $passed passed (fixtures from Hancom $($expected.hancomBuild)).")
    exit 1
}
Write-Output "All $passed checks passed (fixtures from Hancom $($expected.hancomBuild))."
