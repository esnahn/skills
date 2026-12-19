# Makes the fixtures of run-tests.ps1 on a real Hancom. A probe: run it with
#   pwsh -NoProfile -STA -File skills/hwp-edit/scripts/hwp-probe.ps1 -ProbeScript tests/hwp-edit/make-fixtures.ps1 -OutputPath <scratch>.json
# It builds one document with every element whose HWPX positions are verified, measures each body paragraph's
# lines with the caret (Measure-HwpParagraphLines), and writes into fixtures/:
#   layout.hwpx           the document as Hancom saves it (hp:lineseg)
#   layout.hwpml.xml      the same document as HWPML (Read-HwpXmlDocument)
#   layout.expected.json  the lines measured with the caret, per body paragraph
# Rerun it when the Hancom build changes, then run run-tests.ps1.
function Invoke-HwpProbe {
    param($Hwp)
    function Add-FixtureText([string]$Text) {
        $insert = $Hwp.HParameterSet.HInsertText
        $Hwp.HAction.GetDefault('InsertText', $insert.HSet) | Out-Null
        $insert.Text = $Text
        $Hwp.HAction.Execute('InsertText', $insert.HSet) | Out-Null
    }
    function Add-FixtureParagraph { $Hwp.HAction.Run('BreakPara') | Out-Null }
    $korean = ('가나다라마바사아자차 ' * 7)
    $latin = ('abcdefghij klmnopqrst ' * 4).Trim()
    $folder = Join-Path $PSScriptRoot 'fixtures'
    [void][IO.Directory]::CreateDirectory($folder)
    $built = [ordered]@{}

    # Section 0. Paragraph 0 starts with the section and column controls (16 positions).
    Add-FixtureText ('first ' + $korean + $latin); Add-FixtureParagraph
    Add-FixtureText $korean; Add-FixtureText "`t"; Add-FixtureText $latin; Add-FixtureParagraph
    Add-FixtureText $korean; $built.lineBreak = [bool]$Hwp.HAction.Run('BreakLine'); Add-FixtureText $latin; Add-FixtureParagraph
    Add-FixtureText $korean; $built.field = [bool]$Hwp.CreateField('click here', 'memo', 'fixtureField'); Add-FixtureText 'FV'
    $Hwp.HAction.Run('MoveDocEnd') | Out-Null; Add-FixtureText $latin; Add-FixtureParagraph
    Add-FixtureText $korean
    $bookmark = $Hwp.HParameterSet.HBookMark; $Hwp.HAction.GetDefault('Bookmark', $bookmark.HSet) | Out-Null; $bookmark.Name = 'fixtureMark'
    $built.bookmark = [bool]$Hwp.HAction.Execute('Bookmark', $bookmark.HSet); Add-FixtureText $latin; Add-FixtureParagraph
    $table = $Hwp.HParameterSet.HTableCreation; $Hwp.HAction.GetDefault('TableCreate', $table.HSet) | Out-Null
    $table.Rows = 1; $table.Cols = 2; $table.WidthType = 2
    $built.table = [bool]$Hwp.HAction.Execute('TableCreate', $table.HSet); Add-FixtureText 'cell'
    $Hwp.HAction.Run('MoveDocEnd') | Out-Null; Add-FixtureParagraph
    Add-FixtureText 'short line'; Add-FixtureParagraph
    # Section 1: its paragraphs number on from section 0's in COM, and from 0 in section1.xml.
    $built.section = [bool]$Hwp.HAction.Run('BreakSection')
    Add-FixtureText ('second ' + $latin + ' ' + $korean); Add-FixtureParagraph
    Add-FixtureText $latin; Add-FixtureParagraph
    # A tracked insertion: hp:insertBegin is not a verified element, so the reader leaves its lines to the caret.
    Add-FixtureText 'tracked: '
    $Hwp.IsTrackChange = $true; Add-FixtureText ($korean + $latin); $Hwp.IsTrackChange = $false

    $Hwp.HAction.Run('MoveDocEnd') | Out-Null
    $xml = Read-HwpXmlDocument $Hwp
    $paragraphs = @($xml.SelectNodes('/HWPML/BODY/SECTION/P'))
    $measured = for ($para = 0; $para -lt $paragraphs.Count; $para++) {
        $text = -join @($paragraphs[$para].SelectNodes('./TEXT/CHAR') | ForEach-Object { $_.InnerText })
        if (-not $text.Trim()) { continue }
        $lines = Measure-HwpParagraphLines $Hwp $para
        [ordered]@{ para = $para; lines = @($lines.lines | ForEach-Object { $_.text }); begins = @($lines.lines | ForEach-Object { $_.begin }) }
    }
    [IO.File]::WriteAllText((Join-Path $folder 'layout.hwpml.xml'), (Get-HwpTextExport $Hwp 'HWPML2X' ''), [Text.UTF8Encoding]::new($false))
    $hwpx = Join-Path $folder 'layout.hwpx'
    $built.saved = [bool]$Hwp.SaveAs($hwpx, 'HWPX', '')
    $expected = [ordered]@{ hancomBuild = ([string]$Hwp.Version -replace ',\s*', '.'); pages = [int]$Hwp.PageCount; paragraphs = @($measured) }
    [IO.File]::WriteAllText((Join-Path $folder 'layout.expected.json'), (ConvertTo-Json -InputObject $expected -Depth 6), [Text.UTF8Encoding]::new($false))
    $checks = [ordered]@{}
    foreach ($key in $built.Keys) { $checks[$key] = $built[$key] }
    $checks.twoSections = ($xml.SelectNodes('/HWPML/BODY/SECTION').Count -eq 2)
    return [ordered]@{ paragraphs = @($measured).Count; checks = $checks }
}
