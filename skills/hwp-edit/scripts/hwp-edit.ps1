[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][ValidateSet('Inspect','Fill','Edit','Create','Render','ValidatePlan','Lint')][string]$Mode,
    [string]$InputPath,
    [string]$OutputPath,
    [string]$PlanPath,
    [string]$TaskScript,
    [ValidateRange(72,600)][int]$Dpi = 150,
    # String, not int[]: "pwsh -File ... -Pages 1,2,3" passes one string "1,2,3", which int[] binding reads as 123.
    [string[]]$Pages,
    [switch]$AllowTableGeometryChange,
    # Inspect and Render only: reuse an existing output folder (earlier page-*.png and pages.json are removed).
    [switch]$Overwrite,
    # Stop the owned Hancom after this many seconds (a dialog it raised blocks the run); nothing is then published. 0 = no limit.
    [ValidateRange(0,86400)][int]$TimeoutSeconds = 900,
    # After a run that went well, keep Hancom running this many seconds for the next run (starting Hancom
    # takes the user's foreground); 0 = quit it at the end of the run.
    [ValidateRange(0,86400)][int]$KeepHancomSeconds = 600
)
# The whole runner runs in this block's scope, not the script's: under "pwsh -File" the script scope is the
# global scope, which the task script's module can read and write ($global:...). Kept unindented.
& {
# The parameters move into this scope too, so that a task script can neither read nor replace them.
foreach ($name in $args[0]) {
    Set-Variable -Name $name -Value (Get-Variable -Name $name -Scope 1 -ValueOnly)
    Remove-Variable -Name $name -Scope 1
}
Remove-Variable name
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'hancom-session.ps1')
. (Join-Path $PSScriptRoot 'task-lint.ps1')

function Read-Plan([string]$Path) {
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
function Normalize-Text([string]$Text) { return $Text.Replace("`r`n", "`n").Replace("`r", "`n") }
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
function Get-FieldValue($Hwp, [string]$Name) {
    # GetFieldText terminates fields with U+0002 on some versions.
    $value = [string]$Hwp.GetFieldText($Name)
    return Normalize-Text ($value.TrimEnd([char]2))
}
function Assert-Fields($Hwp, $Plan, [bool]$After) {
    $available = ([string]$Hwp.GetFieldList(1,0)).Split([char]2)
    foreach ($entry in $Plan.fields) {
        if (-not ($available -ccontains $entry.name)) { throw "Missing indexed field: $($entry.name)" }
        $expected = if ($After) { $entry.text } else { $entry.expected }
        if ((Get-FieldValue $Hwp $entry.name) -cne (Normalize-Text $expected)) { throw "Field content mismatch: $($entry.name)" }
    }
}
function Assert-Task($Hwp) {
    $result = @(& $task['Test-HwpEdit'] -Hwp $Hwp)
    if ($result.Count -ne 1 -or $result[0] -isnot [bool] -or -not $result[0]) { throw 'Test-HwpEdit must return exactly one true Boolean after real assertions.' }
}
function Get-FieldSnapshot($Hwp) {
    $snapshot = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([StringComparer]::Ordinal)
    foreach ($name in ([string]$Hwp.GetFieldList(1,0)).Split([char]2)) {
        if ($name) { $snapshot.Add($name,(Get-FieldValue $Hwp $name)) }
    }
    return ,$snapshot
}
function Assert-ProtectedFields($Hwp, $Before, $Plan) {
    $after = Get-FieldSnapshot $Hwp
    if ($Before.Count -ne $after.Count) { throw 'Field count changed.' }
    foreach ($name in $Before.Keys) {
        if (-not $after.ContainsKey($name)) { throw "Field disappeared: $name" }
        if (-not (@($Plan.fields | ForEach-Object { $_.name }) -ccontains $name) -and $Before[$name] -cne $after[$name]) {
            throw "Unrequested field changed: $name"
        }
    }
}

if ($AllowTableGeometryChange -and $Mode -ne 'Edit') { throw 'AllowTableGeometryChange is supported only in Edit mode.' }
if ($Overwrite -and $Mode -notin @('Inspect','Render')) { throw 'Overwrite is supported only in Inspect and Render modes.' }
$pageNumbers = @(foreach ($item in @($Pages | Where-Object { $_ })) {
    foreach ($part in ($item -split '[,\s]+' | Where-Object { $_ })) {
        $number = 0
        if (-not [int]::TryParse($part, [ref]$number)) { throw "Invalid page: $part" }
        $number
    }
})
if ($Mode -in @('Edit','Create','Lint')) {
    # Pre-flight lint, before Hancom starts (task-lint.ps1).
    if (-not $TaskScript) { throw "$Mode requires TaskScript defining Invoke-HwpEdit and Test-HwpEdit." }
    $lint = Test-HwpTaskScript (Resolve-Path -LiteralPath $TaskScript).Path
    foreach ($warning in $lint.Warnings) { [Console]::Error.WriteLine("Warning: $warning") }
    if ($Mode -eq 'Lint') {
        if ($lint.Errors.Count) { $lint.Errors | ForEach-Object { [Console]::Error.WriteLine($_) }; exit 1 }
        Write-Output 'Task script lint passed; Hancom was not started.'; return
    }
    if ($lint.Errors.Count) { throw "Task script lint failed; fix these before running (Hancom was not started):`n$($lint.Errors -join "`n")" }
}
$plan = $null
if ($Mode -in @('Fill','ValidatePlan')) { $plan = Read-Plan $PlanPath }
if ($Mode -eq 'ValidatePlan') { Write-Output 'Plan valid; Hancom was not started.'; return }
if (-not $OutputPath) { throw 'OutputPath is required.' }
$output = [IO.Path]::GetFullPath($OutputPath)
if (Test-Path -LiteralPath $output) {
    if (-not $Overwrite) { throw 'Output already exists; choose a new path or pass -Overwrite (Inspect, Render).' }
    if (-not [IO.Directory]::Exists($output)) { throw 'Output exists and is not a folder.' }
    foreach ($stale in @(Get-ChildItem -LiteralPath $output -File | Where-Object { $_.Name -match '^(page-\d{4}\.(png|bmp)|pages\.json|document\.(xml|txt)|inspection\.json)$' })) {
        Remove-Item -LiteralPath $stale.FullName
    }
}
if (-not [IO.Directory]::Exists([IO.Path]::GetDirectoryName($output))) { throw 'Output parent directory must exist.' }
$source = $null; $sourceHash = $null
if ($Mode -eq 'Create') {
    # A new document starts from Hancom's blank document; the output extension picks the format.
    if ($InputPath) { throw 'Create builds a new document; omit InputPath.' }
    Get-HwpDocumentFormat $output | Out-Null
} else {
    if (-not $InputPath) { throw 'InputPath is required.' }
    $source = (Resolve-Path -LiteralPath $InputPath).Path
    if (-not [IO.File]::Exists($source)) { throw 'Input must be an existing .hwp or .hwpx file.' }
    Get-HwpDocumentFormat $source | Out-Null
    $extension = [IO.Path]::GetExtension($source).ToLowerInvariant()
    if ($Mode -in @('Fill','Edit') -and [IO.Path]::GetExtension($output) -ine $extension) { throw "Edited output must keep the input extension ($extension); format conversion is not supported." }
}
if ($source) { $sourceHash = Get-SharedFileHash $source }
$task = $null
if ($Mode -in @('Edit','Create')) {
    # In a module of its own (New-HwpTaskModule): nothing the task script defines reaches this scope.
    if (-not $TaskScript) { throw "$Mode requires TaskScript defining Invoke-HwpEdit and Test-HwpEdit." }
    $task = New-HwpTaskModule (Resolve-Path -LiteralPath $TaskScript).Path
}
if ($Mode -eq 'Fill' -and $sourceHash -ine $plan.sourceSha256) { throw 'Plan source hash mismatch; inspect this document again.' }

# The work for each mode. Edit and Fill keep what they record before the edit in $runnerState for their
# Verify, which runs after save and reopen.
$work = $null; $verify = $null; $runnerState = @{}
switch ($Mode) {
    'Inspect' {
        $work = {
            param($Hwp)
            $xml = Read-HwpXmlDocument $Hwp
            $text = ConvertFrom-HwpTextReference (Get-HwpTextExport $Hwp 'TEXT' '')
            $fields = foreach ($name in ([string]$Hwp.GetFieldList(1,0)).Split([char]2)) {
                if ($name) { [ordered]@{name=$name; text=(Get-FieldValue $Hwp $name)} }
            }
            $textColors = @{}
            foreach ($shape in $xml.SelectNodes('//CHARSHAPELIST/CHARSHAPE')) { $textColors[$shape.GetAttribute('Id')] = $shape.GetAttribute('TextColor') }
            $tables = foreach ($table in $xml.SelectNodes('//TABLE')) {
                $cells = foreach ($cell in $table.SelectNodes('./ROW/CELL')) {
                    $attrs = [ordered]@{}; foreach ($attr in $cell.Attributes) { $attrs[$attr.Name] = $attr.Value }
                    $paragraphs = foreach ($p in $cell.SelectNodes('./PARALIST/P')) {
                        -join @($p.SelectNodes('./TEXT/CHAR') | ForEach-Object { $_.InnerText })
                    }
                    # Text runs with their CHARSHAPE TextColor (0x00BBGGRR; blue = 16711680, red = 255), for forms
                    # whose meaning is carried by colour, e.g. added vs tentative entries in a schedule table.
                    $runs = foreach ($run in $cell.SelectNodes('./PARALIST/P/TEXT')) {
                        $runText = -join @($run.SelectNodes('./CHAR') | ForEach-Object { $_.InnerText })
                        if ($runText) { [ordered]@{text=$runText; textColor=[long]$textColors[$run.GetAttribute('CharShape')]} }
                    }
                    [ordered]@{path=(Get-NodePath $cell); attributes=$attrs; paragraphs=@($paragraphs); runs=@($runs); nestedTables=$cell.SelectNodes('.//TABLE').Count}
                }
                [ordered]@{path=(Get-NodePath $table); cells=@($cells)}
            }
            # Laid-out lines of each body paragraph with text (Measure-HwpParagraphLines): a lastLineRatio of 0.3
            # or less marks a short last line. Paragraphs in table cells are not measured here.
            $Hwp.HAction.Run('MoveDocEnd') | Out-Null
            $bodyIndex = 0
            $lineReport = foreach ($p in $xml.SelectNodes('/HWPML/BODY/SECTION/P')) {
                $para = $bodyIndex; $bodyIndex++
                $paraText = -join @($p.SelectNodes('./TEXT/CHAR') | ForEach-Object { $_.InnerText })
                if (-not $paraText.Trim()) { continue }
                $measure = Measure-HwpParagraphLines $Hwp $para
                [ordered]@{para=$para; start=$paraText.Substring(0, [Math]::Min(30, $paraText.Length)); lineCount=$measure.lineCount;
                    lastLineRatio=$measure.lastLineRatio; lastLine=$(if ($measure.lineCount) { $measure.lines[$measure.lineCount - 1].text } else { '' })}
            }
            # A pscustomobject, so the XmlDocument inside is not enumerated on output.
            [pscustomobject]@{ Xml = $xml; Text = $text; Pages = [int]$Hwp.PageCount; Fields = @($fields); Tables = @($tables); Lines = @($lineReport) }
        }
    }
    'Render' {
        Add-Type -AssemblyName System.Drawing
        $work = {
            param($Hwp)
            # Long documents lay out later pages lazily; CreatePageImage fails on them until the caret has
            # visited the end of the document (verified-api.md, CreatePageImage). The snapshot is never saved.
            $Hwp.HAction.Run('MoveDocEnd') | Out-Null
            $count = [int]$Hwp.PageCount
            $chosen = if ($pageNumbers.Count) { @($pageNumbers | Select-Object -Unique) } else { @(1..$count) }
            foreach ($page in $chosen) { if ($page -lt 1 -or $page -gt $count) { throw "Invalid page: $page; document has $count pages." } }
            $images = foreach ($page in $chosen) {
                $stem = Join-Path $output ('page-{0:D4}' -f $page)
                if (-not $Hwp.CreatePageImage(($stem+'.bmp'),($page-1),$Dpi,24,'bmp')) { throw "CreatePageImage failed on page $page." }
                $bitmap = [Drawing.Image]::FromFile($stem+'.bmp')
                try { $bitmap.Save(($stem+'.png'),[Drawing.Imaging.ImageFormat]::Png) } finally { $bitmap.Dispose() }
                Remove-Item -LiteralPath ($stem+'.bmp')
                [ordered]@{page=$page; path=($stem+'.png')}
            }
            ,@($images)
        }
    }
    'Fill' {
        $work = {
            param($Hwp)
            $runnerState.Geometry = Get-Geometry (Read-HwpXmlDocument $Hwp)
            $runnerState.Fields = Get-FieldSnapshot $Hwp
            Assert-Fields $Hwp $plan $false
            foreach ($entry in $plan.fields) { $Hwp.PutFieldText($entry.name,$entry.text) | Out-Null }
            Assert-Fields $Hwp $plan $true
            Assert-ProtectedFields $Hwp $runnerState.Fields $plan
        }
        $verify = {
            param($Hwp)
            Assert-Fields $Hwp $plan $true
            Assert-ProtectedFields $Hwp $runnerState.Fields $plan
            if ((Get-Geometry (Read-HwpXmlDocument $Hwp)) -cne $runnerState.Geometry) { throw 'Table nesting/geometry changed.' }
        }
    }
    'Edit' {
        $work = {
            param($Hwp)
            $runnerState.Geometry = Get-Geometry (Read-HwpXmlDocument $Hwp)
            & $task['Invoke-HwpEdit'] -Hwp $Hwp | Out-Null; Assert-Task $Hwp
        }
        $verify = {
            param($Hwp)
            Assert-Task $Hwp
            if (-not $AllowTableGeometryChange -and (Get-Geometry (Read-HwpXmlDocument $Hwp)) -cne $runnerState.Geometry) { throw 'Table nesting/geometry changed.' }
        }
    }
    'Create' {
        $work = { param($Hwp) & $task['Invoke-HwpEdit'] -Hwp $Hwp | Out-Null; Assert-Task $Hwp }
        $verify = { param($Hwp) Assert-Task $Hwp }
    }
}

$runArguments = @{ Work = $work; SourcePath = $source; ExpectedSourceHash = $sourceHash; TimeoutSeconds = $TimeoutSeconds; KeepHancomSeconds = $KeepHancomSeconds }
if ($null -ne $verify) { $runArguments.Verify = $verify; $runArguments.PublishPath = $output }
else { $runArguments.WorkFolder = [IO.Directory]::CreateDirectory($output).FullName }
$run = Invoke-HwpRun @runArguments
if (-not $run.Ok) {
    # Where the first error arose (a task script line, say); the failure itself says what happened to the run.
    if ($run.Detail) { [Console]::Error.WriteLine($run.Detail) }
    throw $run.Failure
}
if ($Mode -eq 'Inspect') {
    $found = $run.Value
    $found.Xml.Save((Join-Path $output 'document.xml'))
    [IO.File]::WriteAllText((Join-Path $output 'document.txt'), $found.Text, [Text.UTF8Encoding]::new($false))
    Write-JsonFile ([ordered]@{source=$source; sourceSha256=$sourceHash; hancomBuild=$run.Build; pages=$found.Pages; fields=$found.Fields; tables=$found.Tables; paragraphLines=$found.Lines}) (Join-Path $output 'inspection.json')
} elseif ($Mode -eq 'Render') {
    Write-JsonFile ([ordered]@{source=$source; sourceSha256=$sourceHash; hancomBuild=$run.Build; dpi=$Dpi; images=@($run.Value); visuallyReviewed=$false}) (Join-Path $output 'pages.json')
}
Write-Output "Completed $Mode (Hancom $($run.Build)): $output"
} @($MyInvocation.MyCommand.Parameters.Keys | Where-Object { $_ -notin [Management.Automation.PSCmdlet]::CommonParameters })
