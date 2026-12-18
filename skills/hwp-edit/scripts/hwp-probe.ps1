[CmdletBinding(DefaultParameterSetName='One')]
param(
    [Parameter(Mandatory=$true, ParameterSetName='One')][string]$ProbeScript,
    # Run every scripts/probes/*.ps1, each in its own process; OutputPath is then a folder of <probe>.json.
    [Parameter(Mandatory=$true, ParameterSetName='All')][switch]$All,
    # With -All: run only the probes whose JSON in OutputPath is missing or not ok.
    [Parameter(ParameterSetName='All')][switch]$FailedOnly,
    [Parameter(Mandatory=$true)][string]$OutputPath,
    [Parameter(ParameterSetName='One')][string]$InputPath,
    # Replace an existing JSON record at OutputPath instead of refusing (implied by -All).
    [Parameter(ParameterSetName='One')][switch]$Overwrite,
    # Stop the owned Hancom after this many seconds (a dialog it raised blocks the run); 0 = no limit.
    [ValidateRange(0,86400)][int]$TimeoutSeconds = 300,
    # After a probe that raised no error, keep Hancom running this many seconds for the next run; 0 = quit it.
    [ValidateRange(0,86400)][int]$KeepHancomSeconds = 600
)
# Runs one probe in an owned Hancom process, on a blank document or on a private copy of InputPath.
# Nothing is saved or published; the JSON record at OutputPath is the only output.
# A probe may return a 'checks' dictionary of Booleans (expected observations); any false check fails it.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'hancom-session.ps1')

if ($All) {
    $folder = [IO.Directory]::CreateDirectory([IO.Path]::GetFullPath($OutputPath)).FullName
    $shell = (Get-Process -Id $PID).Path
    $summary = foreach ($probe in Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'probes') -Filter *.ps1 | Sort-Object Name) {
        $json = Join-Path $folder ($probe.BaseName + '.json')
        $previous = if ([IO.File]::Exists($json)) { Get-Content -LiteralPath $json -Raw | ConvertFrom-Json } else { $null }
        if ($FailedOnly -and $null -ne $previous -and $previous.ok) { [pscustomobject]@{Probe=$probe.BaseName; Ok=$true; Ran=$false; Error=$null}; continue }
        & $shell -NoProfile -STA -File $PSCommandPath -ProbeScript $probe.FullName -OutputPath $json -Overwrite -TimeoutSeconds $TimeoutSeconds -KeepHancomSeconds $KeepHancomSeconds | Out-Host
        $record = Get-Content -LiteralPath $json -Raw | ConvertFrom-Json
        [pscustomobject]@{Probe=$probe.BaseName; Ok=[bool]$record.ok; Ran=$true; Error=$record.error}
    }
    $summary | Format-Table -AutoSize | Out-Host
    $failed = @($summary | Where-Object { -not $_.Ok })
    if ($failed.Count) { [Console]::Error.WriteLine("$($failed.Count) probe(s) failed: $(($failed.Probe) -join ', '). Rerun them with -All -FailedOnly."); exit 1 }
    Write-Output "All $(@($summary).Count) probes ok: $folder"
    return
}

$output = [IO.Path]::GetFullPath($OutputPath)
if (Test-Path -LiteralPath $output) {
    if (-not $Overwrite -or -not [IO.File]::Exists($output)) { throw 'Output already exists; choose a new path or pass -Overwrite.' }
    Remove-Item -LiteralPath $output
}
if (-not [IO.Directory]::Exists([IO.Path]::GetDirectoryName($output))) { throw 'Output parent directory must exist.' }
$probePath = (Resolve-Path -LiteralPath $ProbeScript).Path
$source = $null; $sourceHash = $null
if ($InputPath) {
    $source = (Resolve-Path -LiteralPath $InputPath).Path
    Get-HwpDocumentFormat $source | Out-Null
    $sourceHash = Get-SharedFileHash $source
}
# In a module of its own, like a task script: the probe sees $Hwp and hwp-document.ps1, which are what
# task scripts use, so a probe exercises the same helpers they do.
$probe = New-HwpTaskModule $probePath -Export 'Invoke-HwpProbe'

$record = [ordered]@{
    probe = $probePath; date = (Get-Date).ToString('yyyy-MM-dd'); hancomBuild = $null; hancomExecutable = $null
    input = $source; inputSha256 = $sourceHash; ok = $false; failedChecks = @(); result = $null; error = $null; errorDetail = $null
}
$probeWork = {
    param($Hwp)
    $observed = @(& $probe['Invoke-HwpProbe'] -Hwp $Hwp)
    if ($observed.Count -ne 1 -or $observed[0] -isnot [Collections.IDictionary]) {
        throw 'Invoke-HwpProbe must return exactly one dictionary of observations; pipe incidental COM output to Out-Null.'
    }
    $observed[0]
}
try {
    $run = Invoke-HwpRun -Work $probeWork -SourcePath $source -ExpectedSourceHash $sourceHash -WorkFolder ([IO.Path]::GetDirectoryName($output)) `
        -TimeoutSeconds $TimeoutSeconds -KeepHancomSeconds $KeepHancomSeconds
    $record.hancomBuild = $run.Build; $record.hancomExecutable = $run.Executable
    $record.result = $run.Value
    if ($null -ne $run.Value -and $run.Value.Contains('checks')) {
        $record.failedChecks = @(foreach ($key in $run.Value['checks'].Keys) { if ($run.Value['checks'][$key] -isnot [bool] -or -not $run.Value['checks'][$key]) { $key } })
    }
    if (-not $run.Ok) { $record.error = [string]$run.Failure.Exception.Message; $record.errorDetail = $run.Detail }
    elseif ($record.failedChecks.Count) { $record.error = "Checks failed: $($record.failedChecks -join ', ')" }
    else { $record.ok = $true }
} catch {
    # Invoke-HwpRun throws only before Hancom starts (an unusable host or arguments).
    $record.error = [string]$_.Exception.Message
    $record.errorDetail = (@($_.InvocationInfo.PositionMessage, $_.ScriptStackTrace) | Where-Object { $_ }) -join "`n"
} finally {
    Write-JsonFile $record $output
}
if (-not $record.ok) { [Console]::Error.WriteLine("Probe failed (Hancom $($record.hancomBuild)): $($record.error) -> $output"); exit 1 }
Write-Output "Probe ok (Hancom $($record.hancomBuild)): $output"
