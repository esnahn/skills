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
$source = $null; $format = $null; $sourceHash = $null
if ($InputPath) {
    $source = (Resolve-Path -LiteralPath $InputPath).Path
    $format = Get-HwpDocumentFormat $source
    $sourceHash = Get-SharedFileHash $source
}
Assert-HwpAutomationHost
. $probePath
if (-not (Get-Command Invoke-HwpProbe -CommandType Function -ErrorAction SilentlyContinue)) { throw 'ProbeScript must define Invoke-HwpProbe.' }

$record = [ordered]@{
    probe = $probePath; date = (Get-Date).ToString('yyyy-MM-dd'); hancomBuild = $null; hancomExecutable = $null
    input = $source; inputSha256 = $sourceHash; ok = $false; failedChecks = @(); result = $null; error = $null; errorDetail = $null
}
$owner = $null; $temporary = $null; $watchdog = $null; $threw = $false
try {
    try {
        if ($source) {
            $temporary = Join-Path ([IO.Path]::GetDirectoryName($output)) ('.hwp-probe-' + [Guid]::NewGuid().ToString('N') + [IO.Path]::GetExtension($source))
            Copy-SharedFile $source $temporary
        }
        $owner = Start-HwpRun
        $record.hancomBuild = $owner.Build; $record.hancomExecutable = $owner.Executable
        $watchdog = Start-HwpWatchdog $owner $TimeoutSeconds
        Initialize-OwnedHwp $owner
        if ($temporary) { Open-HwpDocument $owner.Hwp $temporary $format }
        $result = @(Invoke-HwpProbe -Hwp $owner.Hwp)
        if ($result.Count -ne 1 -or $result[0] -isnot [Collections.IDictionary]) {
            throw 'Invoke-HwpProbe must return exactly one dictionary of observations; pipe incidental COM output to Out-Null.'
        }
        $record.result = $result[0]
        if ($result[0].Contains('checks')) {
            $record.failedChecks = @(foreach ($key in $result[0]['checks'].Keys) { if ($result[0]['checks'][$key] -isnot [bool] -or -not $result[0]['checks'][$key]) { $key } })
        }
        if ($record.failedChecks.Count) { $record.error = "Checks failed: $($record.failedChecks -join ', ')" } else { $record.ok = $true }
    } catch {
        $threw = $true
        $record.error = [string]$_.Exception.Message
        # A COM call on a Hancom that was closed or killed fails with an unrelated message; say what happened.
        if ($null -ne $owner -and -not (Test-OwnedHwpAlive $owner)) {
            $record.error = "Hancom (process $($owner.ProcessId)) exited during the probe. ($($record.error))"
        }
        $record.errorDetail = (@($_.InvocationInfo.PositionMessage, $_.ScriptStackTrace) | Where-Object { $_ }) -join "`n"
    }
} finally {
    try {
        if (Stop-HwpWatchdog $watchdog) {
            $record.ok = $false
            $record.error = "Timed out after $TimeoutSeconds s; a Hancom dialog may have been waiting. The owned Hancom was stopped. ($($record.error))"
        }
        $exit = if (-not $threw) { Save-KeptHwp $owner $KeepHancomSeconds } else { Stop-OwnedHwp $owner -ClearDocument }
        if ($exit -eq 'terminated') {
            $record.ok = $false; $record.error = (@($record.error, 'Owned Hancom did not exit normally and was stopped.') | Where-Object { $_ }) -join ' '
        }
        if ($source -and (Get-SharedFileHash $source) -cne $sourceHash) { $record.ok = $false; $record.error = 'Input changed during the probe.' }
    } finally {
        if ($temporary -and [IO.File]::Exists($temporary)) { Remove-Item -LiteralPath $temporary }
        Write-JsonFile $record $output
    }
}
if (-not $record.ok) { [Console]::Error.WriteLine("Probe failed (Hancom $($record.hancomBuild)): $($record.error) -> $output"); exit 1 }
Write-Output "Probe ok (Hancom $($record.hancomBuild)): $output"
