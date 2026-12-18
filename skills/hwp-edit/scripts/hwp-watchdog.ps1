param(
    [Parameter(Mandatory=$true)][int]$ProcessId,
    [Parameter(Mandatory=$true)][long]$StartTime,
    [Parameter(Mandatory=$true)][int]$Seconds,
    # Run: guards one run (Invoke-HwpRun). Idle: guards a Hancom kept between runs (Save-KeptHwp).
    [Parameter(Mandatory=$true)][ValidateSet('Run','Idle')][string]$Mode,
    # Idle only: the Running Object Table name a later run takes the kept Hancom by.
    [string]$RotName
)
# Waits $Seconds, then ends one Hancom process this skill owns (PID plus start time); hancom-session.ps1
# starts it hidden and stops it when it is no longer needed.
#
# -Mode Run: a dialog Hancom raised blocks the run's COM call, and would block a COM call from here too,
# so Hancom is not asked anything.
#   0  Hancom had already exited.
#   3  Hancom was stopped; the run reads this as a timeout.
#
# -Mode Idle: a run that takes the Hancom (Use-KeptHwp) stops this process first, under the same lock; it
# finds this process by its -Mode Idle and -RotName arguments. Nothing reads these codes; they say what
# happened.
#   0  Hancom had already exited, or held its blank document and quit normally.
#   2  Hancom was stopped: it did not exit within 15 s of Quit, or could not be reached through COM.
#   4  Hancom was stopped: it held something other than its blank document. Quit would raise a save prompt
#      that nobody can answer in a hidden window.
Set-StrictMode -Version Latest
. (Join-Path $PSScriptRoot 'hancom-session.ps1')
if ($Mode -eq 'Idle' -and -not $RotName) { throw '-Mode Idle requires -RotName.' }
Start-Sleep -Seconds $Seconds
$owner = [pscustomobject]@{ ProcessId = $ProcessId; StartTime = $StartTime; Extra = @(); Hwp = $null }
if ($Mode -eq 'Run') {
    if (-not (Test-OwnedHwpAlive $owner)) { exit 0 }
    Stop-Process -Id $ProcessId -Force -ErrorAction SilentlyContinue
    exit 3
}
$code = 0
$lock = Enter-HwpKeptHancomLock
try {
    if (Test-OwnedHwpAlive $owner) {
        $hwp = $null; $reachable = $false; $blank = $false
        try {
            $hwp = [HwpEdit.Rot]::Bind($RotName)
            $reachable = ($null -ne $hwp -and (Get-HwpObjectProcessId $hwp) -eq $ProcessId)
            $blank = $reachable -and (Test-HwpHoldsNoDocument $hwp)
        } catch { $reachable = $false }
        if ($blank) {
            $owner.Hwp = $hwp
            # Clear first: typing into the blank document would otherwise make Quit ask to save it.
            $code = if ((Stop-OwnedHwp $owner -ClearDocument) -eq 'exited') { 0 } else { 2 }
        } else {
            if ($null -ne $hwp) { [Runtime.InteropServices.Marshal]::FinalReleaseComObject($hwp) | Out-Null }
            if (Test-OwnedHwpAlive $owner) { Stop-Process -Id $ProcessId -Force -ErrorAction SilentlyContinue }
            $code = if ($reachable) { 4 } else { 2 }
        }
    }
} finally { Exit-HwpKeptHancomLock $lock }
exit $code
