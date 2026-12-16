param(
    [Parameter(Mandatory=$true)][int]$ProcessId,
    [Parameter(Mandatory=$true)][long]$StartTime,
    [Parameter(Mandatory=$true)][string]$RotName,
    [Parameter(Mandatory=$true)][int]$Seconds
)
# Keeps a Hancom that a run left running (Save-KeptHwp) for $Seconds, then quits it. A run that takes the
# Hancom (Use-KeptHwp) stops this process first; the arguments above are how runs find it.
# It quits only that process (PID plus start time), and leaves it alone if it holds a document.
Set-StrictMode -Version Latest
. (Join-Path $PSScriptRoot 'hancom-session.ps1')
Start-Sleep -Seconds $Seconds
$owner = [pscustomobject]@{ ProcessId = $ProcessId; StartTime = $StartTime; Extra = @(); Hwp = $null }
$lock = Enter-HwpKeeperLock
try {
    if (-not (Test-OwnedHwpAlive $owner)) { exit 0 }
    $hwp = $null
    try { $hwp = [HwpEdit.Rot]::Bind($RotName) } catch { $hwp = $null }
    if ($null -ne $hwp -and (Get-HwpObjectProcessId $hwp) -eq $ProcessId) {
        if (-not (Test-HwpHoldsNoDocument $hwp)) { [Runtime.InteropServices.Marshal]::FinalReleaseComObject($hwp) | Out-Null; exit 0 }
        $owner.Hwp = $hwp
        Stop-OwnedHwp $owner -ClearDocument | Out-Null
    } else {
        # Unreachable through COM, so no run can use it again.
        if ($null -ne $hwp) { [Runtime.InteropServices.Marshal]::FinalReleaseComObject($hwp) | Out-Null }
        Stop-Process -Id $ProcessId -Force -ErrorAction SilentlyContinue
    }
} finally { Exit-HwpKeeperLock $lock }
