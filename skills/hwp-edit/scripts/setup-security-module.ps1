[CmdletBinding(SupportsShouldProcess=$true)]
param(
    [ValidateSet('Check','Install')][string]$Mode = 'Check',
    [string]$ModulePath,
    # Download 보안모듈(Automation).zip from the official archive instead of -ModulePath (ask the user first).
    [switch]$Download
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$moduleName = 'FilePathCheckerModuleExample'
$subKey = 'Software\HNC\HwpAutomation\Modules'
$expectedHash = '9AC5B97C47AC8AED1E8BCA27A3EEF39411361D8F68C262509F0C40A8F9D21BB6'
if ($env:OS -ne 'Windows_NT') { throw 'Windows is required.' }
$key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($subKey,$false)
$hadValue = $false; $oldValue = $null; $oldKind = $null
try {
    if ($null -ne $key -and $key.GetValueNames() -contains $moduleName) {
        $hadValue = $true
        $oldValue = $key.GetValue($moduleName,$null,[Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
        $oldKind = $key.GetValueKind($moduleName)
    }
} finally { if ($null -ne $key) { $key.Dispose() } }
if ($Mode -eq 'Check') {
    $exists = $hadValue -and $oldKind -eq [Microsoft.Win32.RegistryValueKind]::String -and
        [IO.Path]::IsPathRooted([string]$oldValue) -and [IO.File]::Exists([string]$oldValue)
    $hash = if ($exists) { (Get-FileHash -LiteralPath ([string]$oldValue) -Algorithm SHA256).Hash } else { $null }
    # Hancom's automation class (security-module.md, Hancom COM registration); read-only.
    $comServer = $null
    $comKey = [Microsoft.Win32.Registry]::ClassesRoot.OpenSubKey('WOW6432Node\CLSID\{2291CF00-64A1-4877-A9B4-68CFE89612D6}\LocalServer32', $false)
    if ($null -ne $comKey) { try { $comServer = [string]$comKey.GetValue('') } finally { $comKey.Dispose() } }
    [pscustomobject]@{ComRegistered=[bool]$comServer; ComServer=$comServer; Registered=$hadValue; Path=$oldValue; FileExists=$exists; Sha256=$hash; KnownHash=($hash -ceq $expectedHash); ComTested=$false}
    return
}
if ($Download -and $ModulePath) { throw 'Give either -ModulePath or -Download, not both.' }
if (-not $ModulePath -and -not $Download) { throw 'Install requires -ModulePath to a DLL downloaded from Hancom, or -Download (official archive; ask the user first).' }
$staging = $null
if ($Download) {
    # The ZIP has no pinned hash; only a DLL inside it that matches the pinned DLL SHA-256 is used.
    $zipUrl = 'https://github.com/hancom-io/devcenter-archive/raw/main/hwp-automation/' + [Uri]::EscapeDataString('보안모듈(Automation).zip')
    if (-not $PSCmdlet.ShouldProcess($zipUrl, 'Download the security module ZIP into a temporary folder')) { return }
    $staging = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ('hwp-security-module-' + [Guid]::NewGuid().ToString('N')))).FullName
    $zip = Join-Path $staging 'module.zip'
    Invoke-WebRequest -Uri $zipUrl -OutFile $zip -UseBasicParsing
    Expand-Archive -LiteralPath $zip -DestinationPath (Join-Path $staging 'x')
    $match = Get-ChildItem -LiteralPath (Join-Path $staging 'x') -Recurse -File -Filter ($moduleName + '.dll') |
        Where-Object { (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash -ceq $expectedHash } | Select-Object -First 1
    if (-not $match) {
        Remove-Item -LiteralPath $staging -Recurse -Force
        throw 'The downloaded ZIP holds no DLL matching the pinned SHA-256; verify the new official release before updating the pin.'
    }
    $ModulePath = $match.FullName
}
try {
$source = (Resolve-Path -LiteralPath $ModulePath).Path
if (-not [IO.File]::Exists($source) -or [IO.Path]::GetExtension($source) -ine '.dll') { throw 'ModulePath must be a DLL file.' }
if ((Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash -cne $expectedHash) { throw 'Unexpected DLL hash; verify the official distribution before updating the known pin.' }
if (-not [Environment]::Is64BitProcess -or -not [Environment]::UserInteractive -or
    [Diagnostics.Process]::GetCurrentProcess().SessionId -eq 0 -or
    [Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') { throw 'Use interactive Windows x64 PowerShell with -STA.' }
. (Join-Path $PSScriptRoot 'hancom-session.ps1')
$installRoot = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) ('Hancom\HwpAutomation\' + $expectedHash.Substring(0,16))
$destination = Join-Path $installRoot ($moduleName + '.dll')
if (-not $PSCmdlet.ShouldProcess($destination,"Install verified DLL; update HKCU\$subKey\$moduleName; test RegisterModule")) { return }
[IO.Directory]::CreateDirectory($installRoot) | Out-Null
if ([IO.File]::Exists($destination)) {
    if ((Get-FileHash -LiteralPath $destination -Algorithm SHA256).Hash -cne $expectedHash) { throw 'Existing destination DLL has unexpected contents; it was not overwritten.' }
} else { [IO.File]::Copy($source,$destination,$false) }
if ((Get-FileHash -LiteralPath $destination -Algorithm SHA256).Hash -cne $expectedHash) { throw 'Installed DLL hash mismatch.' }
$mutationStarted = $false
try {
    $mutationStarted = $true
    $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($subKey)
    try { $key.SetValue($moduleName,$destination,[Microsoft.Win32.RegistryValueKind]::String) }
    finally { $key.Dispose() }
    # A separate owned Hancom process tests the module; open user windows are left alone.
    $owner = $null; $exit = $null
    try {
        $owner = Start-OwnedHwp
        if (-not $owner.Hwp.RegisterModule('FilePathCheckDLL',$moduleName)) { throw 'Hancom rejected the security module.' }
    } finally {
        $exit = Stop-OwnedHwp $owner
    }
    if ($exit -eq 'terminated') { throw 'Owned Hancom did not exit normally; registration will be restored.' }
} catch {
    $primary = $_
    if ($mutationStarted) {
        try {
            $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($subKey)
            try {
                if ($hadValue) { $key.SetValue($moduleName,$oldValue,$oldKind) }
                else { $key.DeleteValue($moduleName,$false) }
            } finally { $key.Dispose() }
        } catch { throw "Setup failed: $($primary.Exception.Message). Registry rollback also failed: $($_.Exception.Message)" }
    }
    throw $primary
}
[pscustomobject]@{Action='Installed'; Path=$destination; Sha256=$expectedHash; RegisterModule=$true; PreviousPath=$oldValue}
} finally {
    # The installed copy lives under LOCALAPPDATA; the downloaded ZIP and its contents are not kept.
    if ($staging) { Remove-Item -LiteralPath $staging -Recurse -Force -ErrorAction SilentlyContinue }
}
