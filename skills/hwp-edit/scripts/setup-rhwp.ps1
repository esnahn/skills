[CmdletBinding(SupportsShouldProcess=$true)]
param(
    [ValidateSet('Check','Install')][string]$Mode = 'Check',
    [string]$From,
    [switch]$Download,
    [string]$RhwpRoot = (Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Hancom\HwpAutomation\rhwp')
)
# rhwp (https://github.com/edwardkim/rhwp, MIT), the optional reader behind hwp-read.ps1, kept per user
# outside the skill. Check only reads. Install takes the official release archive from -From (a folder holding
# it) or downloads it (-Download), and accepts it only when its SHA-256 matches: rhwp.exe is not code-signed.
# To move to another release, change the version and both hashes, then repeat the comparison in
# references/validation.md.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$version = 'v0.9.3'
$archiveName = "rhwp-$version-windows-x86_64.zip"
$archiveUrl = "https://github.com/edwardkim/rhwp/releases/download/$version/$archiveName"
$archiveSha = '07054649E84507C05BD412FAC9C95A45B002B36C6403E2B5EFDB53DF30B9AE8C'
$executableSha = '2DBC20C86FDF8AA2F7B1309FA197EAB79D226C55A30BA8F414955A06CB67C0E7'
$folder = Join-Path $RhwpRoot $version
$executable = Join-Path $folder 'rhwp.exe'

function Get-RhwpState {
    $present = [IO.File]::Exists($executable)
    $verified = $present -and (Get-FileHash -LiteralPath $executable -Algorithm SHA256).Hash -ceq $executableSha
    [pscustomobject]@{Version=$version; Present=$present; Verified=$verified; Path=$executable}
}

$state = Get-RhwpState
if ($Mode -eq 'Check' -or $state.Verified) { $state; return }
if (-not $From -and -not $Download) { throw 'Install needs -From <folder with the release archive> or -Download (official release, 32.5 MB; ask the user first).' }
if (Test-Path -LiteralPath $folder) { throw "$folder exists without the expected rhwp.exe; it was not overwritten." }
if (-not $PSCmdlet.ShouldProcess($folder, "Install verified $archiveName")) { return }
$staging = [IO.Directory]::CreateDirectory((Join-Path $RhwpRoot ('.staging-' + [Guid]::NewGuid().ToString('N')))).FullName
try {
    $archive = Join-Path $staging $archiveName
    if ($From) {
        $copy = Join-Path (Resolve-Path -LiteralPath $From).Path $archiveName
        if (-not [IO.File]::Exists($copy)) { throw "No $archiveName in $From." }
        [IO.File]::Copy($copy, $archive, $false)
    } else { Invoke-WebRequest -Uri $archiveUrl -OutFile $archive -UseBasicParsing }
    if ((Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash -cne $archiveSha) { throw "$archiveName does not match the pinned SHA-256; nothing was installed." }
    # The archive holds one folder, rhwp, with rhwp.exe and the licence notices that go with it.
    Expand-Archive -LiteralPath $archive -DestinationPath (Join-Path $staging 'files')
    [IO.Directory]::Move((Join-Path $staging 'files\rhwp'), $folder)
} finally {
    Remove-Item -LiteralPath $staging -Recurse -Force -ErrorAction SilentlyContinue
}
$state = Get-RhwpState
if (-not $state.Verified) { throw "The installed $executable does not match the pinned SHA-256." }
$state
