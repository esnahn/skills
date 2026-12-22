[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$InputPath,
    # A new folder: document.md, and the document's pictures in document_assets.
    [Parameter(Mandatory=$true)][string]$OutputPath
)
# Reads a .hwp or .hwpx for its content only, through rhwp (setup-rhwp.ps1), without starting Hancom. Never the
# basis of an edit: that is hwp-edit.ps1 -Mode Inspect, which reads through Hancom.
# Exits 2, writing nothing, for a document whose text rhwp gets wrong, and names the reason; read that one with
# Inspect. Exits 1 on any other failure (rhwp not installed, a file it cannot open).
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
# Not hancom-session.ps1: loading it takes longer than the reading itself, and nothing here needs Hancom.
. (Join-Path $PSScriptRoot 'hwp-reading.ps1')

function Invoke-Rhwp([string[]]$Arguments) {
    # rhwp writes UTF-8; its messages go to stderr.
    $start = New-Object Diagnostics.ProcessStartInfo($rhwp.Path)
    foreach ($argument in $Arguments) { $start.ArgumentList.Add($argument) }
    $start.UseShellExecute = $false; $start.CreateNoWindow = $true
    $start.RedirectStandardOutput = $true; $start.RedirectStandardError = $true
    $start.StandardOutputEncoding = [Text.Encoding]::UTF8; $start.StandardErrorEncoding = [Text.Encoding]::UTF8
    $process = [Diagnostics.Process]::Start($start)
    try {
        $errors = $process.StandardError.ReadToEndAsync()
        $text = $process.StandardOutput.ReadToEnd()
        $process.WaitForExit()
        if ($process.ExitCode -ne 0) { throw "rhwp $($Arguments[0]) failed ($($process.ExitCode)): $($errors.Result.Trim()) $($text.Trim())" }
        return $text
    } finally { $process.Dispose() }
}

$source = (Resolve-Path -LiteralPath $InputPath).Path
$extension = [IO.Path]::GetExtension($source).ToLowerInvariant()
if ($extension -notin '.hwp', '.hwpx') { throw 'Document must be an existing .hwp or .hwpx file.' }
$output = [IO.Path]::GetFullPath($OutputPath)
if (Test-Path -LiteralPath $output) { throw 'Output already exists; choose a new path.' }
$rhwp = & (Join-Path $PSScriptRoot 'setup-rhwp.ps1') -Mode Check
if (-not $rhwp.Verified) { throw 'rhwp is not installed (setup-rhwp.ps1); see SKILL.md, Read only, for reading without it.' }

$work = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ('hwp-read-' + [Guid]::NewGuid().ToString('N')))).FullName
try {
    # A copy through a shared read, so the document may be open in the user's Hancom.
    $copy = Join-Path $work "document$extension"
    $reader = [IO.File]::Open($source, 'Open', 'Read', 'ReadWrite, Delete')
    try {
        $writer = [IO.File]::Create($copy)
        try { $reader.CopyTo($writer) } finally { $writer.Dispose() }
    } finally { $reader.Dispose() }
    $reason = $null
    if (Test-HwpTrackedChange $copy) {
        $reason = 'it holds tracked changes (변경 내용 추적), and rhwp gives deleted text as if it were still there'
    } else {
        $fields = Invoke-Rhwp @('fields', $copy, '--json') | ConvertFrom-Json
        $empty = @($fields.fields | Where-Object { $_.fieldType -eq 'ClickHere' -and -not $_.value })
        if ($empty.Count) { $reason = "it has $($empty.Count) unfilled 누름틀, whose guide text rhwp drops or moves" }
    }
    if ($reason) {
        [Console]::Error.WriteLine("Not read: $reason. Read it with hwp-edit.ps1 -Mode Inspect (document.txt).")
        exit 2
    }
    $pagesFolder = Join-Path $work 'pages'
    Invoke-Rhwp @('export-markdown', $copy, '-o', $pagesFolder) | Out-Null
    $pages = @(Get-ChildItem -LiteralPath $pagesFolder -File -Filter *.md | Sort-Object { [int][regex]::Match($_.BaseName, '\d+$').Value })
    if (-not $pages.Count) { throw 'rhwp wrote no pages.' }
    $number = 0
    $text = foreach ($page in $pages) { $number++; "<!-- page $number -->`n" + [IO.File]::ReadAllText($page.FullName).Trim() + "`n" }
    [IO.Directory]::CreateDirectory($output) | Out-Null
    [IO.File]::WriteAllText((Join-Path $output 'document.md'), ($text -join "`n"), [Text.UTF8Encoding]::new($false))
    foreach ($assets in Get-ChildItem -LiteralPath $pagesFolder -Directory) { Copy-Item -LiteralPath $assets.FullName -Destination $output -Recurse }
    Write-Output "Read $($pages.Count) page(s) (rhwp $($rhwp.Version)): $(Join-Path $output 'document.md')"
} finally { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }
