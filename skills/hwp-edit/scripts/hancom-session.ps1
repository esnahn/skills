# Shared Hancom COM helpers (dot-source this file).
# Each run starts its own HWP process and only ever closes that process.
# Hancom windows the user already has open are recorded and never touched.
Set-StrictMode -Version Latest

if (-not ('HwpEdit.NativeWindow' -as [type])) {
    Add-Type -Namespace HwpEdit -Name NativeWindow -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll", SetLastError = true)]
public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint processId);
'@
}

if (-not ('HwpEdit.WindowList' -as [type])) {
    Add-Type -TypeDefinition @'
using System; using System.Collections.Generic; using System.Runtime.InteropServices; using System.Text;
namespace HwpEdit {
    public static class WindowList {
        delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);
        [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc callback, IntPtr lParam);
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr hWnd, StringBuilder name, int size);
        // Class names of the top-level windows of one process.
        public static string[] ClassNames(uint processId) {
            var names = new List<string>();
            EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p); if (p == processId) { var s = new StringBuilder(256); GetClassName(h, s, 256); names.Add(s.ToString()); } return true; }, IntPtr.Zero);
            return names.ToArray();
        }
    }
}
'@
}

function Get-HwpAutomationServer {
    # Hwp.exe from Hancom's automation class registration (security-module.md, Hancom COM registration).
    foreach ($view in 'WOW6432Node\CLSID','CLSID') {
        $key = [Microsoft.Win32.Registry]::ClassesRoot.OpenSubKey("$view\{2291CF00-64A1-4877-A9B4-68CFE89612D6}\LocalServer32", $false)
        if ($null -eq $key) { continue }
        try { $command = [string]$key.GetValue('') } finally { $key.Dispose() }
        $path = if ($command -match '^\s*"([^"]+)"') { $Matches[1] } else { ($command -replace '\s+[-/]\S+.*$', '').Trim() }
        if ($path -and [IO.File]::Exists($path)) { return $path }
    }
    throw 'Hancom automation COM is not registered (HWPFrame.HwpObject); see security-module.md, Hancom COM registration.'
}

function Assert-HwpAutomationHost {
    if ($env:OS -ne 'Windows_NT' -or -not [Environment]::Is64BitProcess -or
        -not [Environment]::UserInteractive -or [Diagnostics.Process]::GetCurrentProcess().SessionId -eq 0 -or
        [Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') { throw 'Use interactive Windows x64 PowerShell with -STA.' }
    $moduleKey = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey('Software\HNC\HwpAutomation\Modules',$false)
    try {
        if ($null -eq $moduleKey) { throw 'Hancom security module is not registered; user setup is required.' }
        $modulePath = [string]$moduleKey.GetValue('FilePathCheckerModuleExample')
        if (-not [IO.Path]::IsPathRooted($modulePath) -or -not [IO.File]::Exists($modulePath)) { throw 'Registered security DLL is missing.' }
    } finally { if ($null -ne $moduleKey) { $moduleKey.Dispose() } }
}

function Get-HwpDocumentFormat([string]$Path) {
    # Hancom format name per extension; open, save and reopen all use the document's own format.
    switch ([IO.Path]::GetExtension($Path).ToLowerInvariant()) {
        '.hwp' { return 'HWP' }
        '.hwpx' { return 'HWPX' }
        default { throw 'Document must be an existing .hwp or .hwpx file.' }
    }
}

function Open-SharedRead([string]$Path) {
    # Hancom keeps open documents locked; read-share lets us still read the saved file.
    return [IO.File]::Open($Path,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]'ReadWrite, Delete')
}

function Get-SharedFileHash([string]$Path) {
    $stream = Open-SharedRead $Path
    try { return (Get-FileHash -InputStream $stream -Algorithm SHA256).Hash } finally { $stream.Dispose() }
}

function Copy-SharedFile([string]$Source, [string]$Destination) {
    $reader = Open-SharedRead $Source
    try {
        $writer = [IO.File]::Open($Destination,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None)
        try { $reader.CopyTo($writer) } finally { $writer.Dispose() }
    } finally { $reader.Dispose() }
}

function Write-JsonFile($Value, [string]$Path) {
    [IO.File]::WriteAllText($Path, (ConvertTo-Json -InputObject $Value -Depth 40), [Text.UTF8Encoding]::new($false))
}

function Get-HwpProcessTable {
    $table = @{}
    foreach ($process in @(Get-Process -Name Hwp,Hwp64 -ErrorAction SilentlyContinue)) {
        $table[[int]$process.Id] = $process.StartTime.ToFileTimeUtc()
    }
    return $table
}

function Test-OwnedHwpAlive($Owner) {
    # PID plus start time, so a reused PID is never mistaken for ours.
    $process = Get-Process -Id $Owner.ProcessId -ErrorAction SilentlyContinue
    return ($null -ne $process -and $process.ProcessName -in @('Hwp','Hwp64') -and
        $process.StartTime.ToFileTimeUtc() -eq $Owner.StartTime)
}

function Start-OwnedHwp {
    $before = Get-HwpProcessTable
    # When COM itself launches Hancom, Hancom activates its (hidden) window and takes the focus from the
    # user's window. Started here with a hidden window instead, it cannot take the foreground, and COM
    # connects to it once it has registered its class: it creates an "ATL:" window at that point. Connecting
    # earlier makes COM launch a second server ("-Automation -Embedding"); that one is also ours and stopped.
    $started = Start-Process -FilePath (Get-HwpAutomationServer) -ArgumentList '-Automation' -WindowStyle Hidden -PassThru
    $deadline = [DateTime]::UtcNow.AddSeconds(30)
    while (-not $started.HasExited -and [DateTime]::UtcNow -lt $deadline -and
        -not (@([HwpEdit.WindowList]::ClassNames([uint32]$started.Id)) -like 'ATL:*')) { Start-Sleep -Milliseconds 100 }
    Start-Sleep -Milliseconds 300
    try { $hwp = New-Object -ComObject HWPFrame.HwpObject }
    catch {
        if (-not $started.HasExited) { Stop-Process -Id $started.Id -Force -ErrorAction SilentlyContinue }
        throw "Starting Hancom through COM failed (is HWPFrame.HwpObject registered? see security-module.md): $($_.Exception.Message)"
    }
    try {
        # A freshly started Hancom can take a moment to create its window; wait for it rather than fail.
        $window = $null; $deadline = [DateTime]::UtcNow.AddSeconds(20)
        while ($true) {
            try { $window = $hwp.XHwpWindows.Active_XHwpWindow } catch { $window = $null }
            if ($null -ne $window -or [DateTime]::UtcNow -ge $deadline) { break }
            Start-Sleep -Milliseconds 250
        }
        if ($null -eq $window) { throw 'Hancom started but reported no active window within 20 s.' }
        $handle = [IntPtr][long]$window.WindowHandle
        [uint32]$processId = 0
        [void][HwpEdit.NativeWindow]::GetWindowThreadProcessId($handle, [ref]$processId)
        if ($processId -eq 0) { throw 'Could not identify the Hancom process behind the COM object.' }
        if ($before.ContainsKey([int]$processId)) {
            throw "COM returned a preexisting Hancom process ($processId); it was left untouched."
        }
        $process = Get-Process -Id $processId
        if ($process.ProcessName -notin @('Hwp','Hwp64')) { throw "Unexpected COM server process: $($process.ProcessName)" }
        # Every Hancom process that appeared during this start is ours: the one started above and any server
        # COM launched for the connection. All but the one holding the object are stopped when the run ends.
        # A Hancom the user opens meanwhile has no -Embedding argument and is left alone.
        $startedAt = $started.StartTime
        $extra = @(Get-CimInstance Win32_Process -Filter "Name='Hwp.exe' OR Name='Hwp64.exe'" | Where-Object {
                $id = [int]$_.ProcessId
                $id -ne $processId -and -not $before.ContainsKey($id) -and
                ($id -eq $started.Id -or ($_.CommandLine -match '(^|\s)-Embedding(\s|$)' -and $_.CreationDate -ge $startedAt))
            } | ForEach-Object { $p = Get-Process -Id $_.ProcessId -ErrorAction SilentlyContinue; if ($p) { [pscustomobject]@{ ProcessId = [int]$p.Id; StartTime = $p.StartTime.ToFileTimeUtc() } } })
        # The build that verified facts are tagged with (references/verified-api.md).
        $executable = [string]$process.Path
        $build = if ($executable) { [string](Get-Item -LiteralPath $executable).VersionInfo.FileVersion } else { '' }
        return [pscustomobject]@{
            Hwp = $hwp
            ProcessId = [int]$processId
            StartTime = $process.StartTime.ToFileTimeUtc()
            Preexisting = @($before.Keys)
            Extra = $extra
            Executable = $executable
            Build = $(if ($build) { $build } else { 'unknown' })
        }
    } catch {
        # Release our reference only; never Clear/Quit a process we do not own.
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($hwp) | Out-Null
        if (-not $started.HasExited) { Stop-Process -Id $started.Id -Force -ErrorAction SilentlyContinue }
        throw
    }
}

function Start-HwpWatchdog($Owner, [int]$Seconds) {
    # A Hancom dialog blocks the COM call it interrupts, and so the whole run. A separate hidden process
    # stops the owned Hancom (PID plus start time) after $Seconds; the blocked call then fails and the run
    # unwinds without publishing. Exit code 3 means the watchdog stopped Hancom.
    if ($null -eq $Owner -or $Seconds -le 0) { return $null }
    $command = "Start-Sleep -Seconds $Seconds; `$p = Get-Process -Id $($Owner.ProcessId) -ErrorAction SilentlyContinue; " +
        "if (`$p -and `$p.StartTime.ToFileTimeUtc() -eq $($Owner.StartTime)) { Stop-Process -Id $($Owner.ProcessId) -Force; exit 3 }; exit 0"
    $shell = (Get-Process -Id $PID).Path
    return Start-Process -FilePath $shell -ArgumentList '-NoProfile','-NonInteractive','-Command',$command -WindowStyle Hidden -PassThru
}

function Stop-HwpWatchdog($Watchdog) {
    # Returns $true when the watchdog had already stopped Hancom (timeout), $false otherwise.
    if ($null -eq $Watchdog) { return $false }
    if ($Watchdog.HasExited) { return ($Watchdog.ExitCode -eq 3) }
    Stop-Process -Id $Watchdog.Id -Force -ErrorAction SilentlyContinue
    return $false
}

function Initialize-OwnedHwp($Owner) {
    # The security module must be accepted before any document is opened.
    # The window is already hidden (Start-OwnedHwp); setting Visible here would only move the focus.
    if (-not $Owner.Hwp.RegisterModule('FilePathCheckDLL','FilePathCheckerModuleExample')) { throw 'RegisterModule failed.' }
}

function Open-HwpDocument($Hwp, [string]$Path, [string]$Format) {
    if (-not $Hwp.Open($Path,$Format,'lock:false;forceopen:true;suspendpassword:true;versionwarning:false')) { throw "$Format open failed: $Path" }
}

function Get-HwpTextExport($Hwp, [string]$Format, [string]$Option = '') {
    # GetTextFile exports to a non-HWP format. On a document that has used
    # 변경 내용 추적, Hancom first asks "선택한 파일 형식으로 저장할까요?" [저장(Y)/취소(N)],
    # which blocks a hidden automation process. The export is read-only, so answer
    # that one prompt with Yes/OK for the duration of the call and restore the mode.
    $old = $Hwp.SetMessageBoxMode(0x10010)
    try { return [string]$Hwp.GetTextFile($Format, $Option) }
    finally { [void]$Hwp.SetMessageBoxMode($old) }
}

function Export-HwpBlock($Hwp, [string]$Format = 'HWPML2X') {
    # The selected block as a document string: 'HWPML2X' (XML text that can be edited) or 'HWP' (base64).
    # Unlike Copy/Paste it does not touch the system clipboard. Insert it with Import-HwpBlock.
    $data = Get-HwpTextExport $Hwp $Format 'saveblock'
    if ([string]::IsNullOrEmpty($data)) { throw 'Export-HwpBlock: no block is selected.' }
    return $data
}

function Import-HwpBlock($Hwp, [string]$Data, [string]$Format = 'HWPML2X') {
    # Inserts a block from Export-HwpBlock at the caret; its paragraphs keep their paragraph and
    # character shapes (existing shape IDs are reused).
    if ([int]$Hwp.SetTextFile($Data, $Format, 'insertfile') -ne 1) { throw "Import-HwpBlock: SetTextFile($Format) failed." }
}

function ConvertFrom-HwpTextReference([string]$Text) {
    # The TEXT export writes some characters as numeric references ("•" as "&#8226;"); restore them.
    return [regex]::Replace($Text, '&#(\d+);', { param($m) [char]::ConvertFromUtf32([int]$m.Groups[1].Value) })
}

function Read-HwpXmlDocument($Hwp) {
    # The open document as HWPML; task scripts and probes read shapes and structure back from it.
    $xml = New-Object Xml.XmlDocument
    $xml.PreserveWhitespace = $true
    $xml.XmlResolver = $null
    $xml.LoadXml((Get-HwpTextExport $Hwp 'HWPML2X' ''))
    return ,$xml
}

function Select-HwpParagraphText($Hwp, [int]$Para, [string]$Expected, [int]$Start = 0, [int]$MaxExtra = 8) {
    # Selects paragraph $Para of the current list from $Start to the end of its text and returns the end
    # position. Inline elements such as <LINEBREAK/> take a position but are missing from HWPML CHAR text,
    # so try the text length plus 0..MaxExtra and keep the block whose text, line breaks removed, matches.
    # The export of a block from position 0 also starts with the paragraph's bullet or number ("○ "), which
    # is not CHAR text either; from position 0 a short prefix before the whole expected text is accepted.
    # The TEXT export writes some characters as numeric references ("•" as "&#8226;"); they are decoded.
    $want = $Expected -replace "[`r`n]", ''
    for ($extra = 0; $extra -le $MaxExtra; $extra++) {
        $end = $Start + $want.Length + $extra
        $Hwp.HAction.Run('Cancel') | Out-Null
        $Hwp.SelectText($Para, $Start, $Para, $end) | Out-Null
        $got = ConvertFrom-HwpTextReference ((Get-HwpTextExport $Hwp 'TEXT' 'saveblock') -replace "[`r`n]", '')
        if ($got -ceq $want) { return $end }
        if ($Start -eq 0 -and $want.Length -gt 0 -and $got.Length -gt $want.Length -and $got.Length - $want.Length -le 16 -and
            $got.EndsWith($want, [StringComparison]::Ordinal)) { return $end }
    }
    $Hwp.HAction.Run('Cancel') | Out-Null
    throw "Paragraph $Para text did not match the expected text within $MaxExtra extra positions."
}

function Stop-OwnedHwp($Owner, [switch]$ClearDocument) {
    # Returns 'exited' after a normal Quit, 'terminated' when the owned process had to be stopped.
    if ($null -eq $Owner) { return 'none' }
    $hwp = $Owner.Hwp
    try {
        if ($ClearDocument) { try { $hwp.Clear(1) | Out-Null } catch { } }
        try { $hwp.Quit() | Out-Null } catch { }
    } finally {
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($hwp) | Out-Null
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
    try {
        $deadline = [DateTime]::UtcNow.AddSeconds(15)
        while ((Test-OwnedHwpAlive $Owner) -and [DateTime]::UtcNow -lt $deadline) { Start-Sleep -Milliseconds 200 }
        if (-not (Test-OwnedHwpAlive $Owner)) { return 'exited' }
        Stop-Process -Id $Owner.ProcessId -Force
        $deadline = [DateTime]::UtcNow.AddSeconds(5)
        while ((Test-OwnedHwpAlive $Owner) -and [DateTime]::UtcNow -lt $deadline) { Start-Sleep -Milliseconds 100 }
        if (Test-OwnedHwpAlive $Owner) { throw "Owned Hancom process $($Owner.ProcessId) could not be stopped." }
        return 'terminated'
    } finally {
        # Other Hancom processes of this start (Start-OwnedHwp): they hold no document; PID plus start time.
        foreach ($other in @($Owner.Extra)) {
            if ($null -ne $other -and (Test-OwnedHwpAlive $other)) { Stop-Process -Id $other.ProcessId -Force -ErrorAction SilentlyContinue }
        }
    }
}
