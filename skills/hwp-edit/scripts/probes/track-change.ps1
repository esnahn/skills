function Invoke-HwpProbe {
    param($Hwp)
    # Tracked changes (변경 내용 추적): the IsTrackChange property and the
    # TrackChangeApplyAll action. Read-HwpXmlDocument does not show tracked-change
    # marks, so each state is observed by saving an HWPX copy to the temp
    # folder and reading Contents/section0.xml and header.xml.
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $obs = [ordered]@{}
    $script:TcProbeDir = Join-Path ([IO.Path]::GetTempPath()) ("hwp-tc-probe-" + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $script:TcProbeDir | Out-Null
    $script:TcProbeN = 0
    function Get-TcState {
        $script:TcProbeN++
        $p = Join-Path $script:TcProbeDir ("s$($script:TcProbeN).hwpx")
        [void]$Hwp.SaveAs($p, 'HWPX', '')
        $z = [IO.Compression.ZipFile]::OpenRead($p)
        $r = New-Object IO.StreamReader($z.GetEntry('Contents/section0.xml').Open()); $sec = $r.ReadToEnd(); $r.Close()
        $r = New-Object IO.StreamReader($z.GetEntry('Contents/header.xml').Open()); $hdr = $r.ReadToEnd(); $r.Close()
        $z.Dispose()
        return [ordered]@{
            isTrackChange = [string]$Hwp.IsTrackChange
            config        = [regex]::Match($hdr, '<hh:trackcha[n]?geConfig[^>]*>').Value
            records       = [regex]::Match($hdr, '<hh:trackChanges [^>]*>').Value
            insertBegin   = [regex]::Matches($sec, '<hp:insertBegin').Count
            deleteBegin   = [regex]::Matches($sec, '<hp:deleteBegin').Count
            # Through Get-HwpTextExport: on a tracked document a raw GetTextFile raises a save prompt.
            text          = Get-HwpTextExport $Hwp 'TEXT' ''
        }
    }
    if ((Get-HwpTextExport $Hwp 'TEXT' '') -match '^\s*$') {
        # Blank document: type text, turn tracking on, then edit under tracking.
        $set = $Hwp.HParameterSet.HInsertText; $set.Text = 'alpha beta gamma'; [void]$Hwp.HAction.Execute('InsertText', $set.HSet)
        $obs.blank_initial = Get-TcState
        $Hwp.IsTrackChange = $true
        [void]$Hwp.HAction.Run('MoveDocBegin')
        # Text in a document's first paragraph starts at 16, after the section and column controls.
        [void]$Hwp.SelectText(0, 16, 0, 22); [void]$Hwp.HAction.Run('Delete')
        [void]$Hwp.HAction.Run('MoveDocEnd')
        $set = $Hwp.HParameterSet.HInsertText; $set.Text = ' delta'; [void]$Hwp.HAction.Execute('InsertText', $set.HSet)
    }
    $obs.initial = Get-TcState
    $Hwp.IsTrackChange = $false
    $obs.afterOff = Get-TcState
    $obs.run_ApplyAll = [string]$Hwp.HAction.Run('TrackChangeApplyAll')
    $obs.afterApplyAll = Get-TcState
    # Typing after tracking is off must create no new marks.
    [void]$Hwp.HAction.Run('MoveDocEnd')
    $set = $Hwp.HParameterSet.HInsertText; $set.Text = ' omega'; [void]$Hwp.HAction.Execute('InsertText', $set.HSet)
    $obs.afterTypingOff = Get-TcState
    foreach ($k in @($obs.Keys)) { if ($obs[$k] -is [System.Collections.IDictionary]) { $t = $obs[$k].text; $obs[$k].text = if ($t.Length -gt 80) { $t.Substring($t.Length - 80) } else { $t } } }
    Remove-Item -Recurse -Force $script:TcProbeDir
    function Test-TcFlag([string]$Config) { $m = [regex]::Match($Config, 'flags="(\d+)"'); return ($m.Success -and ([int]$m.Groups[1].Value -band 1) -eq 1) }
    $obs.checks = [ordered]@{
        trackingOnSetsFlagBit = ($obs.initial.isTrackChange -ceq '1' -and (Test-TcFlag $obs.initial.config))
        editsUnderTrackingLeaveMarks = ($obs.initial.insertBegin -ge 1 -and $obs.initial.deleteBegin -ge 1 -and $obs.initial.records -ne '')
        trackingOffKeepsMarks = ($obs.afterOff.isTrackChange -ceq '0' -and -not (Test-TcFlag $obs.afterOff.config) -and $obs.afterOff.insertBegin -ge 1)
        applyAllReturnsFalse = ($obs.run_ApplyAll -ceq 'False')
        applyAllRemovesMarksKeepsText = ($obs.afterApplyAll.insertBegin -eq 0 -and $obs.afterApplyAll.deleteBegin -eq 0 -and $obs.afterApplyAll.records -ceq '' -and $obs.afterApplyAll.text -ceq $obs.afterOff.text)
        typingAfterOffAddsNoMarks = ($obs.afterTypingOff.insertBegin -eq 0 -and $obs.afterTypingOff.text -like '*omega*')
    }
    return $obs
}
