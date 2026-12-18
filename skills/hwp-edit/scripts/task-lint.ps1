# Pre-flight lint of a task script (dot-source this file). hwp-edit.ps1 runs it on -TaskScript before
# starting Hancom; -Mode Lint runs it alone. Errors are problems to fix in the task script and stop the run.
# Warnings name COM members with no entry in references/verified-api.md: allowed (the ledger does not cover
# every feature yet), but unverified, so check their effect and record them once they are confirmed.
Set-StrictMode -Version Latest

function Get-HwpLedgerNames([string]$LedgerPath) {
    # Every backticked name in the ledger's Index table, reduced to its last member (HSet.SetItem -> SetItem).
    $names = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $inIndex = $false
    foreach ($line in [IO.File]::ReadAllLines($LedgerPath)) {
        if ($line -match '^## ') { $inIndex = ($line -match '^## Index') ; continue }
        if (-not $inIndex -or $line -notmatch '^\|') { continue }
        foreach ($m in [regex]::Matches($line, '`([^`]+)`')) {
            $name = ($m.Groups[1].Value -replace '\(.*$', '') -replace '^.*\.', ''
            if ($name) { [void]$names.Add($name) }
        }
    }
    return ,$names
}

function Get-HwpFunctionNames([string[]]$Paths) {
    # Names of the functions the files define at any depth.
    $names = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($file in $Paths) {
        $parsed = [Management.Automation.Language.Parser]::ParseFile($file, [ref]$null, [ref]$null)
        foreach ($definition in $parsed.FindAll({ param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
            [void]$names.Add($definition.Name)
        }
    }
    return ,$names
}

function Test-HwpTaskScript([string]$Path) {
    $ledger = Join-Path $PSScriptRoot '..\references\verified-api.md'
    $known = Get-HwpLedgerNames $ledger
    $findings = New-Object 'System.Collections.Generic.List[string]'
    $bytes = [IO.File]::ReadAllBytes($Path)
    if (-not ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF)) {
        $findings.Add('Encoding: save the task script as UTF-8 with BOM.')
    }
    $tokens = $null; $errors = $null
    $ast = [Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tokens, [ref]$errors)
    foreach ($e in @($errors)) { $findings.Add("Syntax (line $($e.Extent.StartLineNumber)): $($e.Message)") }

    # The task script runs in a module of its own (New-HwpTaskModule): of the skill's functions it has only
    # those of hwp-document.ps1. Calling another (Write-JsonFile, Get-Geometry, ...) would fail once Hancom runs.
    $available = Get-HwpFunctionNames @((Join-Path $PSScriptRoot 'hwp-document.ps1'))
    $runnerOnly = Get-HwpFunctionNames @((Join-Path $PSScriptRoot 'hancom-session.ps1'), (Join-Path $PSScriptRoot 'hwp-reading.ps1'), (Join-Path $PSScriptRoot 'hwp-edit.ps1'))
    $own = Get-HwpFunctionNames @($Path)
    $renamed = @{ 'Read-HwpMarkup' = 'Read-HwpXmlDocument' }
    foreach ($command in $ast.FindAll({ param($n) $n -is [Management.Automation.Language.CommandAst] }, $true)) {
        $name = $command.GetCommandName()
        if (-not $name) { continue }
        $line = $command.Extent.StartLineNumber
        if ($renamed.ContainsKey($name)) { $findings.Add("Line ${line}: $name was renamed; call $($renamed[$name]).") }
        elseif ($runnerOnly.Contains($name) -and -not $available.Contains($name) -and -not $own.Contains($name)) {
            $findings.Add("Line ${line}: $name belongs to the runner; a task script has only `$Hwp and the functions of scripts/hwp-document.ps1.")
        }
    }

    $unlisted = New-Object 'System.Collections.Generic.SortedSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($member in $ast.FindAll({ param($n) $n -is [Management.Automation.Language.MemberExpressionAst] }, $true)) {
        $memberName = [string]$member.Member.Extent.Text.Trim("'", '"')
        $line = $member.Extent.StartLineNumber
        if ($memberName -ieq 'GetTextFile') { $findings.Add("Line ${line}: call Get-HwpTextExport instead of GetTextFile (a direct call blocks on the tracked-change save prompt).") }
        $target = $member.Expression.Extent.Text
        if ($target -imatch '^\$hwp$' -and $memberName -in @('Open','Save','SaveAs','Clear','Quit')) {
            $findings.Add("Line ${line}: `$Hwp.$memberName is the runner's job; a task script must not open, save, clear, or quit documents."); continue
        }
        if ($member -is [Management.Automation.Language.InvokeMemberExpressionAst] -and $memberName -ieq 'Run' -and $member.Arguments.Count -ge 1 -and
            $member.Arguments[0] -is [Management.Automation.Language.StringConstantExpressionAst] -and $member.Arguments[0].Value -match '^File(New|Open|Save|SaveAs|Close|Quit)') {
            $findings.Add("Line ${line}: Run('$($member.Arguments[0].Value)') is the runner's job; a task script must not open, save, close, or quit documents."); continue
        }
        # Members called on the Hancom object itself, e.g. $Hwp.SelectText(...), $Hwp.PageCount.
        if ($target -imatch '^\$hwp$' -and $memberName -notin @('HAction','HParameterSet')) { [void]$unlisted.Add($memberName) }
        # Parameter sets, e.g. $Hwp.HParameterSet.HCharShape.
        if ($target -imatch '\.HParameterSet$') { [void]$unlisted.Add($memberName) }
        # Actions named by string, e.g. $Hwp.HAction.Run('BreakPara'), GetDefault/Execute('CharShape', ...), CreateAction('TableCreate').
        if ($member -is [Management.Automation.Language.InvokeMemberExpressionAst] -and $memberName -in @('Run','Execute','GetDefault','CreateAction') -and
            $member.Arguments.Count -ge 1 -and $member.Arguments[0] -is [Management.Automation.Language.StringConstantExpressionAst]) {
            [void]$unlisted.Add($member.Arguments[0].Value)
        }
    }
    $missing = @($unlisted | Where-Object { -not $known.Contains($_) -and $_ -ine 'GetTextFile' })
    $warnings = @(if ($missing.Count) { "Unverified (no verified-api.md Index entry): $($missing -join ', '). Check their effect in Test-HwpEdit and record them once confirmed." })
    return [pscustomobject]@{ Errors = @($findings); Warnings = $warnings }
}
