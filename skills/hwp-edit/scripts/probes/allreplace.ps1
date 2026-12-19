# AllReplace (FindReplace parameter set): does whole-document replacement work, and does Execute's
# return value tell whether anything was replaced? Ledger: references/verified-api.md (AllReplace).
function Invoke-HwpProbe {
    param($Hwp)
    Add-HwpText $Hwp 'alpha beta alpha'

    function Get-ProbeText { (Get-HwpTextExport $Hwp 'TEXT' '').Trim() }
    function Invoke-ProbeReplace([string]$Find, [string]$Replace, [string]$Cursor) {
        if ($Cursor -eq 'start') { $Hwp.MovePos(2,0,0) | Out-Null } else { $Hwp.MovePos(3,0,0) | Out-Null }
        $set = $Hwp.HParameterSet.HFindReplace
        $Hwp.HAction.GetDefault('AllReplace', $set.HSet) | Out-Null
        $set.FindString = $Find; $set.ReplaceString = $Replace; $set.IgnoreMessage = 1; $set.Direction = 2
        $returned = $Hwp.HAction.Execute('AllReplace', $set.HSet)
        [ordered]@{ find = $Find; replace = $Replace; cursor = $Cursor; returned = [bool]$returned; textAfter = (Get-ProbeText) }
    }
    $cases = @(
        Invoke-ProbeReplace 'beta' 'delta' 'start'     # one hit, cursor at document start
        Invoke-ProbeReplace 'alpha' 'gamma' 'start'    # two hits, cursor at document start
        Invoke-ProbeReplace 'delta' 'beta' 'end'       # one hit, cursor at document end
        Invoke-ProbeReplace 'zzz' 'yyy' 'start'        # no hit
    )
    $applied = ((Get-ProbeText) -ceq 'gamma beta gamma')
    $differ = (@($cases | ForEach-Object { $_.returned } | Select-Object -Unique).Count -gt 1)
    # Invoke-HwpReplaceAll (hwp-document.ps1): replaces after confirming the count; a wrong count throws
    # before anything changes.
    Invoke-HwpReplaceAll $Hwp 'gamma' 'omega' 2
    $helperText = (Get-HwpDocumentText $Hwp).Trim()
    $wrongCount = try { Invoke-HwpReplaceAll $Hwp 'omega' 'x' 3; 'no error' } catch { $_.Exception.Message }
    $afterWrong = (Get-HwpDocumentText $Hwp).Trim()
    return [ordered]@{
        cases = $cases
        allReplacementsApplied = $applied
        returnValuesDiffer = $differ
        helperText = $helperText
        wrongCount = $wrongCount
        checks = [ordered]@{
            everyOccurrenceReplaced = $applied; returnValueFollowsCursorNotResult = $differ
            helperReplaces = ($helperText -ceq 'omega beta omega')
            helperRefusesWrongCount = ($wrongCount -like '*occurs 2 times, expected 3*' -and $afterWrong -ceq $helperText)
        }
    }
}
