<#PSScriptInfo
.AUTHOR NGX Scripting
.CONTACT https://github.com/NGXScripting
#>

<#
.SYNOPSIS
    Moves each user and contact at a site into the OU of their department.

.DESCRIPTION
    Each standard department in employeeStandardizations.json has an OU: a path under the site's users OU, where
    {company} stands for the person's company OU (from their AD company attribute). Everyone under the
    users OU is checked; anyone elsewhere is moved there. Left alone, and counted:
      - disabled users, and the search scopes (environment.json) that settings.placement.exclude names (service, admin,
        test, ras, terminated ...; contractors are placed);
      - a department that isn't a standard one or alias (listed in the record), or a blank one;
      - a department OU that needs a company the account doesn't have, or doesn't exist in AD.
    Contacts go to settings.placement.contactOU when that is set. The first move that fails stops the
    run. Meant to run on a schedule (Update-ADEmployee already places the accounts it creates).
    With employee standardizations off (employeeStandardizations in environment.json), or on with no
    employeeStandardizations.json, it stops before reading AD.
    Every run writes a JSON record (toolkit.json runRecords): one item per move (outcome 'done')
    and per person left in place (outcome 'leftInPlace', with the reason), so the record names who
    needs a department or an OU fixed. The console lists both; the warnings sum the reasons.

.PARAMETER site
    Site code to process (one at a time). Omit to be prompted; required when run unattended.

.EXAMPLE
    .\Sync-ADPlacement.ps1 -site HQ -WhatIf
    Lists every move it would make, without making it. The record is written with whatIf true and
    '(WhatIf)' in its name.

.EXAMPLE
    .\Sync-ADPlacement.ps1 -site HQ
#>
[CmdletBinding(SupportsShouldProcess)]
param (
    [ValidateNotNullOrEmpty()]
    [string]$site
)

# Dot-sourced (VS Code's or the ISE's F5, '. .\Script.ps1'): run again in a scope of its own, then erase the
# parameter variables the dot-source left in the console, so every run starts clean. Read from
# the param block, so only this script's own parameters go (not -Verbose, -WhatIf ...), and no type is named
# that ConstrainedLanguage would refuse.
# -WhatIf:$false, or a -WhatIf run would skip the clean-up too
if ($MyInvocation.InvocationName -eq '.') {
    & $MyInvocation.MyCommand.Path @PSBoundParameters
    Remove-Variable -Name @($MyInvocation.MyCommand.ScriptBlock.Ast.ParamBlock.Parameters.Name.VariablePath.UserPath) -ErrorAction Ignore -WhatIf:$false
    return
}

#region [MODULES]

# ConstrainedLanguage (an AppLocker or WDAC policy that doesn't trust this script) blocks the .NET calls
# the modules make, so it's caught here, before they fail with a wall of errors. Silent when all is well.
# Write-Error, like a failed module import below: Write-Console lives in the modules
if ($ExecutionContext.SessionState.LanguageMode -ne 'FullLanguage') {
    Write-Error "This PowerShell session runs in $($ExecutionContext.SessionState.LanguageMode) mode (an AppLocker or WDAC policy). The toolkit needs FullLanguage: run it from a location the policy trusts, or sign the scripts. Nothing was read or changed."
    exit 1
}

# Load this toolkit copy's own modules by path, so two copies on one machine never mix.
$modulesRoot = Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'Modules'
try {
    Import-Module (Join-Path $modulesRoot 'ITAT.Global.Core') -Force -ErrorAction Stop
    Import-Module (Join-Path $modulesRoot 'ITAT.ActiveDirectory.Core') -Force -ErrorAction Stop
} catch {
    Write-Error "Required module failed to load: $_"
    exit 1
}

#endregion [MODULES]

#region [MAIN]

# Modules throw; only this block decides what to print and which exit code to return.
$exitCode = 0
$verboseRequested = ($VerbosePreference -ne 'SilentlyContinue')

# Set before the try, so the catch and finally can tell how far the run got
$runRecord = $null
$recordPath = $null
$currentAction = $null
$pendingMove = $null
$movedCount = 0
$skippedCount = 0

try {
    Show-ScriptBanner -scriptPath $PSCommandPath
    if ($WhatIfPreference) { Write-Console "WhatIf: nothing will be moved. The run record shows what would have happened." -kind warning }

    # --- Site ------------------------------------------------------------------
    if (-not $site) {
        if (-not [Environment]::UserInteractive) { throw "No site code supplied. Pass -site when running unattended." }
        Write-Console 'Enter site code: ' -kind prompt -noNewline
        $site = Read-Host
    }
    $selectedSite = $site.Trim().ToUpper()
    if (-not $selectedSite) { throw "No site code supplied." }
    if ($selectedSite -match '[,\s]') { throw "Only one site code may be supplied at a time." }

    Write-Console 'Loading' -kind section

    # --- Configuration ---------------------------------------------------------
    $config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment' -optional 'employeeStandardizations'
    $environment = $config['environment']
    $siteConfig = $environment.sites.$selectedSite
    if (-not $siteConfig) { throw "Site code '$selectedSite' is not defined in environment.json." }

    $standards = Get-Standardizations -config $config
    if (-not $standards.enabled) { throw "Employee standardizations are off (employeeStandardizations in environment.json), so there's nothing to place by." }
    if (-not ($standards.sites[$selectedSite] -and $standards.sites[$selectedSite]['department'])) {
        throw "employeeStandardizations.json has no departments for site '$selectedSite', so there's nothing to place by."
    }
    # Checked now, not after the moves, which is the wrong moment to find it missing
    $runRecordPath = [string](Get-ToolkitConfig -system 'Global' -configs 'toolkit')['toolkit'].runRecords.'Sync-ADPlacement'
    if (-not $runRecordPath) { throw "toolkit.json's runRecords has no path for Sync-ADPlacement." }
    $skipRules = Get-ScopeRules -config $config -site $selectedSite -names $standards.placement.exclude
    $companies = Get-CompanyLookup -config $config

    Initialize-ExternalModules -modules 'ActiveDirectory'

    # One domain controller that answers, used by every AD command in the run
    $domainController = Connect-DomainController -config $config
    Write-Console "Domain controller: $domainController" -kind detail

    $searchBase = "$($siteConfig.usersOU),$($environment.baseOU)"
    Write-Console "Site $selectedSite, searching $searchBase"

    # --- The run record --------------------------------------------------------
    # Written before any move, and stops the run if it can't be: no change to AD without a record
    $recordPath = Expand-PathToken -text $runRecordPath -tokens @{ site = $selectedSite }
    if ($WhatIfPreference) { $recordPath = $recordPath -replace '\.json$', ' (WhatIf).json' }

    $runRecord = New-RunRecord -scriptPath $PSCommandPath -domainController $domainController -sites @($selectedSite) -isWhatIf:$WhatIfPreference -inputs ([PSCustomObject]@{
            site       = $selectedSite
            searchBase = $searchBase
            exclude    = @($skipRules.names)
            contactOU  = $standards.placement.contactOU
        }) -counts ([PSCustomObject]@{
            users    = 0
            contacts = 0
            excluded = 0
            placed   = 0
            moved    = 0
            skipped  = 0
        })
    Export-JsonRecord -record $runRecord -path $recordPath | Out-Null

    # Rewritten after every move, so a run that is killed (a reboot, the task's time limit) still leaves what it did.
    # Dot-sourced, so it can set the exit code. Never fatal here: AD has already changed
    $saveProgress = {
        $runRecord.counts.moved = $movedCount
        try { Export-JsonRecord -record $runRecord -path $recordPath | Out-Null } catch { $exitCode = 1 }
    }

    # --- People ----------------------------------------------------------------
    Write-Console 'Placing Accounts' -kind section
    $users = @(Get-ADUser -SearchBase $searchBase -Filter * -Properties Department, Company, DisplayName, Enabled -ErrorAction Stop | Select-Object -Property *)
    $contacts = @(Get-ADObject -SearchBase $searchBase -LDAPFilter '(objectClass=contact)' -Properties Department, Company, DisplayName -ErrorAction Stop | Select-Object -Property *)
    $runRecord.counts.users = $users.Count
    $runRecord.counts.contacts = $contacts.Count

    $excludedCount = 0
    $placedCount = 0
    # Skips are summed once per reason in the warnings (an unknown department, a missing OU), and each
    # person left in place is an item too, so the record says who needs the department or OU fixed
    $skipReasons = [ordered]@{}
    $leaveInPlace = {
        param($reason, $departmentValue)
        $skipReasons[$reason] = 1 + [int]$skipReasons[$reason]
        $runRecord.items += [PSCustomObject]@{
            employee   = [string]$person.DisplayName
            username   = if ($isContact) { $null } else { [string]$person.SamAccountName }
            type       = if ($isContact) { 'contact' } else { 'user' }
            department = $departmentValue
            from       = $person.DistinguishedName -replace '^(?:[^,\\]|\\.)+,', ''
            to         = $null
            outcome    = 'leftInPlace'
            reason     = $reason
        }
        Write-Console $person.DisplayName -verb 'left' -reason $reason -kind warning
    }

    foreach ($person in @($users) + @($contacts)) {
        $isContact = $person.ObjectClass -eq 'contact'
        $personName = if ($isContact) { [string]$person.DisplayName } else { [string]$person.SamAccountName }

        # The same check Update-ADEmployee makes for the accounts it updates
        $placement = Resolve-AccountPlacement -account $person -standards $standards -environment $environment -site $selectedSite -skipRules $skipRules -nameToCode $companies.nameToCode
        switch ($placement.status) {
            'excluded' { $excludedCount++ }
            'leftInPlace' { & $leaveInPlace $placement.reason $placement.department; $skippedCount++ }
            'placed' { $placedCount++ }
        }
        if ($placement.status -ne 'move') { continue }
        $target = [PSCustomObject]@{ dn = $placement.to }

        $currentAction = "moving '$personName' to '$($target.dn)'"
        $pendingMove = [PSCustomObject]@{
            employee   = [string]$person.DisplayName
            username   = if ($isContact) { $null } else { [string]$person.SamAccountName }
            type       = if ($isContact) { 'contact' } else { 'user' }
            department = $placement.department
            from       = $placement.from
            to         = $target.dn
            outcome    = $null
            reason     = $null
        }
        if ($PSCmdlet.ShouldProcess($personName, "Move to $($target.dn)")) {
            Move-ADObject -Identity $person.DistinguishedName -TargetPath $target.dn -ErrorAction Stop
        }
        $pendingMove.outcome = 'done'
        $runRecord.items += $pendingMove
        $pendingMove = $null
        $currentAction = $null
        $movedCount++
        . $saveProgress
        Write-Console $person.DisplayName -verb 'moved' -reason "-> $(Get-OUPath $target.dn)" -kind success
    }

    foreach ($reason in $skipReasons.GetEnumerator()) {
        $message = "left in place: $($reason.Key) ($($reason.Value) $(if ($reason.Value -eq 1) { 'account' } else { 'accounts' }))"
        Write-Console $message -kind warning -hold
        $runRecord.warnings += [PSCustomObject]@{ item = ''; category = 'placement'; message = $message }
    }

    $runRecord.counts.excluded = $excludedCount
    $runRecord.counts.placed = $placedCount
    $runRecord.result = 'success'

    # --- Summary ---------------------------------------------------------------
    Write-Console 'Summary' -kind section
    $summaryCounts = [ordered]@{ 'Users' = $users.Count; 'Contacts' = $contacts.Count; 'Excluded' = $excludedCount; 'Already placed' = $placedCount; 'Moved' = $movedCount }
    if ($skippedCount) { $summaryCounts['Left in place'] = $skippedCount }
    Write-Console ('  ' + (@($summaryCounts.GetEnumerator() | ForEach-Object { "$($_.Key) $($_.Value)" }) -join ' | '))
    Write-Console ''
} catch {
    $exitCode = 1

    $failedContext = if ($currentAction) { "Stopped while $currentAction" } elseif ($selectedSite) { "Site $selectedSite" } else { '' }
    Write-ErrorReport -errorRecord $_ -heading 'PLACEMENT FAILED' -context $failedContext -recordPath $recordPath -Verbose:$verboseRequested

    if ($runRecord) {
        $runRecord.result = 'failed'
        $runRecord.error = Get-ErrorDetail -errorRecord $_

        # The move it stopped on, so the record shows exactly what failed
        if ($pendingMove) {
            $pendingMove.outcome = 'failed'
            $runRecord.items += $pendingMove
        }
    } else {
        Write-Console "No run record was written - the run failed before reaching it.`n" -kind detail
    }
} finally {
    # A run started inside the session (VS Code's Run dot-sources it) leaves no pinned DC behind
    if ($PSDefaultParameterValues) { $PSDefaultParameterValues.Remove('*-AD*:Server') }
    # The last write, whatever happened, so the moves made before a failure are always recorded
    if ($runRecord) {
        $runRecord.counts.moved = $movedCount
        $runRecord.counts.skipped = $skippedCount

        try {
            Export-JsonRecord -record $runRecord -path $recordPath | Out-Null

            $shownRecordPath = ConvertTo-DisplayPath -path $recordPath
            if ($shownRecordPath) { Write-Console "  Run record: $shownRecordPath`n" -kind detail }
        } catch {
            # Not fatal (AD already changed), but exit 1 so the missing record shows
            $exitCode = 1
            Write-Console "Could not write the run record to '$recordPath': $($_.Exception.Message)" -kind warning
        }
    }
}

exit $exitCode

#endregion [MAIN]
