<#PSScriptInfo
.AUTHOR NGX Scripting
.CONTACT https://github.com/NGXScripting
#>

<#
.SYNOPSIS
    Puts each user at a site into the department group and the role group that match their AD department and job title.

.DESCRIPTION
    Rules come from rbacGroupings.json, per site. It reads the site's normal search (searchOU in
    environment.json) and skips the search scopes there that rbacGroupings.json's global.exclude
    names (service, admin, test ...; contractors are grouped). Two scopes:
      departments  each user's department -> its department group (departmentPrefix). A department
                   with no rule goes to the site's ungrouped department group.
      roles        each user's job title -> its role group (rolePrefix): one role per person. A title
                   with no rule goes to the site's ungrouped role group. A blank title, or one matching
                   employeeStandardizations.json's ignoreTitles (service accounts ...), is left alone.
                   Roles need employeeStandardizations.json when employeeStandardizations is on in
                   environment.json (the run stops without it); off, the file isn't read. Role groups
                   in unmanagedRoleGroups (the GLBL groups) are never added to or removed from.
    Contacts are grouped too when the site's groupContacts is true.
    The rules are checked before anything else: a missing or misspelled rule list, or a rule without
    its two values, stops the run with every problem listed and nothing changed (it would otherwise
    send everyone to the ungrouped group).
    A user is added to the new group before leaving the old one. The first add or remove that fails
    stops the run, because a failed change to AD needs looking at straight away. A group that doesn't
    exist in AD is a warning, and its people are skipped.
    Every run, including one that stopped, writes a JSON record of its changes under
    Logs\ActiveDirectory\Sync-ADGroups: one item per change, with outcome 'done', or 'failed' for
    the change it stopped on. It is rewritten after every change, so a killed run still leaves one.

.PARAMETER site
    Site code to process (one at a time). Omit to be prompted; required when run unattended.

.PARAMETER scope
    departments, roles or all (the default). A site with no roles and no rolePrefix in
    rbacGroupings.json skips the roles scope under 'all'; one with a rolePrefix but no roles stops.

.EXAMPLE
    .\Sync-ADGroups.ps1 -site HQ

.EXAMPLE
    .\Sync-ADGroups.ps1 -site HQ -scope roles -WhatIf
    Shows every role group change it would make, without making it. The run record is written
    with whatIf true and '(WhatIf)' in its name.

.EXAMPLE
    Get-Content '<record>.json' | ConvertFrom-Json | Select-Object -ExpandProperty items | Format-Table
    Reads a run record's changes back as a table.
#>
[CmdletBinding(SupportsShouldProcess)]
param (
    [ValidateNotNullOrEmpty()]
    [string]$site,

    [ValidateSet('departments', 'roles', 'all')]
    [string]$scope = 'all'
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

#region [FUNCTIONS]

<#
.SYNOPSIS
    Gathers one site's OU and grouping rules; $null if the site isn't defined.
.PARAMETER siteCode
    The site code, such as 'HQ'.
.PARAMETER config
    The loaded environment and rbacGroupings configs, from Get-ToolkitConfig.
.EXAMPLE
    $siteConfig = Get-SiteProfile -siteCode 'HQ' -config $config
#>
function Get-SiteProfile {
    param(
        [Parameter(Mandatory = $true)]
        [string]$siteCode,

        [Parameter(Mandatory = $true)]
        [hashtable]$config
    )

    $envConfig = $config['environment']
    $grpConfig = $config['rbacGroupings']

    if (-not $envConfig.sites.$siteCode) { return $null }

    return @{
        baseOU    = $envConfig.baseOU
        site      = $envConfig.sites.$siteCode
        groupings = $grpConfig.sites.$siteCode
    }
}

#endregion [FUNCTIONS]

#region [MAIN]

# Modules throw; only this block decides what to print and which exit code to return.
$exitCode = 0

# -Verbose on this script doesn't reach module functions, so it's forwarded to Write-ErrorReport.
$verboseRequested = ($VerbosePreference -ne 'SilentlyContinue')

# Set before the try, so the catch and finally can tell how far the run got
$runRecord = $null
$recordPath = $null
$currentAction = $null
$pendingChange = $null
$addedCount = 0
$removedCount = 0
$excludedCount = 0
$setupWarnings = @()

try {
    Show-ScriptBanner -scriptPath $PSCommandPath
    # -WhatIf: every change is checked with ShouldProcess and skipped; the record says what would have happened
    if ($WhatIfPreference) { Write-Console "WhatIf: nothing will be changed. The run record shows what would have happened." -kind warning }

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
    $config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'rbacGroupings' -optional 'employeeStandardizations'

    $siteConfig = Get-SiteProfile -siteCode $selectedSite -config $config
    if (-not $siteConfig) { throw "Site code '$selectedSite' is not defined in environment.json." }
    if (-not $siteConfig.groupings) { throw "rbacGroupings.json has no rules for site '$selectedSite'." }
    $groupings = $siteConfig.groupings

    # Empty entries dropped: @($null).Count is 1, so a site with no 'roles' key would look like it had one rule
    $departmentRules = @($groupings.departments | Where-Object { $_ })
    $roleRules = @($groupings.roles | Where-Object { $_ })

    # A rule list that is missing, misspelled or half-filled would send everyone to the ungrouped group and take
    # them out of their real one, so it stops the run here, before the record or any change
    $ruleProblems = @()
    if ($scope -in @('departments', 'all')) {
        if (-not $departmentRules.Count) { $ruleProblems += "no 'departments' rules (missing or misspelled?)" }
        if (-not $groupings.ungroupedTargetGroup) { $ruleProblems += "no 'ungroupedTargetGroup'" }
        foreach ($rule in $departmentRules) {
            if (-not @($rule.departmentName | Where-Object { $_ }).Count -or -not $rule.targetGroup) { $ruleProblems += "a departments rule needs departmentName and targetGroup: $(ConvertTo-Json -InputObject $rule -Compress)" }
        }
    }
    # A site set up for roles (it has a role prefix) but with no role rules has most likely lost or misspelled them
    if ($scope -eq 'roles' -or ($scope -eq 'all' -and ($roleRules.Count -or $groupings.rolePrefix))) {
        if (-not $roleRules.Count) { $ruleProblems += "no 'roles' rules (missing or misspelled?)" }
        foreach ($rule in $roleRules) {
            if (-not @($rule.title | Where-Object { $_ }).Count -or -not $rule.targetGroup) { $ruleProblems += "a roles rule needs title and targetGroup: $(ConvertTo-Json -InputObject $rule -Compress)" }
        }
    }
    if ($ruleProblems) { throw "rbacGroupings.json needs fixing for site '$selectedSite'; nothing was changed:`n  - $($ruleProblems -join "`n  - ")" }

    # Checked now, not after the changes, which is the wrong moment to find it missing
    $runRecordPath = [string](Get-ToolkitConfig -system 'Global' -configs 'toolkit')['toolkit'].runRecords.'Sync-ADGroups'
    if (-not $runRecordPath) { throw "toolkit.json's runRecords has no path for Sync-ADGroups." }

    # Who is skipped: the search scopes in environment.json that rbacGroupings.json's global.exclude
    # names (contractors are grouped like staff); without it, every scope. ',' keeps an empty list a list.
    # Where: the site's normal search (searchOU)
    $skipScopes = if ($config['rbacGroupings'].global.PSObject.Properties['exclude']) { , @($config['rbacGroupings'].global.exclude) } else { $null }
    $skipRules = Get-ScopeRules -config $config -site $selectedSite -names $skipScopes

    # --- Scopes: what decides each group, and which groups each one manages -----
    # Without a prefix, every group a person belongs to would look like an old group of that scope
    $scopes = @()
    if ($scope -in @('departments', 'all')) {
        $deptGroupPrefix = [string]$groupings.departmentPrefix
        if (-not $deptGroupPrefix) { throw "rbacGroupings.json has no departmentPrefix for site '$selectedSite'." }
        $deptLookup = @{}
        foreach ($rule in $departmentRules) {
            foreach ($name in @($rule.departmentName)) { $deptLookup[[string]$name] = "$deptGroupPrefix$($rule.targetGroup)" }
        }
        $scopes += [PSCustomObject]@{
            name      = 'departments'
            attribute = 'Department'
            prefix    = $deptGroupPrefix
            lookup    = $deptLookup
            ungrouped = "$deptGroupPrefix$($groupings.ungroupedTargetGroup)"
            unmanaged = @()
            leaveBlank = $false
        }
    }
    if ($scope -eq 'roles' -or ($scope -eq 'all' -and $roleRules.Count)) {
        $roleGroupPrefix = [string]$groupings.rolePrefix
        if (-not $roleGroupPrefix -or -not $roleRules.Count -or -not $groupings.ungroupedRoleGroup) {
            throw "rbacGroupings.json needs rolePrefix, ungroupedRoleGroup and roles for site '$selectedSite' to group roles."
        }
        $roleLookup = @{}
        foreach ($rule in $roleRules) {
            foreach ($title in @($rule.title)) { $roleLookup[[string]$title] = "$roleGroupPrefix$($rule.targetGroup)" }
        }

        # A mapped title that isn't a standard title can't match anyone once titles are standardized.
        # Read for roles only, so a departments run needs no standards file. Switched off: no site lists
        # and no ignoreTitles; on with the file missing: stops here, before anything changes
        $standards = Get-Standardizations -config $config
        $siteTitles = if ($standards.sites[$selectedSite]) { $standards.sites[$selectedSite]['title'] } else { $null }
        if ($siteTitles) {
            $notStandard = @($roleLookup.Keys | Where-Object { -not $siteTitles.descriptionFor.ContainsKey($_) } | Sort-Object)
            if ($notStandard) {
                $message = "role rules for titles not in employeeStandardizations.json: $($notStandard -join ', ')"
                Write-Console "Role $message." -kind warning -hold
                $setupWarnings += [PSCustomObject]@{ item = ''; category = 'role'; message = $message }
            }
        }
        $scopes += [PSCustomObject]@{
            name      = 'roles'
            attribute = 'Title'
            prefix    = $roleGroupPrefix
            lookup    = $roleLookup
            ungrouped = "$roleGroupPrefix$($groupings.ungroupedRoleGroup)"
            unmanaged = @(@($groupings.unmanagedRoleGroups) | Where-Object { $_ } | ForEach-Object { "$roleGroupPrefix$_" })
            # Service accounts and the like have no title, or an ignored one: no role, not even ungrouped
            leaveBlank = $true
            ignoreTitles = @($standards.ignoreTitles)
        }
    }

    Initialize-ExternalModules -modules 'ActiveDirectory'

    # One domain controller that answers, used by every AD command in the run
    $domainController = Connect-DomainController -config $config
    Write-Console "Domain controller: $domainController" -kind detail

    $searchBases = @($skipRules.normalSearch)

    Write-Console "Site $selectedSite, $(@($scopes.name) -join ' and '), searching $($searchBases -join '; ')"

    # --- The run record --------------------------------------------------------
    # Written before any change, and stops the run if it can't be: no change to AD without a record
    $recordPath = Expand-PathToken -text $runRecordPath -tokens @{ site = $selectedSite }
    if ($WhatIfPreference) { $recordPath = $recordPath -replace '\.json$', ' (WhatIf).json' }

    $runRecord = New-RunRecord -scriptPath $PSCommandPath -domainController $domainController -sites @($selectedSite) -isWhatIf:$WhatIfPreference -inputs ([PSCustomObject]@{
            site          = $selectedSite
            searchBase    = $searchBases
            scope         = $scope
            exclude       = @($skipRules.names)
            groupContacts = [bool]$groupings.groupContacts
        }) -counts ([PSCustomObject]@{
            users    = 0
            contacts = 0
            excluded = 0
            added    = 0
            removed  = 0
        })
    $runRecord.warnings += $setupWarnings
    Export-JsonRecord -record $runRecord -path $recordPath | Out-Null

    # Rewritten after every change, so a run that is killed (a reboot, the task's time limit) still leaves what it did.
    # Dot-sourced, so it can set the exit code. Never fatal here: AD has already changed
    $saveProgress = {
        $runRecord.counts.excluded = $excludedCount
        $runRecord.counts.added = $addedCount
        $runRecord.counts.removed = $removedCount
        try { Export-JsonRecord -record $runRecord -path $recordPath | Out-Null } catch { $exitCode = 1 }
    }

    # One item per change, the same shape for adds and removes. Reads $user and $scopeRule from the
    # loop. Made before the AD call, so a failed change can be recorded with outcome 'failed'
    $newChange = {
        param($action, $groupName)
        [PSCustomObject]@{
            employee   = [string]$user.DisplayName
            username   = [string]$user.SamAccountName
            department = if ($user.Department) { ([string]$user.Department).Trim() } else { $null }
            title      = if ($user.Title) { ([string]$user.Title).Trim() } else { $null }
            scope      = $scopeRule.name
            action     = $action
            group      = $groupName
            outcome    = $null
        }
    }

    # --- Groups, looked up once ------------------------------------------------
    # Group name -> DN, so each person is a hashtable lookup rather than an AD call
    $groupDNCache = @{}
    $allConfigGroups = @($scopes | ForEach-Object { @($_.lookup.Values) + @($_.ungrouped) } | Where-Object { $_ } | Select-Object -Unique)

    foreach ($group in $allConfigGroups) {
        try {
            $groupDNCache[$group] = (Get-ADGroup -Identity $group -ErrorAction Stop).DistinguishedName
        } catch {
            # A missing group is a warning (its people are skipped); anything else stops the run
            # By type, not by AD's English message
            if ($_.CategoryInfo.Reason -ne 'ADIdentityNotFoundException') { throw }

            $message = "Target group '$group' does not exist in AD."
            Write-Console $message -kind warning -hold
            $runRecord.warnings += [PSCustomObject]@{ item = ''; category = 'group'; message = $message }
        }
    }

    # --- People ----------------------------------------------------------------
    Write-Console 'Updating Groups' -kind section
    # Users, plus contacts when the site groups them (a contact has no username, so only skipped
    # OUs apply to it)
    $users = @($searchBases | ForEach-Object { Get-ADUser -SearchBase $_ -Filter * -Properties Department, Title, MemberOf, DistinguishedName, SamAccountName, DisplayName -ErrorAction Stop | Select-Object -Property * })
    $runRecord.counts.users = $users.Count
    $people = $users
    if ($groupings.groupContacts) {
        $contacts = @($searchBases | ForEach-Object { Get-ADObject -SearchBase $_ -LDAPFilter '(objectClass=contact)' -Properties Department, Title, MemberOf, DisplayName -ErrorAction Stop | Select-Object -Property * })
        $runRecord.counts.contacts = $contacts.Count
        $people = @($users) + @($contacts)
    }

    foreach ($user in $people) {
        $isContact = $user.ObjectClass -eq 'contact'

        # Skipped search scopes: username patterns, then OUs
        if ((-not $isContact -and $skipRules.userRegex -and $user.SamAccountName -match $skipRules.userRegex) -or
            ($skipRules.ouRegex -and $user.DistinguishedName -match $skipRules.ouRegex)) {
            $excludedCount++
            continue
        }

        $personName = if ($isContact) { [string]$user.DisplayName } else { [string]$user.SamAccountName }

        foreach ($scopeRule in $scopes) {
            $value = if ($user.($scopeRule.attribute)) { ([string]$user.($scopeRule.attribute)).Trim() } else { $null }
            if ($scopeRule.leaveBlank -and (-not $value -or @($scopeRule.ignoreTitles | Where-Object { $value -match $_ }).Count)) { continue }

            # No rule: the scope's ungrouped group, so it's easy to see who isn't grouped
            $targetGroup = if ($value -and $scopeRule.lookup.ContainsKey($value)) { $scopeRule.lookup[$value] } else { $scopeRule.ungrouped }
            $targetGroupDN = $groupDNCache[$targetGroup]

            if (-not $targetGroupDN) {
                $message = "skipped: target group '$targetGroup' does not exist in AD"
                Write-Console $personName -verb 'skipped' -reason "group '$targetGroup' does not exist in AD" -kind warning
                $runRecord.warnings += [PSCustomObject]@{ item = $personName; category = 'group'; message = $message }
                continue
            }

            # Add first, so a failed add still leaves the person in their old group
            if (@($user.MemberOf) -notcontains $targetGroupDN) {
                $currentAction = "adding '$personName' to '$targetGroup'"
                $pendingChange = & $newChange 'add' $targetGroup
                if ($PSCmdlet.ShouldProcess($personName, "Add to $targetGroup")) {
                    # By GUID, which a rename or move never changes; the fetched copy is a plain object, which
                    # AD cmdlets don't take. A contact isn't a security principal, so it goes in the
                    # group's member list directly
                    if ($isContact) {
                        Set-ADGroup -Identity $targetGroupDN -Add @{ member = "<GUID=$($user.ObjectGUID)>" } -ErrorAction Stop
                    } else {
                        Add-ADGroupMember -Identity $targetGroupDN -Members $user.ObjectGUID -ErrorAction Stop
                    }
                }

                $pendingChange.outcome = 'done'
                $runRecord.items += $pendingChange
                $pendingChange = $null
                $addedCount++
                . $saveProgress
                Write-Console $user.DisplayName -verb 'added' -reason "-> $targetGroup" -kind success
            }

            # Then leave every other group of this scope, except the unmanaged ones (GLBL). Compared
            # on the full DN, so a group whose name starts with the target's name still counts as different
            $oldGroupDNs = @(@($user.MemberOf) | Where-Object {
                    $groupDN = $_
                    $groupDN -like "CN=$($scopeRule.prefix)*" -and $groupDN -ne $targetGroupDN -and
                    -not @($scopeRule.unmanaged | Where-Object { $groupDN -like "CN=$_,*" }).Count
                })

            foreach ($groupDN in $oldGroupDNs) {
                # The CN up to the first unescaped comma, with AD's escapes removed
                $oldGroup = $groupDN -replace '^CN=((?:\\.|[^,\\])+),.*$', '$1' -replace '\\(.)', '$1'

                $currentAction = "removing '$personName' from '$oldGroup'"
                $pendingChange = & $newChange 'remove' $oldGroup
                if ($PSCmdlet.ShouldProcess($personName, "Remove from $oldGroup")) {
                    if ($isContact) {
                        Set-ADGroup -Identity $groupDN -Remove @{ member = "<GUID=$($user.ObjectGUID)>" } -ErrorAction Stop
                    } else {
                        Remove-ADGroupMember -Identity $groupDN -Members $user.ObjectGUID -Confirm:$false -ErrorAction Stop
                    }
                }

                $pendingChange.outcome = 'done'
                $runRecord.items += $pendingChange
                $pendingChange = $null
                $removedCount++
                . $saveProgress
                Write-Console $user.DisplayName -verb 'removed' -reason "<- $oldGroup" -kind success
            }

            $currentAction = $null
        }
    }

    $runRecord.result = 'success'

    # --- Summary ---------------------------------------------------------------
    Write-Console 'Summary' -kind section
    $summaryCounts = [ordered]@{ 'Users' = $users.Count }
    if ($groupings.groupContacts) { $summaryCounts['Contacts'] = $runRecord.counts.contacts }
    $summaryCounts['Excluded'] = $excludedCount
    $summaryCounts['Added'] = $addedCount
    $summaryCounts['Removed'] = $removedCount
    if ($runRecord.warnings.Count) { $summaryCounts['Warnings'] = $runRecord.warnings.Count }
    Write-Console ('  ' + (@($summaryCounts.GetEnumerator() | ForEach-Object { "$($_.Key) $($_.Value)" }) -join ' | '))
    Write-Console ''
} catch {
    $exitCode = 1

    $failedContext = if ($currentAction) { "Stopped while $currentAction" } elseif ($selectedSite) { "Site $selectedSite" } else { '' }
    Write-ErrorReport -errorRecord $_ -heading 'GROUP SYNC FAILED' -context $failedContext -recordPath $recordPath -Verbose:$verboseRequested

    if ($runRecord) {
        $runRecord.result = 'failed'
        $runRecord.error = Get-ErrorDetail -errorRecord $_

        # The change it stopped on, so the record shows exactly what failed
        if ($pendingChange) {
            $pendingChange.outcome = 'failed'
            $runRecord.items += $pendingChange
        }
    } else {
        Write-Console "No run record was written - the run failed before reaching it.`n" -kind detail
    }
} finally {
    # A run started inside the session (VS Code's Run dot-sources it) leaves no pinned DC behind
    if ($PSDefaultParameterValues) { $PSDefaultParameterValues.Remove('*-AD*:Server') }
    # The last write, whatever happened, so the changes made before a failure are always recorded
    if ($runRecord) {
        $runRecord.counts.excluded = $excludedCount
        $runRecord.counts.added = $addedCount
        $runRecord.counts.removed = $removedCount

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