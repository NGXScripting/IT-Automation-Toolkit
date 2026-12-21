<#PSScriptInfo
.AUTHOR NGX Scripting
.CONTACT https://github.com/NGXScripting
#>

<#
.SYNOPSIS
    Converts an Active Directory user into a contact, or a contact into a user.

.DESCRIPTION
    AD can't change an object's class, so a conversion is a replace, in this order:
        1. read the source and write the conversion record
        2. rename the source to '<name>.OLD', freeing its name
        3. create the replacement in the same OU
        4. move any direct reports to their new manager
        5. delete the parked source, and finish the record; if any direct report couldn't be
           repointed, the parked source is kept (exit 1) and those reports are listed in the record,
           since deleting it would clear their manager
    Renaming first is the safety net: if creation fails, the name is put back and the source is
    untouched. Every prompt comes before the YES confirmation, which also says when a user has mail
    addresses (its mailbox is disconnected with it). The attributes carried over (convert
    blocks) and the stamp come from attributes.json; the record path from toolkit.json's
    runRecords.
    The object is found with one search: an exact username, or a display name or part of one.
    Several matches are listed with type, username, job title, company, manager and OU to pick
    from. The direction follows from the pick: a user becomes a contact, a contact a user.

.PARAMETER convertTo
    'User' or 'Contact': searches only for objects to convert to this type. Optional: without
    it the type of the object picked decides. Does one conversion and exits.

.PARAMETER identity
    A username, or a display name or part of one, searched as at the prompt. Does one
    conversion and exits.

.EXAMPLE
    .\Convert-ADAccount.ps1
    Prompts for a username or display name, and returns after each conversion. CA exits.

.EXAMPLE
    .\Convert-ADAccount.ps1 -identity jdoe1
    Converts the user jdoe1 to a contact.

.EXAMPLE
    .\Convert-ADAccount.ps1 -convertTo User -identity 'Doe, John'
    Searches contacts only; one exact display name is taken without a list.

.EXAMPLE
    .\Convert-ADAccount.ps1 -convertTo Contact -identity jdoe1

.EXAMPLE
    .\Convert-ADAccount.ps1 -convertTo Contact -identity jdoe1 -WhatIf
    Reads the source and shows the plan, with no YES prompt, then stops before the first change.
    The record is written with whatIf true and '(WhatIf)' in its name.
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [ValidateSet('User', 'Contact')]
    [string]$convertTo,

    [string]$identity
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
# -Force reloads them on every run, so an edited module is never served stale from the session.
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
    Finds the object to convert from one search: an exact username, or a display name.
.DESCRIPTION
    Tried in this order, so a known name never costs a prompt:
        1. an exact username (users only), found domain-wide and refused outside the managed branch
        2. one display name equal to the search
        3. display names containing the search: one match is taken, several are listed to pick from
    The list shows each object's type, display name, username, job title, company, manager and OU.
    Users and contacts are searched together unless -sourceType narrows it. The search is
    LDAP-escaped and filtered on class (an unfiltered search once offered a live user for deletion).
    Objects parked by an unfinished conversion ('<name>.OLD') are never offered.
    Returns $null if nothing is picked.
.PARAMETER search
    What the operator typed: a username, a full display name or part of one.
.PARAMETER sourceType
    'User' or 'Contact' searches only that type (from -convertTo); empty searches both.
.PARAMETER baseOU
    The managed branch; anything outside it is refused.
.PARAMETER properties
    AD properties to load on the source.
.PARAMETER renameSuffix
    The parking suffix ('.OLD'), used to spot a conversion that stopped halfway.
.PARAMETER maximumListed
    The longest list shown; more matches than this ask for a longer search. Default 30.
.EXAMPLE
    $sourceObject = Get-ConversionSource -search 'Doe' -baseOU $baseOU -properties $readProperties
#>
function Get-ConversionSource {
    param(
        [Parameter(Mandatory)][string]$search,
        [ValidateSet('', 'User', 'Contact')][string]$sourceType = '',
        [Parameter(Mandatory)][string]$baseOU,
        [Parameter(Mandatory)][string[]]$properties,
        [string]$renameSuffix = '.OLD',
        [int]$maximumListed = 30
    )

    # --- 1. Exact username -----------------------------------------------------
    # Only text that could be a logon name is tried, so a display name never reaches -Identity
    if ($sourceType -ne 'Contact' -and $search -match '^[^\s,"/\\\[\]:;|=+*?<>]{1,20}$') {
        $user = $null
        try {
            $user = Get-ADUser -Identity $search -Properties $properties -ErrorAction Stop | Select-Object -Property *
        } catch {
            # Not found means 'try display names'; anything else (a dead DC, no rights) is a real error
            if ($_.CategoryInfo.Reason -ne 'ADIdentityNotFoundException') { throw }
        }

        if ($user) {
            # Only accounts inside the managed branch: anything else is more likely a typo than intent
            if ($user.DistinguishedName -notlike "*,$baseOU") {
                throw "'$search' lives at $($user.DistinguishedName), outside the managed branch ($baseOU). This script only converts accounts inside it."
            }
            return $user
        }
    }

    # --- 2 and 3. Display names ------------------------------------------------
    # The backslash rule runs first, or it would re-escape the backslashes added by the others
    $escaped = $search
    foreach ($rule in @(
            @{ character = '\'; code = '\5c' }
            @{ character = '('; code = '\28' }
            @{ character = ')'; code = '\29' }
            @{ character = '*'; code = '\2a' }
        )) {
        $escaped = $escaped.Replace($rule.character, $rule.code)
    }

    # objectCategory=person keeps computers out: they are objectClass=user too
    $classFilter = switch ($sourceType) {
        'User' { '(&(objectCategory=person)(objectClass=user))' }
        'Contact' { '(objectClass=contact)' }
        default { '(|(&(objectCategory=person)(objectClass=user))(objectClass=contact))' }
    }
    $searchProperties = @($properties + @('sAMAccountName') | Select-Object -Unique)

    # @(): a single result would otherwise unroll to a bare object
    $found = @(Get-ADObject -SearchBase $baseOU -LDAPFilter "(&$classFilter(displayName=*$escaped*))" `
            -Properties $searchProperties -ErrorAction Stop | Select-Object -Property *)

    # A parked source belongs to a conversion that stopped halfway; converting it would make things worse
    $isParked = { ([string]$args[0].DisplayName).EndsWith($renameSuffix, [StringComparison]::OrdinalIgnoreCase) }
    $parked = @($found | Where-Object { & $isParked $_ })
    $found = @($found | Where-Object { -not (& $isParked $_) } | Sort-Object DisplayName)

    $typeWord = if ($sourceType) { $sourceType.ToLower() } else { 'user or contact' }
    if ($found.Count -eq 0) {
        if ($parked.Count -gt 0) {
            throw "No $typeWord matches '$search', but '$($parked[0].DisplayName)' exists at $($parked[0].DistinguishedName). That is a source object left parked by a conversion that did not finish - check the record in the Account Conversions folder, then either rename it back or delete it."
        }
        throw "No $typeWord matches '$search' as a username or display name under $baseOU."
    }

    # -eq ignores case, so 'doe, john' is still an exact match
    $exact = @($found | Where-Object { [string]$_.DisplayName -eq $search })
    if ($exact.Count -eq 1) { return $exact[0] }
    if ($found.Count -eq 1) { return $found[0] }

    if ($found.Count -gt $maximumListed) {
        Write-Console "`n$($found.Count) objects match '$search'. Type more of the name, or the username." -kind warning
        return $null
    }

    # Two lines each, so nothing is cut off: who it is, then what tells same-named people apart
    Write-Console "`n$($found.Count) objects match '$search':`n"
    for ($i = 0; $i -lt $found.Count; $i++) {
        $item = $found[$i]
        $itemType = if ([string]$item.ObjectClass -eq 'contact') { 'Contact' } else { 'User' }
        $username = if ($item.sAMAccountName) { [string]$item.sAMAccountName } else { '-' }
        $details = @(
            $(if ($item.title) { [string]$item.title } else { '(no title)' })
            $(if ($item.company) { [string]$item.company } else { '(no company)' })
            "Manager: $(if ($item.manager) { Get-NameFromDN $item.manager } else { '(none)' })"
            (Get-OUPath $item.DistinguishedName)
        ) -join ' | '

        Write-Console ("  {0,3}  {1,-8} {2,-34} {3}" -f ($i + 1), $itemType, $item.DisplayName, $username)
        Write-Console ("                 {0}" -f $details) -kind detail
    }

    for ($attempt = 1; $attempt -le 3; $attempt++) {

        Write-Console "`nSelect the number of the object to convert, or CA to cancel:" -kind prompt
        $typed = (Read-Host).Trim()

        if ($typed.ToUpper() -eq 'CA') { return $null }

        $picked = $typed -as [int]
        if ($null -ne $picked -and $picked -ge 1 -and $picked -le $found.Count) { return $found[$picked - 1] }

        Write-Console "Enter a number between 1 and $($found.Count), or CA." -kind warning
    }

    throw "Nothing selected after 3 attempts."
}

#endregion [FUNCTIONS]

#region [MAIN]

# Modules throw; only this block decides what to print and which exit code to return.
$exitCode = 0

# -Verbose on this script doesn't reach module functions, so it's forwarded to Write-ErrorReport.
$verboseRequested = ($VerbosePreference -ne 'SilentlyContinue')

try {
    Show-ScriptBanner -scriptPath $PSCommandPath
    # -WhatIf: every change is checked with ShouldProcess and skipped; the record says what would have happened
    if ($WhatIfPreference) { Write-Console "WhatIf: nothing will be changed. The run record shows what would have happened." -kind warning }

    # --- Configuration ---------------------------------------------------------
    $config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'accounts', 'attributes'
    $accountsConfig = $config['accounts']
    $conversionConfig = $accountsConfig.conversion

    if (-not $conversionConfig) {
        throw "accounts.json has no 'conversion' block. This script cannot run without it."
    }
    # Checked now, not at the first conversion
    $runRecordPath = [string](Get-ToolkitConfig -system 'Global' -configs 'toolkit')['toolkit'].runRecords.'Convert-ADAccount'
    if (-not $runRecordPath) { throw "toolkit.json's runRecords has no path for Convert-ADAccount." }

    $baseOU = [string]$config['environment'].baseOU

    # What a conversion keeps comes from attributes.json's convert blocks. afterCreate ones (the photo) are
    # set once the new object exists. A stamped attribute is always written, so it's carried too
    $attributeMap = Get-AttributeMap -config $config
    $carryEntries = @($attributeMap.entries.Values | Where-Object { $_.carry })
    $stampedAttributes = @(@($attributeMap.stamps['toUser'], $attributeMap.stamps['toContact']) | Where-Object { $_ } | ForEach-Object { $_.Keys })
    $carryAttributes = @(@($carryEntries | Where-Object { -not $_.afterCreate } | ForEach-Object { $_.attribute }) + $stampedAttributes | Select-Object -Unique)
    $postCreateAttributes = @($carryEntries | Where-Object { $_.afterCreate } | ForEach-Object { $_.attribute } | Select-Object -Unique)
    $renameSuffix = [string]$conversionConfig.renameSuffix
    if (-not $renameSuffix) {
        # Without a suffix the parked object keeps the name the replacement needs
        $renameSuffix = '.OLD'
        Write-Console "accounts.json's conversion.renameSuffix is empty. Using '$renameSuffix'." -kind warning
    }

    # A new user's password: generated from a toolkit.json profile and printed, or asked (perUser and batch
    # both ask here, since a conversion makes one account)
    $passwordMode = if ($accountsConfig.newAccount.passwordPrompt) { [string]$accountsConfig.newAccount.passwordPrompt } else { 'perUser' }
    if ($passwordMode -notin @('generate', 'perUser', 'batch')) {
        throw "accounts.json newAccount.passwordPrompt is '$passwordMode'; use generate, perUser or batch."
    }
    $passwordProfileName = if ($accountsConfig.newAccount.passwordProfile) { [string]$accountsConfig.newAccount.passwordProfile } else { 'activeDirectory' }
    # An account type may set its own mode (LTO: batch, one typed password for every LTO this run)
    foreach ($typeRule in @($accountsConfig.accountTypes)) {
        if ($typeRule.passwordPrompt -and [string]$typeRule.passwordPrompt -notin @('generate', 'perUser', 'batch')) { throw "accounts.json accountTypes '$($typeRule.name)' passwordPrompt is '$($typeRule.passwordPrompt)'; use generate, perUser or batch." }
    }

    if ($carryAttributes.Count -eq 0) {
        throw "No entry in attributes.json has convert.carry, so a conversion would preserve nothing."
    }

    # One property list for both Get-ADUser and Get-ADObject: carryAttributes are all real LDAP attributes.
    # proxyAddresses is only read, for the mailbox line at the gate
    $readProperties = @($carryAttributes + $postCreateAttributes + @('memberOf', 'proxyAddresses') | Select-Object -Unique)

    # The OU branches the report reads, for the 'outside the report' note. A List, not += (see traps)
    $reportSearchBases = New-Object System.Collections.Generic.List[string]

    foreach ($siteProperty in $config['environment'].sites.PSObject.Properties) {
        if ($siteProperty.Name -like '_*') { continue }
        foreach ($branch in @($siteProperty.Value.searchOU | Where-Object { $_ })) {
            $reportSearchBases.Add("$branch,$baseOU")
        }
    }

    Initialize-ExternalModules -modules 'ActiveDirectory'

    # One domain controller that answers, used by every AD command in the run
    $domainController = Connect-DomainController -config $config
    Write-Console "Domain controller: $domainController" -kind detail

    # One policy read; passwords are checked before anything is written, so a new user is one call
    $passwordPolicy = $null
    try {
        $passwordPolicy = Get-ADDefaultDomainPasswordPolicy -ErrorAction Stop
    } catch {
        Write-Console "Could not read the domain password policy, so passwords cannot be pre-validated: $($_.Exception.Message)" -kind warning
    }

    # -convertTo or -identity on the command line means one conversion and out; otherwise the prompt is the loop
    $isSingleRun = [bool]($convertTo -or $identity)
    # -convertTo narrows the search to the type being converted from
    $searchType = if ($convertTo -eq 'User') { 'Contact' } elseif ($convertTo -eq 'Contact') { 'User' } else { '' }
    $conversionCount = 0
    $failureCount = 0

    while ($true) {

        # Each conversion is contained: a failure is reported and the prompt comes back. These are reset
        # each time so the catch never reports the previous conversion; $logRecord stays $null until the
        # confirmation, which tells the catch whether a record exists to update.
        $sourceIdentity = $null
        $friendlyName = $null
        $logRecord = $null
        $conversionItem = $null
        $logPath = $null
        $completedSteps = @()

        # --- Search ------------------------------------------------------------
        # Outside the conversion's try: a prompt that can't be answered (a non-interactive window) ends
        # the run instead of failing one conversion after another
        $sourceIdentity = if ($identity) {
            $identity.Trim()
        } else {
            $label = switch ($searchType) {
                'User' { 'the USER to convert to a contact' }
                'Contact' { 'the CONTACT to convert to a user' }
                default { 'the user or contact to convert' }
            }

            Write-Console "`nEnter the USERNAME or DISPLAY NAME (or part of one) of $label, or CA to exit:" -kind prompt
            (Read-Host).Trim()
        }

        if (-not $identity -and $sourceIdentity -in @('CA', 'CANCEL')) {
            Write-Console "`nNothing further to convert.`n"
            break
        }
        if (-not $sourceIdentity) {
            if ($isSingleRun) { throw "An identity is required." }
            Write-Console "Enter a username, a display name, or CA to exit." -kind warning
            continue
        }

        try {
            # --- Find the source -----------------------------------------------
            Write-Console "`nSearching for '$sourceIdentity'..."

            $sourceObject = Get-ConversionSource -search $sourceIdentity -sourceType $searchType `
                -baseOU $baseOU -properties $readProperties -renameSuffix $renameSuffix

            if (-not $sourceObject) {
                Write-Console "Nothing selected - nothing was changed."
                if ($isSingleRun) { break }
                continue
            }

            # The direction follows from what was picked: a user becomes a contact, a contact a user
            $sourceType = if ([string]$sourceObject.ObjectClass -eq 'contact') { 'Contact' } else { 'User' }
            $targetType = if ($sourceType -eq 'Contact') { 'User' } else { 'Contact' }

            # From here on the object is identified by objectGUID: its DN changes at the rename
            $sourceGuid = $sourceObject.ObjectGUID
            $sourceCN = [string]$sourceObject.Name
            $sourceDN = [string]$sourceObject.DistinguishedName
            $displayName = [string]$sourceObject.DisplayName

            # Its parent OU, by trimming the first RDN: escaped characters ('Doe\, John', a name ending in a backslash)
            # are stepped over, the same pattern the rest of the toolkit uses
            $targetOU = $sourceDN -replace '^(?:[^,\\]|\\.)+,', ''

            $friendlyName = if ($displayName) { $displayName } else { $sourceCN }

            # A user with mail addresses has (or had) a mailbox, which belongs to the user object: deleting it
            # disconnects the mailbox. proxyAddresses is base AD, so this works where Exchange isn't installed
            $hasMailbox = $sourceType -eq 'User' -and [bool]@($sourceObject.proxyAddresses | Where-Object { $_ }).Count

            # --- Read the carried attributes -----------------------------------
            # Values kept as they are, never cast to text: thumbnailPhoto is binary
            $carried = @{}
            foreach ($attribute in @($carryAttributes + $postCreateAttributes)) {

                $value = $sourceObject.$attribute

                if ($null -eq $value) { continue }
                if ($value -is [string] -and [string]::IsNullOrWhiteSpace($value)) { continue }

                $carried[$attribute] = $value
            }

            # --- Group memberships ---------------------------------------------
            # Recorded, not re-applied: a contact can't be in a security group at all
            # A plain array, not List[object] (see traps)
            $groupRecord = @()

            # An object in no groups reads $null on the plain copy, and @($null) is one item
            foreach ($groupDN in @($sourceObject.memberOf | Where-Object { $_ })) {

                # -Identity throws for one that's gone, whatever -ErrorAction says: recorded by its DN
                $group = $null
                try {
                    $group = Get-ADGroup -Identity $groupDN -ErrorAction Stop
                } catch {
                    if ($_.CategoryInfo.Reason -ne 'ADIdentityNotFoundException') { throw }
                }

                $groupName = if ($group) { [string]$group.Name } else { [string]$groupDN }
                $groupCategory = if ($group) { [string]$group.GroupCategory } else { 'unknown' }
                $groupScope = if ($group) { [string]$group.GroupScope } else { 'unknown' }

                $groupRecord += [PSCustomObject]@{
                    name              = $groupName
                    category          = $groupCategory
                    scope             = $groupScope
                    distinguishedName = [string]$groupDN
                }
            }

            # --- Direct reports ------------------------------------------------
            # Read in its own call: deleting this object clears 'manager' on everyone reporting to it,
            # so they have to be moved first. A read failure costs only a warning.
            $directReports = @()
            try {
                $reportHolder = Get-ADObject -Identity $sourceGuid -Properties directReports -ErrorAction Stop | Select-Object -Property *
                $directReports = @($reportHolder.directReports | Where-Object { $_ })
            } catch {
                Write-Console "Could not read directReports for '$friendlyName' ($($_.Exception.Message)). Anyone reporting to this object will lose their manager when it is deleted." -kind warning
            }

            # --- Provenance stamp ----------------------------------------------
            # Overwrites the source's stamp: only the latest event is kept
            # attributes.json's stamp names the direction: toUser or toContact. No action there, no stamp
            $stampSet = $attributeMap.stamps["to$targetType"]

            if ($stampSet) {
                foreach ($stamp in $stampSet.GetEnumerator()) { $carried[$stamp.Key] = $stamp.Value }
            }

            # --- Username and password, for a new USER --------------------------
            # Asked now, before the confirmation, so nothing interrupts the destructive part
            $plan = $null
            $username = $null
            $password = $null
            $accountFlags = $null

            if ($targetType -eq 'User') {

                # Shared with Update-ADEmployee: one job-title match drives username, password and flags
                $plan = Resolve-NewUserPlan `
                    -accountsConfig $accountsConfig `
                    -displayName $friendlyName `
                    -jobTitle ([string]$carried['title']) `
                    -surname ([string]$carried['sn']) `
                    -givenName ([string]$carried['givenName']) `
                    -passwordMode $passwordMode `
                    -passwordProfileName $passwordProfileName `
                    -passwordPolicy $passwordPolicy `
                    -skipPassword:$WhatIfPreference

                if (-not $plan.username) { throw "No username was agreed for '$friendlyName', so nothing was changed." }

                $username = $plan.username
                $password = $plan.password
                $accountFlags = $plan.flags
            }


            # --- Replacement manager for any direct reports ---------------------
            # Asked by username, which is unique, so a team can't be pointed at the wrong same-named person
            $newManagerDN = $null
            # Direct reports Step 4 couldn't repoint; any at all keeps the parked source
            $unmovedReports = @()

            if ($directReports.Count -gt 0) {

                Write-Console "`n'$friendlyName' is the manager of $($directReports.Count) object(s):`n" -kind warning

                foreach ($reportDN in $directReports) {
                    $report = $null
                    try {
                        $report = Get-ADObject -Identity $reportDN -Properties displayName -ErrorAction Stop | Select-Object -Property *
                    } catch {
                        if ($_.CategoryInfo.Reason -ne 'ADIdentityNotFoundException') { throw }
                    }
                    Write-Console "    $(if ($report.displayName) { $report.displayName } else { $reportDN })" -kind detail
                }

                Write-Console "`nDeleting this object clears the manager on every one of them, which drops"
                Write-Console "them out of the chain of command. They can be pointed at someone else now."

                for ($attempt = 1; $attempt -le 3 -and -not $newManagerDN; $attempt++) {

                    Write-Console "`nUSERNAME of their new manager, or press Enter to leave them without one:" -kind prompt
                    $typedManager = (Read-Host).Trim()

                    if (-not $typedManager) {
                        Write-Console "No replacement manager. All $($directReports.Count) will be left with an empty manager attribute." -kind warning
                        break
                    }

                    # A typo is asked again, not the end of the conversion: -Identity throws for it
                    $newManager = $null
                    try {
                        $newManager = Get-ADUser -Identity $typedManager -ErrorAction Stop | Select-Object -Property *
                    } catch {
                        if ($_.CategoryInfo.Reason -ne 'ADIdentityNotFoundException') { throw }
                    }
                    # The account being converted is about to be deleted, so it can't take its own reports
                    if ($newManager -and "$($newManager.ObjectGUID)" -eq "$sourceGuid") {
                        Write-Console "'$typedManager' is the account being converted. Name someone else." -kind warning
                        continue
                    }
                    if ($newManager) {
                        $newManagerDN = $newManager.DistinguishedName
                        Write-Console "  Reports will be moved to $($newManager.DisplayName) ($typedManager)." -kind detail
                    } else {
                        Write-Console "No user with the username '$typedManager'." -kind warning
                    }
                }
            }

            # --- Confirmation gate ----------------------------------------------
            $securityGroupCount = @($groupRecord | Where-Object { $_.category -eq 'Security' }).Count
            $distributionGroupCount = @($groupRecord | Where-Object { $_.category -eq 'Distribution' }).Count

            Write-Console 'About To Convert' -kind section
            Write-Console ("  {0,-22} {1}" -f 'Direction', "$sourceType  ->  $targetType")
            Write-Console ("  {0,-22} {1}" -f 'Object', $friendlyName)
            Write-Console ("  {0,-22} {1}" -f 'Attributes carried', $carried.Count)
            $groupSummary = if ($groupRecord.Count -eq 0) {
                'none'
            } else {
                "$($groupRecord.Count) ($distributionGroupCount distribution, $securityGroupCount security) - recorded, not re-applied"
            }
            Write-Console ("  {0,-22} {1}" -f 'Group memberships', $groupSummary)
            Write-Console ("  {0,-22} {1}" -f 'Direct reports', $(if ($directReports.Count -eq 0) {
                        'none'
                    } elseif ($newManagerDN) {
                        "$($directReports.Count) - moving to their new manager"
                    } else {
                        "$($directReports.Count) - WILL BE LEFT WITHOUT A MANAGER"
                    }))
            if ($hasMailbox) { Write-Console ("  {0,-22} {1}" -f 'Mailbox', 'YES - deleting this user disconnects its mailbox') -kind warning }

            if ($username) { Write-Console ("  {0,-22} {1}" -f 'New username', $username) }

            # Outside the report's branches (e.g. a site's OU=contacts) the result won't show in reports run on the site's searchOU
            $inReportScope = $false
            foreach ($searchBase in $reportSearchBases) {
                if ($sourceDN -like "*,$searchBase") {
                    $inReportScope = $true
                    break
                }
            }
            if (-not $inReportScope) {
                Write-Console "`n  NOTE: this OU is outside every site's searchOU, so be aware of configured search scopes on reports." -kind warning
            }

            Write-Console "`nThis DELETES the $($sourceType.ToLower()) and replaces it with a $($targetType.ToLower())." -kind warning
            Write-Console "The source is renamed aside first, so a failed creation is undone automatically." -kind detail
            # -WhatIf asks nothing: it stops before the first change anyway
            if (-not $WhatIfPreference) {
                Write-Console "`nType 'YES' to proceed:" -kind prompt

                if ((Read-Host).Trim() -ne 'YES') {
                    Write-Console "`nCancelled - nothing was changed.`n" -kind warning
                    if ($isSingleRun) { break }
                    continue
                }
            }

            # --- Build the conversion record ------------------------------------

            # Binary attributes are recorded as present or absent, not dumped
            $binaryRecord = [ordered]@{}
            foreach ($attribute in $postCreateAttributes) {
                $binaryRecord[$attribute] = $carried.ContainsKey($attribute)
            }

            $attributeRecord = [ordered]@{}
            foreach ($attribute in @($carried.Keys | Sort-Object)) {
                if ($postCreateAttributes -contains $attribute) { continue }
                $attributeRecord[$attribute] = [string]$carried[$attribute]
            }

            # One file per conversion, in the layout every script's record shares; the conversion itself
            # is the one item. A [PSCustomObject], not an [ordered] dictionary (see traps)
            $conversionItem = [PSCustomObject]@{
                outcome            = 'incomplete'
                direction          = "$sourceType to $targetType"
                displayName        = $friendlyName
                sourceDN           = $sourceDN
                sourceGuid         = [string]$sourceGuid
                targetOU           = $targetOU
                newUsername        = $username
                replacementManager = $newManagerDN
                attributes         = $attributeRecord
                binaryAttributes   = $binaryRecord
                groupMemberships   = $groupRecord
                directReports      = $directReports
                unmovedReports     = @()
                hadMailbox         = $hasMailbox
                completedSteps     = @()
            }

            # The site whose branch the source lives in
            $conversionSites = @($config['environment'].sites.PSObject.Properties |
                Where-Object { $_.Name -notlike '_*' -and $sourceDN -like "*,$($_.Value.ou),$baseOU" } |
                ForEach-Object { $_.Name })

            $logRecord = New-RunRecord -scriptPath $PSCommandPath -domainController $domainController -sites $conversionSites -isWhatIf:$WhatIfPreference -inputs ([PSCustomObject]@{
                    convertTo = $targetType
                    identity  = $sourceIdentity
                }) -counts ([PSCustomObject]@{
                    attributes    = $attributeRecord.Count
                    groupsDropped = @($groupRecord).Count
                    directReports = @($directReports).Count
                })
            $logRecord.items = @($conversionItem)

            $logPath = Expand-PathToken -text $runRecordPath -tokens @{
                name = ($friendlyName -replace '[\\/:*?"<>|]', '')
            }
            if ($WhatIfPreference) { $logPath = $logPath -replace '\.json$', ' (WhatIf).json' }

            # Written before the first change and fatal if it fails: never convert without a record
            Export-JsonRecord -record $logRecord -path $logPath | Out-Null
            # Rewrites the record with the steps so far, after each change that can't be taken back, so a window
            # closed mid-conversion still says how far it got. Never fatal: AD has already changed
            $saveSteps = {
                $conversionItem.completedSteps = $completedSteps
                try {
                    Export-JsonRecord -record $logRecord -path $logPath | Out-Null
                } catch {
                    Write-Console "The record at '$logPath' could not be updated: $($_.Exception.Message)" -kind warning
                }
            }
            # Shown once the conversion is done (or here for -WhatIf); a failure names the record itself
            $shownRecordPath = ConvertTo-DisplayPath -path $logPath

            # One check for the whole conversion: every step after this depends on the one before.
            # -WhatIf stops here, with the plan above and a record of it
            $directReportNote = if ($directReports.Count) { ", move $($directReports.Count) direct report(s)" } else { '' }
            if (-not $PSCmdlet.ShouldProcess($friendlyName, "Convert $($sourceType.ToLower()) to $($targetType.ToLower()) in $targetOU (rename aside, create, carry $($carried.Count) attribute(s)$directReportNote, delete the source)")) {
                $logRecord.result = 'success'
                $conversionItem.outcome = 'success'
                Export-JsonRecord -record $logRecord -path $logPath | Out-Null
                $conversionCount++
                if ($shownRecordPath) { Write-Console "`nRecord written: $shownRecordPath" -kind detail }
                Write-Console ""
                if ($isSingleRun) { break }
                continue
            }

            # --- Step 1: park the source ----------------------------------------
            # The replacement needs the source's CN, and the display name gets the suffix too so the two
            # never look like duplicate people. cn is limited to 64 characters, so long names are trimmed.
            $maximumCN = 64 - $renameSuffix.Length
            $trimmedCN = if ($sourceCN.Length -gt $maximumCN) {
                $sourceCN.Substring(0, $maximumCN)
            } else {
                $sourceCN
            }
            $parkedCN = "$trimmedCN$renameSuffix"

            $sourceRenamed = $false
            $displayNameParked = $false
            $newObject = $null

            # Post-create attributes are set one by one afterwards: one refused value fails the whole create
            $createAttributes = @{}
            foreach ($attribute in $carryAttributes) {
                if ($carried.ContainsKey($attribute)) { $createAttributes[$attribute] = $carried[$attribute] }
            }

            # One try for parking and creating: whichever step fails, only what was done is put back
            try {
                Rename-ADObject -Identity $sourceGuid -NewName $parkedCN -ErrorAction Stop
                $sourceRenamed = $true
                $completedSteps += "renamed source CN to '$parkedCN'"

                if ($displayName) {
                    Set-ADObject -Identity $sourceGuid -Replace @{ displayName = "$displayName$renameSuffix" } -ErrorAction Stop
                    $displayNameParked = $true
                    $completedSteps += "renamed source displayName to '$displayName$renameSuffix'"
                }
                . $saveSteps

                # --- Step 2: create the replacement ---------------------------------
                if ($targetType -eq 'Contact') {
                    $newObject = New-ADObject -Type Contact -Name $sourceCN -Path $targetOU `
                        -OtherAttributes $createAttributes -PassThru -ErrorAction Stop
                } else {
                    $newUserParams = @{
                        Name                  = $sourceCN
                        Path                  = $targetOU
                        OtherAttributes       = $createAttributes
                        SamAccountName        = $username
                        UserPrincipalName     = "$username@$([string]$accountsConfig.newAccount.upnSuffix)"
                        AccountPassword       = $password
                        Enabled               = $accountFlags.enabled
                        ChangePasswordAtLogon = $accountFlags.changePasswordAtLogon
                        PasswordNeverExpires  = $accountFlags.passwordNeverExpires
                        CannotChangePassword  = $accountFlags.cannotChangePassword
                        PassThru              = $true
                    }

                    $newObject = New-ADUser @newUserParams -ErrorAction Stop
                }
            } catch {
                # Kept: the undo's own catches replace $_
                $conversionError = $_
                Write-Console "`nThe conversion failed before the replacement existed - putting the source back." -kind error

                # Each undo is checked, so the record says what AD holds, not what was hoped for
                $undoProblems = @()
                if ($displayNameParked) {
                    try {
                        Set-ADObject -Identity $sourceGuid -Replace @{ displayName = $displayName } -ErrorAction Stop
                    } catch {
                        $undoProblems += "displayName still '$displayName$renameSuffix': $($_.Exception.Message)"
                    }
                }
                if ($sourceRenamed) {
                    try {
                        Rename-ADObject -Identity $sourceGuid -NewName $sourceCN -ErrorAction Stop
                    } catch {
                        $undoProblems += "CN still '$parkedCN': $($_.Exception.Message)"
                    }
                }

                if ($undoProblems) {
                    $completedSteps += "FAILED to put the source back: $($undoProblems -join '; ')"
                    $logRecord.result = 'failed - source left parked'
                    foreach ($problem in $undoProblems) { Write-Console "The source could not be put back - fix it by hand. $problem" -kind warning }
                } else {
                    $completedSteps += 'failed before the replacement existed - source restored'
                    $logRecord.result = 'rolled back'
                }

                $logRecord.error = Get-ErrorDetail -errorRecord $conversionError
                $conversionItem.outcome = $logRecord.result

                # Not fatal, so the first error is the one reported; the bare throw below must stay last
                . $saveSteps

                # Bare: rethrows the first error (with its line) even after the undo's own catches
                throw
            }

            $completedSteps += "created $($targetType.ToLower()) '$sourceCN' with $($createAttributes.Count) attributes"
            . $saveSteps

            # --- Step 3: post-create attributes ---------------------------------
            foreach ($attribute in $postCreateAttributes) {

                if (-not $carried.ContainsKey($attribute)) { continue }

                try {
                    Set-ADObject -Identity $newObject.ObjectGUID -Replace @{ $attribute = $carried[$attribute] } -ErrorAction Stop
                    $completedSteps += "set $attribute"
                } catch {
                    Write-Console "Could not set '$attribute' on the new object: $($_.Exception.Message). Everything else is in place." -kind warning
                    $completedSteps += "FAILED to set ${attribute}: $($_.Exception.Message)"
                }
            }

            # --- Step 4: move the direct reports --------------------------------
            # Before the delete: AD clears 'manager' on every direct report when the object goes
            if ($directReports.Count -gt 0 -and $newManagerDN) {

                $movedCount = 0

                foreach ($reportDN in $directReports) {
                    try {
                        Set-ADObject -Identity $reportDN -Replace @{ manager = $newManagerDN } -ErrorAction Stop
                        $movedCount++
                    } catch {
                        $unmovedReports += [string]$reportDN
                        Write-Console "Could not repoint '$reportDN': $($_.Exception.Message)" -kind warning
                    }
                }

                $completedSteps += "moved $movedCount of $($directReports.Count) direct reports to the replacement manager"
                Write-Console "Moved $movedCount of $($directReports.Count) direct reports." -kind success
                . $saveSteps
            }

            # --- Step 5: delete the parked source -------------------------------
            # No -Recursive: if there are ever child objects, being told is the right outcome
            # Not fatal: the replacement is live, so a refusal leaves only the parked source (warning, exit 1)
            $parkedSourceRemains = $false

            if ($unmovedReports.Count -gt 0) {
                # Deleting now would clear the manager on everyone who couldn't be repointed
                $exitCode = 1
                $parkedSourceRemains = $true
                $conversionItem.unmovedReports = $unmovedReports
                $completedSteps += "kept the parked source: $($unmovedReports.Count) direct report(s) could not be repointed"
                Write-Console "The $($targetType.ToLower()) was created, but $($unmovedReports.Count) direct report(s) still point at the parked $($sourceType.ToLower()) '$parkedCN', so it was not deleted. Repoint them (listed in the record), then delete '$parkedCN' by hand." -kind warning
            } else {
                try {
                    Remove-ADObject -Identity $sourceGuid -Confirm:$false -ErrorAction Stop
                    $completedSteps += "deleted the parked $($sourceType.ToLower())"
                } catch {
                    $exitCode = 1
                    $parkedSourceRemains = $true
                    $completedSteps += "FAILED to delete the parked source: $($_.Exception.Message)"

                    Write-Console "The $($targetType.ToLower()) was created and is live, but the parked $($sourceType.ToLower()) '$parkedCN' could not be deleted: $($_.Exception.Message)" -kind warning
                    Write-Console "Delete '$parkedCN' by hand. Check 'Protect object from accidental deletion' on it first, and whether it has any child objects." -kind warning
                }
            }

            # --- Finish the record ----------------------------------------------
            $logRecord.result = if ($parkedSourceRemains) {
                'completed - parked source not deleted'
            } else {
                'success'
            }
            $conversionItem.outcome = $logRecord.result
            $conversionItem.completedSteps = $completedSteps

            # Not fatal: AD is already in its final state, so a failed write must not report the conversion as failed
            try {
                Export-JsonRecord -record $logRecord -path $logPath | Out-Null
            } catch {
                $exitCode = 1
                Write-Console "'$friendlyName' was converted successfully, but the final record could not be written to '$logPath': $($_.Exception.Message)" -kind warning
                Write-Console "The pre-flight record from before the conversion is still there, so it will read as 'incomplete' even though the conversion finished." -kind warning
            }

            $conversionCount++

            # The OU as a path from the site down (parentOU/users/hq01), the way ADUC shows it
            $shownOU = @(($targetOU -replace ",$([regex]::Escape($baseOU))$", '') -split ',' | ForEach-Object { $_ -replace '^OU=' })
            [array]::Reverse($shownOU)
            Write-Console "`n'$friendlyName' is now a $($targetType.ToLower()) in $($shownOU -join '/')" -kind success
            # A generated password is shown only now the user exists, for the operator to copy
            if ($password -and $plan.sharedPassword) {
                Write-Console "Password: $($plan.typeName) (as typed)" -kind detail
            } elseif ($password -and $plan.typeMode -eq 'generate') {
                # Only the label goes through Write-Console: a command's parameters reach the event log where module
                # logging is on, so the password itself is written straight to the console
                Write-Console 'Password: ' -kind success -noNewline
                $Host.UI.WriteLine([System.Net.NetworkCredential]::new('', $password).Password)
            }
            if ($shownRecordPath) { Write-Console "Record written: $shownRecordPath" -kind detail }

            if ($groupRecord.Count -gt 0) {
                Write-Console "$($groupRecord.Count) group membership(s) did not carry over - they are listed in the record." -kind warning
                foreach ($group in $groupRecord) {
                    Write-Console "    [$($group.category)] $($group.name)" -kind detail
                }
            }
            Write-Console ""
        } catch {
            $exitCode = 1

            $failedWho = if ($friendlyName) {
                $friendlyName
            } elseif ($sourceIdentity) { $sourceIdentity } else { '' }

            # The record path only once the record exists (after the YES); before that the full detail is shown
            Write-ErrorReport -errorRecord $_ -heading 'CONVERSION FAILED' -context $failedWho -recordPath $(if ($logRecord) { $logPath }) -Verbose:$verboseRequested

            # Add the failure to the record (if one exists yet); 'rolled back' already says more than 'failed'
            if ($logRecord -and $logPath) {

                $logRecord.error = Get-ErrorDetail -errorRecord $_
                $conversionItem.completedSteps = $completedSteps

                if ($logRecord.result -eq 'incomplete') { $logRecord.result = 'failed' }
                $conversionItem.outcome = $logRecord.result

                # Not fatal: the failure is already reported; a file problem must not replace it
                try {
                    Export-JsonRecord -record $logRecord -path $logPath | Out-Null
                    Write-Console "  the failure above was added to $logPath`n" -kind detail
                } catch {
                    Write-Console "The failure above could not be added to the record at '$logPath': $($_.Exception.Message)" -kind warning
                }
            }

            $failureCount++
        }

        if ($isSingleRun) { break }
    }

    # --- Summary ---------------------------------------------------------------
    if ($conversionCount -gt 0 -or $failureCount -gt 0) {
        Write-Console 'Summary' -kind section
        Write-Console "  Converted $conversionCount$(if ($failureCount -gt 0) { " | Failed $failureCount" })"
        Write-Console ''
    }
} catch {
    # Anything outside a single conversion: config, modules, an unusable prompt. No record covers it, so full detail
    $exitCode = 1
    Write-ErrorReport -errorRecord $_ -heading 'RUN FAILED' -Verbose:$verboseRequested
} finally {
    # A run started inside the session (VS Code's Run dot-sources it) leaves no pinned DC behind
    if ($PSDefaultParameterValues) { $PSDefaultParameterValues.Remove('*-AD*:Server') }
    Wait-BeforeExit -pause
}

exit $exitCode

#endregion [MAIN]