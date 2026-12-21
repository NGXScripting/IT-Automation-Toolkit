<#
    ITAT.ActiveDirectory.Core  (version: see ITAT.ActiveDirectory.Core.psd1)

    Everything that knows Active Directory or this organization's schema: company and site
    lookups, the account index, manager resolution, the report engine and account creation.
    Needs ITAT.Global.Core loaded first (scripts import it before this module).
    Exports are listed in the .psd1 manifest; anything not listed there stays private.
#>

#region [DOMAIN CONTROLLER]

<#
.SYNOPSIS
    Finds a domain controller that answers, and has every AD command in the run use it.
.DESCRIPTION
    Tries environment.json's domainControllers in order; with none listed, the one Windows picks
    (DNS, the nearest in the AD site), then once more with a fresh lookup if that one is silent. A DC
    answers when its AD Web Services port (9389, what the AD module talks to) accepts a connection
    within dcTimeoutSeconds (environment.json; default 5). Without this, a missing network shows as
    the first AD command waiting AD Web Services' full 2 minutes.
    The DC that answers becomes the -Server of every AD command, in this module and in the calling
    script (through PSDefaultParameterValues), so an account created and then read back or moved is
    always on the same DC. Nothing answering throws, before anything is read or changed.
.PARAMETER config
    Hashtable from Get-ToolkitConfig with an 'environment' key.
.PARAMETER domainController
    Use this DC (a caller's, such as Update-ADEmployee handing its own to New-UserMailbox) instead
    of the list. Still checked.
.EXAMPLE
    $domainController = Connect-DomainController -config $config
#>
function Connect-DomainController {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$config,
        [string]$domainController
    )

    $environment = $config['environment']
    $timeoutSeconds = if ($environment.dcTimeoutSeconds) { [int]$environment.dcTimeoutSeconds } else { 5 }

    # True when the AD Web Services port accepts a connection in time; a name that doesn't resolve is false too
    $answers = {
        param($candidate)
        $client = New-Object System.Net.Sockets.TcpClient
        try {
            $attempt = $client.BeginConnect($candidate, 9389, $null, $null)
            return ($attempt.AsyncWaitHandle.WaitOne([TimeSpan]::FromSeconds($timeoutSeconds)) -and $client.Connected)
        } catch {
            return $false
        } finally {
            $client.Close()
        }
    }

    # A DC pinned earlier in this session isn't handed to the lookup below
    $script:PSDefaultParameterValues = @{}
    $tried = @()
    $answered = $null
    $listed = @(if ($domainController) { $domainController } else { @($environment.domainControllers) | Where-Object { $_ } })

    if ($listed.Count) {
        foreach ($candidate in $listed) {
            $tried += [string]$candidate
            if (& $answers ([string]$candidate)) {
                $answered = [string]$candidate
                break
            }
        }
    } else {
        # Windows' choice may be a cached DC that's gone; a forced lookup asks DNS again
        foreach ($forceDiscover in $false, $true) {
            $found = try {
                [string](Get-ADDomainController -Discover -ForceDiscover:$forceDiscover -ErrorAction Stop).HostName
            } catch {
                $null
            }
            if (-not $found -or $tried -contains $found) { continue }
            $tried += $found
            if (& $answers $found) {
                $answered = $found
                break
            }
        }
    }

    if (-not $answered) {
        $triedText = if ($tried.Count) { "Tried: $($tried -join ', ') ($timeoutSeconds s each)." } else { 'Windows found none for this domain.' }
        throw "No domain controller answered, so nothing was read or changed. $triedText Check the network or VPN, or list a reachable DC in environment.json's domainControllers."
    }

    # This module's commands and the calling script's: one DC for the whole run. The caller gets its own
    # copy of the table, so a script run normally leaves the session's defaults as they were
    $script:PSDefaultParameterValues = @{ '*-AD*:Server' = $answered }
    $callerDefaults = @{}
    $existing = $PSCmdlet.SessionState.PSVariable.GetValue('PSDefaultParameterValues')
    if ($existing) {
        foreach ($key in $existing.Keys) { $callerDefaults[$key] = $existing[$key] }
    }
    $callerDefaults['*-AD*:Server'] = $answered
    $PSCmdlet.SessionState.PSVariable.Set('PSDefaultParameterValues', $callerDefaults)

    return $answered
}

#endregion [DOMAIN CONTROLLER]

#region [COMPANY LOOKUP]

<#
.SYNOPSIS
    Builds the company code, name and OU lookups from environment.json.
.DESCRIPTION
    Returns three hashtables:
      codeToName   HQ01 -> 'Example Fiber LLC'       (what AD stores in 'company')
      nameToCode   'Example Fiber LLC' -> HQ01       (what reports show)
      codeToOU     HQ01 -> full DN of the target OU  (<company.ou>,<site.usersOU>,<baseOU>)
    codeToOU needs each company's 'site' key.
.PARAMETER config
    Hashtable from Get-ToolkitConfig with an 'environment' key.
.EXAMPLE
    $companies = Get-CompanyLookup -config $config
    $companies.codeToOU['HQ01']
#>
function Get-CompanyLookup {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)][hashtable]$config
    )

    $environment = $config['environment']
    if (-not $environment) { throw "environment.json was not loaded. Check the Configurations folder." }

    $baseOU = [string]$environment.baseOU

    $codeToName = @{}
    $nameToCode = @{}
    $codeToOU = @{}

    foreach ($companyProperty in $environment.companies.PSObject.Properties) {

        if ($companyProperty.Name -like '_*') { continue }

        $code = $companyProperty.Name
        $company = $companyProperty.Value
        $companyName = [string]$company.name

        if ($companyName) {
            $codeToName[$code] = $companyName

            # First code claiming a name wins, so keep names unique in the config.
            if (-not $nameToCode.ContainsKey($companyName)) { $nameToCode[$companyName] = $code }
        }

        # Full OU path for new accounts: needs the site's users OU
        if ($company.ou -and $company.site) {
            $siteConfig = $environment.sites.($company.site)

            if ($siteConfig) {
                $siteOU = if ($siteConfig.usersOU) { $siteConfig.usersOU } else { $siteConfig.ou }
                $codeToOU[$code] = "$($company.ou),$siteOU,$baseOU"
            } else {
                Write-Console "Company '$code' points at site '$($company.site)', which is not defined in environment.json. No target OU available for it." -kind warning
            }
        }
    }

    return @{
        codeToName = $codeToName
        nameToCode = $nameToCode
        codeToOU   = $codeToOU
    }
}

#endregion [COMPANY LOOKUP]

#region [ACCOUNT INDEX]

<#
.SYNOPSIS
    Indexes every user and contact under baseOU by displayName, and by a match key, in two AD queries.
.DESCRIPTION
    Each name maps to every account carrying it, so a .Count above 1 means a duplicate name.
    Keys ignore periods ('Doe Sr, John' finds 'Doe Sr., John'), because the toolkit writes names
    without them; look names up with their periods removed.
    keyUsers and keyContacts index the same accounts by -matchKey: for displayName they are
    the name indexes; for employeeID or objectGUID each value (ConvertTo-MatchKey form) maps to every
    account carrying it. An account without the value is left out of the key indexes only.
.PARAMETER config
    Hashtable from Get-ToolkitConfig with an 'environment' key.
.PARAMETER properties
    Extra AD properties to load on each account, beyond DisplayName, SamAccountName and DN.
.PARAMETER matchKey
    displayName (the default), employeeID or objectGUID: accounts.json input.matchKey.
.EXAMPLE
    $index = Get-ADAccountIndex -config $config
    $index.users['Smith, John'].Count
.EXAMPLE
    $index = Get-ADAccountIndex -config $config -matchKey 'employeeID'
    $index.keyUsers['10234']
#>
function Get-ADAccountIndex {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)][hashtable]$config,
        [string[]]$properties = @(),
        [ValidateSet('displayName', 'employeeID', 'objectGUID')][string]$matchKey = 'displayName'
    )

    $environment = $config['environment']
    if (-not $environment) { throw "environment.json was not loaded. Check the Configurations folder." }

    $baseOU = [string]$environment.baseOU

    # ObjectGUID comes with every object; employeeID has to be asked for
    $keyProperties = @(if ($matchKey -eq 'employeeID') { 'employeeID' })
    $userProperties = @('DisplayName', 'SamAccountName', 'DistinguishedName') + $properties + $keyProperties | Select-Object -Unique
    $contactProperties = @('DisplayName', 'DistinguishedName') + $properties + $keyProperties | Select-Object -Unique

    # Group-Object gives plain arrays; a stored List[object] came back as 'Argument types do not match'
    $userIndex = @{}
    $contactIndex = @{}
    $keyUsers = @{}
    $keyContacts = @{}

    # Periods ignored, so a sheet without them still finds an older account written with them; one Unicode
    # form, as the sheet's values are
    $nameKey = { (([string]$_.DisplayName) -replace '\.', '').Normalize([System.Text.NormalizationForm]::FormC) }

    # Plain copies made in the fetch's own pipeline: an object from a pinned DC is slow to read later
    $users = @(Get-ADUser -SearchBase $baseOU -Filter * -Properties $userProperties -ErrorAction Stop | Select-Object -Property *)
    $contacts = @(Get-ADObject -SearchBase $baseOU -LDAPFilter '(objectClass=contact)' -Properties $contactProperties -ErrorAction Stop | Select-Object -Property *)

    foreach ($set in @(@{ accounts = $users; byName = $userIndex; byKey = $keyUsers }, @{ accounts = $contacts; byName = $contactIndex; byKey = $keyContacts })) {
        $set.accounts | Where-Object { $_.DisplayName } | Group-Object -Property $nameKey |
        ForEach-Object { $set.byName[[string]$_.Name] = @($_.Group) }

        # An account without the key can't be found by it; the name index still holds it
        if ($matchKey -ne 'displayName') {
            $set.accounts | ForEach-Object { [PSCustomObject]@{ key = (ConvertTo-MatchKey -matchKey $matchKey -value $_.$matchKey); account = $_ } } |
            Where-Object { $_.key } | Group-Object -Property key |
            ForEach-Object { $set.byKey[[string]$_.Name] = @($_.Group | ForEach-Object { $_.account }) }
        }
    }

    return @{
        users       = $userIndex
        contacts    = $contactIndex
        keyUsers    = $(if ($matchKey -eq 'displayName') { $userIndex } else { $keyUsers })
        keyContacts = $(if ($matchKey -eq 'displayName') { $contactIndex } else { $keyContacts })
    }
}

<#
.SYNOPSIS
    One match-key value in the form both the sheet and AD are compared in.
.DESCRIPTION
    employeeID: trimmed text, compared exactly (leading zeros kept; a hashtable lookup ignores
    case). objectGUID: AD's own form, so braces and case don't matter; text that isn't a GUID comes
    back trimmed and finds nothing. displayName: periods dropped, one Unicode form, as the name index.
    Blank comes back as an empty string.
.PARAMETER matchKey
    displayName, employeeID or objectGUID.
.PARAMETER value
    A sheet cell or an AD value (a [guid] for objectGUID).
.EXAMPLE
    ConvertTo-MatchKey -matchKey 'objectGUID' -value '{3F2504E0-4F89-11D3-9A0C-0305E82C3301}'
#>
function ConvertTo-MatchKey {
    param(
        [Parameter(Mandatory)][string]$matchKey,
        $value
    )

    $text = ([string]$value).Trim()
    if (-not $text) { return '' }
    switch ($matchKey) {
        'objectGUID' {
            $guid = [guid]::Empty
            if ([guid]::TryParse($text, [ref]$guid)) { return $guid.ToString() }
            return $text
        }
        'displayName' { return ($text -replace '\.', '').Normalize([System.Text.NormalizationForm]::FormC) }
        default { return $text }
    }
}

#endregion [ACCOUNT INDEX]

#region [SMALL HELPER FUNCTIONS]

<#
.SYNOPSIS
    Pulls the name out of a DN, so a manager outside the index shows as 'Doe, John' not a DN.
.DESCRIPTION
    Can't simply split on commas: AD escapes the comma inside 'Last, First' as '\,'.
.PARAMETER distinguishedName
    The DN to read. Anything that isn't a DN comes back unchanged.
.EXAMPLE
    Get-NameFromDN 'CN=Doe\, John,OU=users,DC=example,DC=com'
#>
function Get-NameFromDN {
    param([string]$distinguishedName)

    if (-not $distinguishedName) { return $null }

    # Everything after CN= up to the first unescaped comma
    if ($distinguishedName -match '^\s*CN=((?:[^,\\]|\\.)*)') {
        # Remove the escaping backslashes ('\,' -> ',')
        return ($Matches[1] -replace '\\(.)', '$1').Trim()
    }

    return $distinguishedName
}

<#
.SYNOPSIS
    Shows a DN's first four OUs as 'users > parentOU > ...', to tell duplicate names apart.
.PARAMETER distinguishedName
    The DN to shorten.
.EXAMPLE
    Get-OUPath $user.DistinguishedName
#>
function Get-OUPath {
    param([string]$distinguishedName)

    # @() matters: with one OU, $ouParts would be a string and [0..0] its first character
    $ouParts = @(($distinguishedName -split ',') | Where-Object { $_ -like 'OU=*' })

    if ($ouParts.Count -eq 0) { return "(No OU found)" }

    $maxIndex = [Math]::Min(3, $ouParts.Count - 1)
    return (($ouParts[0..$maxIndex] -replace '^OU=') -join ' > ')
}

#endregion [SMALL HELPER FUNCTIONS]

#region [DUPLICATE MANAGERS]

<#
.SYNOPSIS
    Turns a manager's display name into a DN, picking between duplicates.
.DESCRIPTION
    With -userIndex the name is looked up there first: its keys ignore periods, as row matching
    does ('Doe Jr, Bob' finds 'Doe Jr., Bob'), and it costs no AD query. A name not in it (a
    manager outside baseOU, such as corporate, or one created earlier in the run) is searched for
    in the whole domain; an AD error there is thrown, not read as 'not found'.
    One match is returned as-is. With duplicates and environment.json's matchNearestManager
    true, the one sharing the most OU levels with the user (counted down from the domain root) is
    picked. A tie, the setting false or missing, or no -userOU asks the operator; a tie
    offers only the tied managers.
.PARAMETER managerName
    The manager's display name, as in the sheet.
.PARAMETER userOU
    The DN of the OU the user is in, or will be created in. Used only to pick between duplicates.
.PARAMETER userIndex
    The run's user index from Get-ADAccountIndex. Without it, AD is searched every time.
.PARAMETER config
    Pre-loaded config from Get-ToolkitConfig (environment). Without it environment.json is read,
    and only when there are duplicates.
.EXAMPLE
    Resolve-ManagerDN -managerName 'Doe, John' -userOU 'OU=HQ01,OU=Users,OU=HQ,DC=example,DC=com' -userIndex $userIndex
#>
function Resolve-ManagerDN {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        [string] $managerName,

        [string] $userOU,

        [hashtable] $userIndex,

        [hashtable] $config
    )

    # The run's own list first: periods ignored, as row matching does, and no AD query
    $managers = @()
    if ($userIndex) { $managers = @($userIndex[($managerName -replace '\.', '')] | Where-Object { $_ }) }

    if (-not $managers.Count) {
        # Not in it (outside baseOU, or new this run): the whole domain. A quote inside
        # the filter's quotes is doubled, so O'Brien is found. Several come back when the name is duplicated.
        # An AD error is the caller's to report, not a manager 'not found'
        $filterName = $managerName -replace "'", "''"
        $managers = @(Get-ADUser -Filter "displayname -eq '$filterName'" -Properties DisplayName, DistinguishedName, SamAccountName, Company -ErrorAction Stop | Select-Object -Property *)
    }

    if (-not $managers) { return $null }

    if ($managers.Count -eq 1) { return $managers[0].DistinguishedName }

    # Duplicates: with matchNearestManager on, the one sharing the most OU levels with the user, counted down
    # from the domain root. A tie, or the setting off, asks the operator
    if ($userOU) {
        if (-not $config) { $config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment' }

        if ($config['environment'].matchNearestManager -eq $true) {
            # Split on unescaped commas only: names hold escaped ones. Root first, so levels line up
            $userLevels = @($userOU -split '(?<!\\),' | ForEach-Object { $_.Trim() })
            [array]::Reverse($userLevels)

            $mostShared = -1
            $nearestManagers = @()
            foreach ($manager in $managers) {
                # The manager's own CN is dropped: only the OUs they sit in count
                $managerLevels = @($manager.DistinguishedName -split '(?<!\\),' | Select-Object -Skip 1 | ForEach-Object { $_.Trim() })
                [array]::Reverse($managerLevels)

                $shared = 0
                while ($shared -lt $userLevels.Count -and $shared -lt $managerLevels.Count -and $userLevels[$shared] -eq $managerLevels[$shared]) { $shared++ }

                if ($shared -gt $mostShared) {
                    $mostShared = $shared
                    $nearestManagers = @($manager)
                } elseif ($shared -eq $mostShared) {
                    $nearestManagers += $manager
                }
            }

            if ($nearestManagers.Count -eq 1) { return $nearestManagers[0].DistinguishedName }

            # A tie: only the tied managers are offered
            $managers = $nearestManagers
        }
    }

    # Show each duplicate's username and OU so the operator can tell them apart
    Write-Console "Multiple managers found with the name '$managerName':" -kind warning

    for ($i = 0; $i -lt $managers.Count; $i++) {
        $ouDisplay = Get-OUPath $managers[$i].DistinguishedName
        Write-Console ("{0}) Username: {1} | Display Name: {2} | OU: {3}" -f
            ($i + 1), $managers[$i].SamAccountName, $managers[$i].DisplayName, $ouDisplay)
    }

    do {
        Write-Console "Enter the number of the correct manager for '$managerName':" -kind prompt
        $selection = Read-Host

        if ([string]::IsNullOrWhiteSpace($selection)) {
            # Enter skips: no manager is set, and the loop can't trap the operator
            Write-Console "No selection made. Manager not assigned." -kind warning
            return $null
        }

        $selectionInt = $selection -as [int]

        if ($selectionInt -gt 0 -and $selectionInt -le $managers.Count) {
            return $managers[$selectionInt - 1].DistinguishedName
        }

        Write-Console "Invalid selection. Please enter a number between 1 and $($managers.Count).`n" -kind warning
    } while ($true)
}

#endregion [DUPLICATE MANAGERS]

#region [SITE DETAILS]

<#
.SYNOPSIS
    Returns the address and location properties for a company code.
.DESCRIPTION
    Starts from the site's 'properties' in environment.json, then applies the site's
    'companyOverrides' for that company. Keys come back exactly as named in the JSON.
    The site is the company's own 'site' key, never guessed: a company that isn't in
    environment.json, or has no site, gets a warning and $null.
.PARAMETER companyCode
    Company code as in environment.json, such as 'HQ01'.
.PARAMETER config
    Pre-loaded config from Get-ToolkitConfig. Pass it in loops so the JSON isn't re-read per user.
.EXAMPLE
    (Get-SiteDetails -companyCode 'CL17').street
#>
function Get-SiteDetails {
    param (
        [Parameter(Mandatory = $true)]
        [string]$companyCode,

        [hashtable]$config
    )

    if ([string]::IsNullOrWhiteSpace($companyCode)) {
        Write-Console "Get-SiteDetails was called with an empty company code." -kind warning
        return $null
    }

    if (-not $config) { $config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment' }
    $environment = $config['environment']

    $code = $companyCode.Trim().ToUpper()

    # Only the company's own 'site' key: the site is never guessed from the code
    $companyEntry = $environment.companies.$code
    $siteCode = if ($companyEntry -and $companyEntry.site) { [string]$companyEntry.site } else { $null }

    $siteConfig = if ($siteCode) { $environment.sites.$siteCode } else { $null }
    if (-not $siteConfig) {
        Write-Console "No site found in environment.json for company '$code' (site '$siteCode'). No address details are set." -kind warning
        return $null
    }

    $details = [ordered]@{}
    foreach ($property in $siteConfig.properties.PSObject.Properties) {
        $details[$property.Name] = $property.Value
    }

    # Company overrides win (such as a street address per building)
    $companyOverride = $siteConfig.companyOverrides.$code
    if ($companyOverride) {
        foreach ($property in $companyOverride.PSObject.Properties) { $details[$property.Name] = $property.Value }
    }

    return [PSCustomObject]$details
}

#endregion [SITE DETAILS]

#region [ATTRIBUTE MAP]

<#
.SYNOPSIS
    Loads attributes.json: every attribute the toolkit updates, carries, stamps or reports, checked once.
.DESCRIPTION
    Returns 'entries' (key -> entry, in file order, keys ignoring case) and 'stamps' (action -> attribute
    -> text, already expanded). Each entry has its report column worked out (header, source, format,
    isDate, isNumber, align, width, replace, conditionalFormat), so every entry can be reported.
    summary is false for an entry Update-ADEmployee's change summary leaves out.
    Anything wrong in the file - a summary that isn't true or false, an unknown when, normalize, lookup, calc, stamp action or named
    conditional format, a date without its format, a report number that isn't true or false or is also a date, two entries claiming one sheet name or updating one
    attribute, an update to a stamped attribute, or not exactly one required column - stops here with
    every problem listed, before a script touches AD.
.PARAMETER config
    Hashtable from Get-ToolkitConfig with an 'attributes' key.
.EXAMPLE
    $attributeMap = Get-AttributeMap -config $config
    $attributeMap.entries['hired'].update.dateFormat
#>
function Get-AttributeMap {
    param(
        [Parameter(Mandatory)][hashtable]$config
    )

    $file = $config['attributes']
    if (-not $file -or -not $file.attributes) {
        throw "attributes.json was not loaded, or has no 'attributes' block. Check the Configurations folder."
    }

    # Keys ignore case, so a profile can spell a column either way
    $entries = New-Object System.Collections.Specialized.OrderedDictionary ([StringComparer]::OrdinalIgnoreCase)
    $problems = @()
    $requiredKeys = @()
    $sheetNames = @{}

    foreach ($property in $file.attributes.PSObject.Properties) {
        if ($property.Name -like '_*') { continue }
        $key = $property.Name
        $raw = $property.Value
        $attribute = [string]$raw.attribute
        $header = if ($raw.header) { [string]$raw.header } else { $key }
        $calc = [string]$raw.report.calc

        if (-not $attribute -and -not $calc) { $problems += "'$key' has neither an attribute nor a report calc."; continue }
        if ($calc -and -not $script:reportCalculations.ContainsKey($calc)) { $problems += "'$key' uses an unknown report calc '$calc'." }

        # --- update: how a sheet column is read and written ---------------------
        $update = $null
        if ($raw.update) {
            $when = [string]$raw.update.when
            $normalize = @($raw.update.normalize | Where-Object { $_ } | ForEach-Object { [string]$_ })
            $lookup = [string]$raw.update.lookup
            $aliases = @($raw.update.aliases | Where-Object { $_ } | ForEach-Object { [string]$_ })

            if (-not $attribute) { $problems += "'$key' has an update block but no attribute." }
            # match: read only to find the account (accounts.json input.matchKey), never written
            if ($when -and $when -notin @('always', 'create', 'includeAttributes', 'match')) { $problems += "'$key' update.when is '$when'; use always, create, includeAttributes or match." }
            if (-not $when -and -not $raw.update.required) { $problems += "'$key' update needs when (always, create, includeAttributes or match), or required." }
            foreach ($rule in $normalize) {
                if ($rule -notin @('noPeriods', 'upper', 'lower', 'date', 'boolean')) { $problems += "'$key' update.normalize '$rule' is unknown; use noPeriods, upper, lower, date or boolean." }
            }
            if ($normalize -contains 'date' -and -not $raw.update.dateFormat) { $problems += "'$key' normalizes a date but has no update.dateFormat to write it in." }
            if ($lookup -and $lookup -notin @('managerDN', 'companyName', 'jobTitle', 'department')) { $problems += "'$key' update.lookup '$lookup' is unknown; use managerDN, companyName, jobTitle or department." }
            if ($raw.update.required) { $requiredKeys += $key }

            # One sheet name means one entry, or a column could be read twice
            foreach ($sheetName in @($header) + $aliases) {
                if ($sheetNames.ContainsKey($sheetName)) {
                    $problems += "'$key' and '$($sheetNames[$sheetName])' both use the sheet name '$sheetName'."
                } else {
                    $sheetNames[$sheetName] = $key
                }
            }

            $update = [PSCustomObject]@{
                when       = $when
                required   = [bool]$raw.update.required
                normalize  = $normalize
                dateFormat = [string]$raw.update.dateFormat
                lookup     = $lookup
                aliases    = $aliases
            }
        }

        # --- report: a list of rules, or the name of one in conditionalFormats --
        $conditionalFormat = $raw.report.conditionalFormat
        if ($conditionalFormat -is [string]) {
            $namedRules = $file.conditionalFormats.$conditionalFormat
            if (-not $namedRules) { $problems += "'$key' uses conditional format '$conditionalFormat', which conditionalFormats doesn't define." }
            $conditionalFormat = $namedRules
        }

        # A whole number written as a real number, so Excel has no "number stored as text" to flag
        if ($null -ne $raw.report.number -and $raw.report.number -isnot [bool]) { $problems += "'$key' report.number is '$($raw.report.number)'; use true or false." }
        if ($raw.report.number -eq $true -and $raw.report.dateFormat) { $problems += "'$key' report has both number and dateFormat; use one." }

        # Shown in Update-ADEmployee's change summary unless set to false
        if ($null -ne $raw.summary -and $raw.summary -isnot [bool]) { $problems += "'$key' summary is '$($raw.summary)'; use true or false." }
        $inSummary = $raw.summary -ne $false

        $entries[$key] = [PSCustomObject]@{
            key         = $key
            attribute   = $attribute
            header      = $header
            summary     = $inSummary
            update      = $update
            carry       = [bool]$raw.convert.carry
            afterCreate = [bool]$raw.convert.afterCreate
            stamp       = $raw.stamp
            report      = [PSCustomObject]@{
                header            = if ($raw.report.header) { [string]$raw.report.header } else { $header }
                source            = if ($calc) { "calc:$calc" } else { $attribute }
                format            = [string]$raw.report.dateFormat
                isDate            = [bool]$raw.report.dateFormat
                isNumber          = $raw.report.number -eq $true
                align             = [string]$raw.report.align
                width             = $raw.report.width
                replace           = $raw.report.replace
                conditionalFormat = $conditionalFormat
            }
        }
    }

    # One written attribute means one entry, or a row could set it twice. An attribute's own name may be
    # read as a column (accounts.json input.matchAttributeNames), so it can't be another entry's sheet name
    $writers = @{}
    foreach ($entry in @($entries.Values | Where-Object { $_.update -and $_.attribute })) {
        if ($writers.ContainsKey($entry.attribute)) {
            $problems += "'$($entry.key)' and '$($writers[$entry.attribute])' both update '$($entry.attribute)'."
        } else {
            $writers[$entry.attribute] = $entry.key
        }
        if ($sheetNames.ContainsKey($entry.attribute) -and $sheetNames[$entry.attribute] -ne $entry.key) {
            $problems += "'$($sheetNames[$entry.attribute])' uses the sheet name '$($entry.attribute)', which is the attribute '$($entry.key)' updates."
        }
    }

    # The jobTitle lookup writes the description from employeeStandardizations.json, so no entry may write it too
    $titleEntry = @($entries.Values | Where-Object { $_.update -and $_.update.lookup -eq 'jobTitle' })[0]
    if ($titleEntry -and $writers.ContainsKey('description')) {
        $problems += "'$($writers['description'])' updates 'description', which '$($titleEntry.key)' (lookup jobTitle) writes from employeeStandardizations.json."
    }

    if ($requiredKeys.Count -ne 1) {
        $problems += "Exactly one entry must have update.required (the column rows are matched on); found $($requiredKeys.Count)$(if ($requiredKeys) { ": $($requiredKeys -join ', ')" })."
    }

    # --- stamps: action -> attribute -> text, expanded once for the run ---------
    $stamps = @{}
    foreach ($entry in $entries.Values) {
        if (-not $entry.stamp) { continue }
        if (-not $entry.attribute -or -not $entry.stamp.template) { $problems += "'$($entry.key)' has a stamp but no attribute or template."; continue }

        foreach ($action in $entry.stamp.actions.PSObject.Properties) {
            if ($action.Name -like '_*') { continue }
            if ($action.Name -notin @('create', 'update', 'toUser', 'toContact')) {
                $problems += "'$($entry.key)' stamp action '$($action.Name)' is unknown; use create, update, toUser or toContact."
                continue
            }
            if (-not $stamps.ContainsKey($action.Name)) { $stamps[$action.Name] = @{} }
            $stamps[$action.Name][$entry.attribute] = Expand-PathToken -text ([string]$entry.stamp.template) -tokens @{ action = [string]$action.Value }
        }
        # The stamp is written after the row's values, so a sheet value for it could never land
        if ($writers.ContainsKey($entry.attribute)) { $problems += "'$($writers[$entry.attribute])' updates '$($entry.attribute)', which '$($entry.key)' stamps." }
    }

    if ($problems) { throw "attributes.json needs fixing:`n  - $($problems -join "`n  - ")" }

    return [PSCustomObject]@{
        entries = $entries
        stamps  = $stamps
    }
}

#endregion [ATTRIBUTE MAP]

#region [STANDARDIZATIONS]

<#
.SYNOPSIS
    Loads the standardizations: today the employee standards (employeeStandardizations.json), checked once.
.DESCRIPTION
    Today this reads only the employee standards: each site's standard job titles and departments. The
    name is broader on purpose: other standards a site sets (group name prefixes and suffixes, computer
    locations ...) can be added here later.
    Returns 'enabled', 'onUnknown' (hold or write), 'ignoreTitles' and 'protectedDescriptions' (regular
    expressions), 'placement' (settings.placement: placeNewAccounts, placeUpdatedAccounts, contactOU, exclude) and
    'sites': site code -> @{ title = @{ standardFor; descriptionFor }; department = @{ standardFor;
    ouFor } }. standardFor maps a matching key (any case, repeated spaces ignored) of a standard name
    or alias to the standard name. A site with no titles (or no departments) doesn't check them.
    The switch is employeeStandardizations in environment.json; a missing key is off. On: the
    file must exist, or this stops the run before anything changes, so a run never goes ahead without
    the standards it was set up for. Off: the file isn't read, present or not, so a file dropped in
    untested changes nothing until the switch is turned on. -ignoreStandards turns them off for one run
, but the file is still required and its ignoreTitles and protectedDescriptions still apply.
    Off (either way): enabled is false, sites is empty and both placement flags are false, so nothing is
    standardized or placed by department. Anything wrong in a file that is read - an unknown onUnknown,
    a pattern that isn't a valid regular expression, a title without a description, or one name used
    twice in a site - stops here with every problem listed, before a script touches AD.
.PARAMETER config
    Hashtable from Get-ToolkitConfig, with 'environment' and, when the file exists, 'employeeStandardizations'
    (scripts ask for it with -optional).
.PARAMETER ignoreStandards
    Off for this run, whatever the switch says (Update-ADEmployee's switch).
.EXAMPLE
    $standards = Get-Standardizations -config $config
.EXAMPLE
    $standards = Get-Standardizations -config $config -ignoreStandards:$ignoreStandards
#>
function Get-Standardizations {
    param(
        [Parameter(Mandatory)][hashtable]$config,
        [switch]$ignoreStandards
    )

    # The switch decides whether the file counts at all; a missing key is off
    $switchOn = [bool]$config['environment'].employeeStandardizations
    $file = if ($switchOn) { $config['employeeStandardizations'] } else { $null }
    if ($switchOn -and -not $file) {
        throw 'Employee standardizations are on (employeeStandardizations in environment.json), but no employeeStandardizations.json was found. Turn them off to proceed.'
    }
    $problems = @()
    $sites = @{}
    $enabled = $switchOn -and -not $ignoreStandards

    $onUnknown = if ($file -and $file.settings.onUnknown) { [string]$file.settings.onUnknown } else { 'hold' }
    if ($onUnknown -notin @('hold', 'write')) { $problems += "settings.onUnknown is '$onUnknown'; use hold or write." }

    $patterns = @{}
    foreach ($listName in @('ignoreTitles', 'protectedDescriptions')) {
        $patterns[$listName] = @($file.settings.$listName | Where-Object { $_ } | ForEach-Object { [string]$_ })
        foreach ($pattern in $patterns[$listName]) {
            try { [void][regex]::new($pattern) } catch { $problems += "settings.$listName '$pattern' isn't a valid regular expression." }
        }
    }

    # '$_ -and': with no file, a $null piped in would otherwise pass as a property with no name.
    # Off: the lists aren't read, so a half-built or example file never stops a run
    foreach ($site in @(if ($enabled) { $file.sites.PSObject.Properties | Where-Object { $_ -and $_.Name -notlike '_*' } })) {
        $siteStandards = @{}

        # Titles carry a description, departments an OU; both find their standard name the same way
        foreach ($kind in @('title', 'department')) {
            $standardFor = @{}
            $detailFor = @{}

            foreach ($item in @($site.Value."$($kind)s".PSObject.Properties | Where-Object { $_ -and $_.Name -notlike '_*' })) {
                $standard = ($item.Name -replace '\s+', ' ').Trim()
                if ($kind -eq 'title') {
                    $description = [string]$item.Value.description
                    if (-not $description.Trim()) { $problems += "$($site.Name) title '$standard' has no description." }
                    $detailFor[$standard] = $description.Trim()
                } else {
                    $detailFor[$standard] = ([string]$item.Value.ou).Trim()
                }

                # The name and each alias find the standard name; one name can't point two ways
                foreach ($name in @($standard) + @($item.Value.aliases | Where-Object { $_ })) {
                    $key = ([string]$name -replace '\s+', ' ').Trim().ToLowerInvariant()
                    if ($standardFor.ContainsKey($key) -and $standardFor[$key] -ne $standard) {
                        $problems += "$($site.Name) uses '$name' for both '$($standardFor[$key])' and '$standard'."
                    } else {
                        $standardFor[$key] = $standard
                    }
                }
            }

            if ($standardFor.Count) {
                $siteStandards[$kind] = if ($kind -eq 'title') {
                    @{ standardFor = $standardFor; descriptionFor = $detailFor }
                } else {
                    @{ standardFor = $standardFor; ouFor = $detailFor }
                }
            }
        }

        if ($siteStandards.Count) { $sites[$site.Name] = $siteStandards }
    }

    if ($problems) { throw "employeeStandardizations.json needs fixing:`n  - $($problems -join "`n  - ")" }

    $placement = $file.settings.placement
    return [PSCustomObject]@{
        enabled               = $enabled
        onUnknown             = $onUnknown
        ignoreTitles          = $patterns['ignoreTitles']
        protectedDescriptions = $patterns['protectedDescriptions']
        placement             = [PSCustomObject]@{
            # Off: no department OUs to place by, so new accounts go to the company OU and updates move no one
            placeNewAccounts     = $enabled -and [bool]$placement.placeNewAccounts
            # Off unless set: an update moves an account only when the organization asks for it
            placeUpdatedAccounts = $enabled -and [bool]$placement.placeUpdatedAccounts
            contactOU            = ([string]$placement.contactOU).Trim()
            # ',' keeps an empty list a list ($null means every search scope)
            exclude              = if ($placement -and $placement.PSObject.Properties['exclude']) { , @($placement.exclude) } else { $null }
        }
        sites                 = $sites
    }
}

<#
.SYNOPSIS
    Checks one job title or department against a site's standard list.
.DESCRIPTION
    Returns status, value and detail (a title's description, a department's OU path):
      standard   the value is a standard name
      alias      an alias of a standard name; value is the standard one
      unknown    not in the site's list; value is as sent, no detail
      ignored    a title matching settings.ignoreTitles (service accounts, SYSTEM ...) and not listed
      unchecked  no site, or the site has no list of this kind
    Matching ignores case and repeated spaces.
.PARAMETER standards
    From Get-Standardizations.
.PARAMETER kind
    title or department.
.PARAMETER site
    The site code (HQ), or empty when it couldn't be worked out.
.PARAMETER value
    The title or department as sent.
.EXAMPLE
    $check = Resolve-Standardization -standards $standards -kind 'title' -site 'HQ' -value 'Lube Tech'
#>
function Resolve-Standardization {
    param(
        [Parameter(Mandatory)]$standards,
        [Parameter(Mandatory)][ValidateSet('title', 'department')][string]$kind,
        [string]$site,
        [Parameter(Mandatory)][string]$value
    )

    $sent = ($value -replace '\s+', ' ').Trim()
    $list = if ($site -and $standards.sites[$site]) { $standards.sites[$site][$kind] } else { $null }
    $standard = if ($list) { $list.standardFor[$sent.ToLowerInvariant()] } else { $null }

    $status = if ($standard) {
        if ($standard -ceq $sent) { 'standard' } else { 'alias' }
    } elseif ($kind -eq 'title' -and @($standards.ignoreTitles | Where-Object { $sent -match $_ }).Count) {
        'ignored'
    } elseif ($list) {
        'unknown'
    } else {
        'unchecked'
    }

    return [PSCustomObject]@{
        status = $status
        value  = if ($standard) { $standard } else { $sent }
        detail = if (-not $standard) { $null } elseif ($kind -eq 'title') { $list.descriptionFor[$standard] } else { $list.ouFor[$standard] }
    }
}

<#
.SYNOPSIS
    Works out the OU a person belongs in from their standard department, and checks it exists.
.DESCRIPTION
    A department's 'ou' in employeeStandardizations.json is a path under the site's users OU, where {company}
    stands for the person's company OU (environment.json companies.<code>.ou). A contact goes to
    settings.placement.contactOU instead when that is set: a path under the site's OU, {company}
    allowed. Returns dn (or $null) and reason (why there's no DN: no OU for the department, no
    company where {company} needs one, or an OU that doesn't exist in AD). An OU is looked up in AD
    once per session.
.PARAMETER standards
    From Get-Standardizations.
.PARAMETER environment
    The environment.json config.
.PARAMETER site
    The site code.
.PARAMETER department
    The standard department.
.PARAMETER companyCode
    The person's company code, or empty.
.PARAMETER contact
    The object is a contact.
.EXAMPLE
    $placement = Resolve-PlacementOU -standards $standards -environment $config['environment'] -site 'HQ' -department 'Production, Line 1' -companyCode 'HQ01'
#>
function Resolve-PlacementOU {
    param(
        [Parameter(Mandatory)]$standards,
        [Parameter(Mandatory)]$environment,
        [Parameter(Mandatory)][string]$site,
        [Parameter(Mandatory)][string]$department,
        [string]$companyCode,
        [switch]$contact
    )

    $siteConfig = $environment.sites.$site
    $departments = if ($standards.sites[$site]) { $standards.sites[$site]['department'] } else { $null }
    $path = if ($departments) { [string]$departments.ouFor[$department] } else { '' }

    # Contacts can live apart from users (a Contacts OU); empty contactOU keeps them with the users
    $under = "$($siteConfig.usersOU),$($environment.baseOU)"
    if ($contact -and $standards.placement.contactOU) {
        $path = $standards.placement.contactOU
        $under = "$($siteConfig.ou),$($environment.baseOU)"
    }
    if (-not $path) { return [PSCustomObject]@{ dn = $null; reason = "no OU for department '$department' in employeeStandardizations.json" } }

    if ($path -match '\{company\}') {
        $companyOU = if ($companyCode) { [string]$environment.companies.$companyCode.ou } else { '' }
        if (-not $companyOU) { return [PSCustomObject]@{ dn = $null; reason = "no company OU for company '$companyCode'" } }
        $path = $path -replace '\{company\}', $companyOU
    }
    $dn = "$path,$under"

    if (-not $script:ouExists) { $script:ouExists = @{} }
    if (-not $script:ouExists.ContainsKey($dn)) {
        $script:ouExists[$dn] = try {
            [bool](Get-ADOrganizationalUnit -Identity $dn -ErrorAction Stop)
        } catch {
            # Only 'not found' is an answer worth remembering; a dead DC must stop the run, not read as a missing OU
            if ($_.CategoryInfo.Reason -ne 'ADIdentityNotFoundException') { throw }
            $false
        }
    }
    if (-not $script:ouExists[$dn]) { return [PSCustomObject]@{ dn = $null; reason = "OU '$dn' doesn't exist" } }

    return [PSCustomObject]@{ dn = $dn; reason = $null }
}

<#
.SYNOPSIS
    Decides whether one AD account sits in its department's OU. Nothing is changed in AD.
.DESCRIPTION
    The one check behind Sync-ADPlacement and the placement of updated accounts in Update-ADEmployee.
    status is one of:
      excluded     a disabled user, or an account a skipped search scope matches (-skipRules)
      leftInPlace  no department, a department that isn't a standard one or alias, or no OU for it
                   (no company OU, an OU that doesn't exist): reason says which
      placed       already in its department's OU
      move         not in it: from and to are the current and target OU
    The department and company code default to the account's own (its AD department, and the code
    of its AD company name). Returns status, department (the standard one, or as sent when it isn't
    standard), from, to and reason.
.PARAMETER account
    The user or contact from AD, with DistinguishedName, ObjectClass, and for a user Enabled and
    SamAccountName; Department and Company when no -department or -companyCode is given.
.PARAMETER standards
    From Get-Standardizations.
.PARAMETER environment
    The environment.json config.
.PARAMETER site
    The site code.
.PARAMETER skipRules
    From Get-ScopeRules: the scopes left alone. $null skips nothing but disabled users.
.PARAMETER nameToCode
    Company name -> code, from Get-CompanyLookup.
.PARAMETER department
    The department to place by (a sheet's), instead of the account's own.
.PARAMETER companyCode
    The company code to place by, instead of the one from the account's company.
.EXAMPLE
    $placement = Resolve-AccountPlacement -account $user -standards $standards -environment $config['environment'] -site 'HQ' -skipRules $skipRules -nameToCode $companies.nameToCode
#>
function Resolve-AccountPlacement {
    param(
        [Parameter(Mandatory)]$account,
        [Parameter(Mandatory)]$standards,
        [Parameter(Mandatory)]$environment,
        [Parameter(Mandatory)][string]$site,
        $skipRules,
        [hashtable]$nameToCode = @{},
        [string]$department,
        [string]$companyCode
    )

    $isContact = $account.ObjectClass -eq 'contact'
    # The parent OU: the DN after the first unescaped comma
    $result = [PSCustomObject]@{ status = $null; department = $null; from = ([string]$account.DistinguishedName -replace '^(?:[^,\\]|\\.)+,', ''); to = $null; reason = $null }

    if ((-not $isContact -and $account.Enabled -ne $true) -or
        (-not $isContact -and $skipRules.userRegex -and $account.SamAccountName -match $skipRules.userRegex) -or
        ($skipRules.ouRegex -and $account.DistinguishedName -match $skipRules.ouRegex)) {
        $result.status = 'excluded'
        return $result
    }

    if (-not $department -and $account.Department) { $department = ([string]$account.Department).Trim() }
    if (-not $department) {
        $result.status = 'leftInPlace'
        $result.reason = 'no department'
        return $result
    }
    $standard = Resolve-Standardization -standards $standards -kind 'department' -site $site -value $department
    if ($standard.status -eq 'unknown') {
        $result.status = 'leftInPlace'
        $result.department = $department
        $result.reason = "department '$department' isn't in employeeStandardizations.json"
        return $result
    }
    $result.department = $standard.value

    if (-not $companyCode -and $account.Company) { $companyCode = [string]$nameToCode[([string]$account.Company).Trim()] }
    $target = Resolve-PlacementOU -standards $standards -environment $environment -site $site -department $standard.value -companyCode $companyCode -contact:$isContact
    if (-not $target.dn) {
        $result.status = 'leftInPlace'
        $result.reason = $target.reason
        return $result
    }

    $result.to = $target.dn
    $result.status = if ($result.from -eq $target.dn) { 'placed' } else { 'move' }
    return $result
}

#endregion [STANDARDIZATIONS]

#region [SEARCH SCOPES]

<#
.SYNOPSIS
    Builds one site's rules for a set of search scopes from environment.json.
.DESCRIPTION
    A search scope is a named set of accounts (service, admin, test, ras, terminated, contractors,
    sharedContacts ...), defined under environment.json's searchScopes (every site) and under each
    site's searchScopes; the two are combined. Each has 'users' (regular expressions, matched against
    the whole username) and 'ous' (DN pieces under the base OU, matched anywhere in the DN).
    -names picks the scopes; without it, every scope. An entry starting with 'OU=' is a raw OU, the
    full path with its site, and only counts when -site is that site. A name no part of the file
    defines stops the run, since a typo would otherwise match nobody.
    Returns names (as given), userRegex and ouRegex ($null when nothing applies), searchOUs (the
    matched OUs as full DNs, for searching them directly) and normalSearch (the site's searchOU as
    full DNs; the site's top OU when searchOU is empty).
.PARAMETER config
    Hashtable from Get-ToolkitConfig with an 'environment' key.
.PARAMETER site
    The site code.
.PARAMETER names
    Scope names or raw OUs. $null: every scope; an empty list: none.
.EXAMPLE
    $skipRules = Get-ScopeRules -config $config -site 'HQ' -names 'service', 'admin', 'test'
.EXAMPLE
    $keepRules = Get-ScopeRules -config $config -site 'HQ' -names 'terminated', 'OU=vra,OU=IT,OU=users,OU=parentOU'
#>
function Get-ScopeRules {
    param(
        [Parameter(Mandatory)][hashtable]$config,
        [Parameter(Mandatory)][string]$site,
        [AllowNull()][string[]]$names
    )

    $environment = $config['environment']
    $siteConfig = $environment.sites.$site
    if (-not $siteConfig) { throw "Site '$site' is not defined in environment.json." }
    $baseOU = [string]$environment.baseOU
    $sections = @(@($environment.searchScopes) + @($siteConfig.searchScopes) | Where-Object { $_ })

    # Every scope name defined anywhere, so a scope only one site has still counts as known
    $defined = @(@($environment.searchScopes) + @($environment.sites.PSObject.Properties | ForEach-Object { $_.Value.searchScopes }) |
        Where-Object { $_ } | ForEach-Object { $_.PSObject.Properties.Name } | Where-Object { $_ -notlike '_*' } | Select-Object -Unique)
    if ($null -eq $names) { $names = $defined }
    $rawOUs = @($names | Where-Object { $_ -match '^\s*OU=' } | ForEach-Object { $_.Trim() })
    $scopeNames = @($names | Where-Object { $_ -notmatch '^\s*OU=' })
    $unknown = @($scopeNames | Where-Object { $defined -notcontains $_ })
    if ($unknown) { throw "environment.json has no search scope named '$($unknown -join "', '")'. Its scopes: $($defined -join ', '). A raw OU starts with OU=." }

    $users = @()
    $ous = @()
    foreach ($section in $sections) {
        foreach ($name in $scopeNames) {
            $users += @($section.$name.users)
            $ous += @($section.$name.ous)
        }
    }
    # A raw OU names its site, so it only counts when this run is for that site
    $ous += @($rawOUs | Where-Object { $_ -eq $siteConfig.ou -or $_.EndsWith(",$($siteConfig.ou)", [StringComparison]::OrdinalIgnoreCase) })
    $users = @($users | Where-Object { $_ } | ForEach-Object { ([string]$_).Trim() } | Select-Object -Unique)
    # Checked one by one now: joined into one expression, a bad pattern would fail at first use with a message naming none of them
    foreach ($pattern in $users) {
        try { [void][regex]::new($pattern) } catch { throw "environment.json: the search scope user pattern '$pattern' isn't a valid regular expression." }
    }
    $ous = @($ous | Where-Object { $_ } | ForEach-Object { ([string]$_).Trim() } | Select-Object -Unique)

    # The normal search; an empty searchOU means the whole site
    $normalSearch = @(@($siteConfig.searchOU) | Where-Object { $_ })
    if (-not $normalSearch) { $normalSearch = @($siteConfig.ou) }

    return [PSCustomObject]@{
        names        = @($names)
        # Anchored: 'kmoss' must not also match 'skmoss'. OU pieces are literal, so they're escaped
        userRegex    = if ($users) { '^(?:' + ($users -join '|') + ')$' } else { $null }
        ouRegex      = if ($ous) { '(?:' + (($ous | ForEach-Object { [regex]::Escape($_) }) -join '|') + ')' } else { $null }
        searchOUs    = @($ous | ForEach-Object { "$_,$baseOU" })
        normalSearch = @($normalSearch | ForEach-Object { "$_,$baseOU" })
    }
}

#endregion [SEARCH SCOPES]

#region [REPORTING - CALCULATION REGISTRY]

<#
    Report calculations. A report column (an attributes.json entry) is either a raw AD attribute
    or a named calculation (its report block's "calc": "inOrgChart"). Each calculation lists the AD attributes it
    needs, so the query asks for exactly what the profile uses. To add one: an entry here, plus a
    branch in Get-ADReportCalculation.
#>
$script:reportCalculations = @{
    'objectType'   = @('objectClass')
    'username'     = @('sAMAccountName')
    'companyCode'  = @('company')
    'manager'      = @('manager', 'displayName')
    'upperManager' = @('manager', 'displayName')
    'enabled'      = @('enabled', 'objectClass')
    'exchHidden'   = @('msExchHideFromAddressLists')
    'inOrgChart'   = @('manager', 'displayName', 'enabled', 'objectClass', 'msExchHideFromAddressLists')
    'ouPath'       = @('distinguishedName')
}

# Calculations that need the manager index (one extra AD query, skipped when unused)
$script:managerCalculations = @('manager', 'upperManager', 'inOrgChart')

# User-only properties: Get-ADObject throws on these for contacts, so they're dropped from that query
$script:userOnlyProperties = @(
    'enabled'
    'sAMAccountName'
    'lastLogonDate'
    'passwordLastSet'
    'passwordExpired'
    'accountExpirationDate'
    'lockedOut'
)

#endregion [REPORTING - CALCULATION REGISTRY]

#region [REPORTING - CONTEXT]

<#
.SYNOPSIS
    Builds everything a report run needs, once: columns, AD properties, lookups, search scopes.
.DESCRIPTION
    Also builds the manager index with one AD query, instead of two lookups per row.
.PARAMETER config
    Hashtable from Get-ToolkitConfig with 'environment', 'reports' and 'attributes'.
.PARAMETER reportProfile
    Profile name from reports.json, such as 'hr' or 'diagnostic-it'.
.PARAMETER sites
    Site codes this run covers; only these get search scope rules built.
.PARAMETER managerLevels
    How many levels of managers to show: Manager, Upper Manager, then Manager 3, Manager 4 ...,
    in place of the profile's manager columns (or at the end if it has none). 0 uses the
    profile's managerLevels, or its columns as listed. Capped by maxManagerLevels in reports.json
    defaults; without it, asking for levels stops the run. The levels after a chain ends show
    managerChainEnd (reports.json).
.PARAMETER includeAttributes
    Extra columns, comma-separated: a column key from attributes.json (employee, manager,
    inOrgChart ...) or a raw LDAP attribute, each with an optional header in brackets:
    'employee, ipPhone(Extension), whenCreated(Created)'. They follow the profile's columns. Raw
    attributes are checked against the AD schema first; a multi-value one is joined with '; '.
    With a profile other than defaults.customProfile, ' - Custom' is added to the file name.
.EXAMPLE
    $reportContext = Get-ADReportContext -config $config -reportProfile 'diagnostic-it' -sites @('HQ', 'BR')
.EXAMPLE
    $reportContext = Get-ADReportContext -config $config -reportProfile 'custom' -sites @('HQ') -includeAttributes 'employee, ipPhone(Extension)'
.EXAMPLE
    $reportContext = Get-ADReportContext -config $config -reportProfile 'hr' -sites @('HQ') -managerLevels 4
#>
function Get-ADReportContext {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)][hashtable]$config,
        [Parameter(Mandatory)][string]$reportProfile,
        [Parameter(Mandatory)][string[]]$sites,
        [int]$managerLevels = 0,
        [string]$includeAttributes
    )

    $environment = $config['environment']
    $reports = $config['reports']

    if (-not $environment) { throw "environment.json was not loaded. Check the Configurations folder." }
    if (-not $reports) { throw "reports.json was not loaded. Check the Configurations folder." }
    # Every column a profile can name comes from attributes.json
    $attributeMap = Get-AttributeMap -config $config

    # --- Resolve the requested profile ---------------------------------------
    $profileConfig = $reports.profiles.$reportProfile
    if (-not $profileConfig) {
        $available = ($reports.profiles.PSObject.Properties.Name | Where-Object { $_ -notlike '_*' }) -join ', '
        throw "Report profile '$reportProfile' is not defined in reports.json. Available profiles: $available"
    }

    # The profile's value wins; anything it leaves out comes from defaults
    $defaults = $reports.defaults
    $getSetting = {
        param($key, $fallback)
        if ($null -ne $profileConfig.$key) { return $profileConfig.$key }
        if ($null -ne $defaults.$key) { return $defaults.$key }
        return $fallback
    }

    # --- Manager levels --------------------------------------------------------
    # -managerLevels, else the profile's managerLevels, else its columns as listed. The levels replace
    # the profile's Manager / Upper Manager columns where the first of them sits, or go at the end.
    # They only add columns: every level comes from the one manager index, never another AD query
    $columnKeys = @($profileConfig.columns)

    # --- Included attributes (-includeAttributes) ------------------------------
    # Each item becomes a one-off column after the profile's own, so everything below treats it like any
    # other: a library column keeps its header, format and calculation; a raw attribute reads AD as named
    $oneOffColumns = @{}
    if ($includeAttributes) {
        $unknownAttributes = @()
        $schemaBase = $null

        # Commas inside brackets belong to a header, so only the others split the list
        foreach ($item in @($includeAttributes -split ',(?![^(]*\))' | ForEach-Object { $_.Trim() } | Where-Object { $_ })) {
            if ($item -notmatch '^([A-Za-z][\w-]*)\s*(?:\((.*)\))?$') {
                throw "-includeAttributes can't read '$item'. Use name or name(Header), separated by commas."
            }
            $itemName = $Matches[1]
            $itemHeader = ([string]$Matches[2]).Trim()

            if ($attributeMap.entries.Contains($itemName)) {
                $columnConfig = $attributeMap.entries[$itemName].report.PSObject.Copy()
                if ($itemHeader) { $columnConfig | Add-Member -NotePropertyName header -NotePropertyValue $itemHeader -Force }
            } else {
                # Checked against the schema once, so a typo stops the run with a clear message, not an AD error
                if (-not $schemaBase) { $schemaBase = (Get-ADRootDSE -ErrorAction Stop).schemaNamingContext }
                $schemaEntry = Get-ADObject -SearchBase $schemaBase -LDAPFilter "(lDAPDisplayName=$itemName)" -Properties lDAPDisplayName, isSingleValued, attributeSyntax -ErrorAction Stop | Select-Object -Property *
                if (-not $schemaEntry) { $unknownAttributes += $itemName; continue }

                # Octet strings and SIDs (photos, GUIDs) can't go in a cell
                if ([string]$schemaEntry.attributeSyntax -in @('2.5.5.10', '2.5.5.17')) {
                    throw "-includeAttributes: '$itemName' holds binary data, which a report can't show."
                }
                $attributeName = [string]$schemaEntry.lDAPDisplayName
                # Large integers (2.5.5.16) in a report are file times: pwdLastSet, lastLogonTimestamp, accountExpires.
                # They're shown in reports.json's dateTimeFormat, so the time is in the cell, not just when it's clicked
                $isFileTime = [string]$schemaEntry.attributeSyntax -eq '2.5.5.16'
                if ($isFileTime -and -not $defaults.dateTimeFormat) {
                    throw "reports.json has no defaults.dateTimeFormat, so '$itemName' (a date and time) has no format. Add it to the defaults block."
                }
                $columnConfig = [PSCustomObject]@{
                    header = if ($itemHeader) { $itemHeader } else { $attributeName }
                    source = $attributeName
                    join   = -not $schemaEntry.isSingleValued
                    format = if ($isFileTime) { [string]$defaults.dateTimeFormat } else { '' }
                    isDate = $isFileTime
                }
            }

            $oneOffKey = "include$($oneOffColumns.Count + 1)"
            $oneOffColumns[$oneOffKey] = $columnConfig
            $columnKeys += $oneOffKey
        }

        if ($unknownAttributes) {
            throw "-includeAttributes: not a key in attributes.json or an attribute in AD: $($unknownAttributes -join ', ')."
        }
    }
    $getColumnConfig = {
        $lookupKey = [string]$args[0]
        if ($oneOffColumns.ContainsKey($lookupKey)) { $oneOffColumns[$lookupKey] } elseif ($attributeMap.entries.Contains($lookupKey)) { $attributeMap.entries[$lookupKey].report }
    }

    if ($managerLevels -lt 0) { throw "Manager levels can't be negative ($managerLevels)." }
    $levels = if ($managerLevels -gt 0) { $managerLevels } elseif ($profileConfig.managerLevels) { [int]$profileConfig.managerLevels } else { 0 }

    if ($levels -gt 0) {
        # The cap lives only in reports.json: no number in code to drift from it
        $maximumLevels = [int]$reports.defaults.maxManagerLevels
        if ($maximumLevels -lt 1) {
            throw "reports.json has no defaults.maxManagerLevels, so a report can't show manager levels. Add it to the defaults block."
        }
        if ($levels -gt $maximumLevels) {
            throw "A report can show at most $maximumLevels manager levels (maxManagerLevels in reports.json defaults); $levels were asked for."
        }

        $levelKeys = @(for ($level = 1; $level -le $levels; $level++) {
                if ($level -eq 1) { 'manager' } elseif ($level -eq 2) { 'upperManager' } else { "manager$level" }
            })
        $isManagerColumn = { ([string](& $getColumnConfig $args[0]).source) -in @('calc:manager', 'calc:upperManager') }
        $keptKeys = @($columnKeys | Where-Object { -not (& $isManagerColumn $_) })
        # Everything before the first manager column is kept, so its index is the same in the kept list
        $insertAt = $keptKeys.Count
        for ($i = 0; $i -lt $columnKeys.Count; $i++) {
            if (& $isManagerColumn $columnKeys[$i]) { $insertAt = $i; break }
        }
        $columnKeys = @($keptKeys | Select-Object -First $insertAt) + $levelKeys + @($keptKeys | Select-Object -Skip $insertAt)
    }

    # --- Build the ordered column plan ---------------------------------------
    $columnPlan = @()
    $adProperties = New-Object System.Collections.Generic.List[string]
    $needsManagerIndex = $false

    foreach ($columnKey in $columnKeys) {
        $columnConfig = & $getColumnConfig $columnKey
        # Levels 3 and up have no entry in attributes.json; they're made here
        if (-not $columnConfig -and $columnKey -match '^manager(\d+)$') {
            $columnConfig = [PSCustomObject]@{ header = "Manager $($Matches[1])"; source = "calc:$columnKey" }
        }
        if (-not $columnConfig) {
            throw "Profile '$reportProfile' references column '$columnKey', which attributes.json doesn't define."
        }

        $source = [string]$columnConfig.source

        if ($source -like 'calc:*') {
            $calcName = $source.Substring(5)
            # manager3, manager4 ... work like manager
            $registryName = if ($calcName -match '^manager\d+$') { 'manager' } else { $calcName }

            if (-not $script:reportCalculations.ContainsKey($registryName)) {
                throw "Column '$columnKey' uses unknown calculation 'calc:$calcName'. Known calculations: $(($script:reportCalculations.Keys | Sort-Object) -join ', ')"
            }

            foreach ($dependency in $script:reportCalculations[$registryName]) {
                if ($adProperties -notcontains $dependency) { $adProperties.Add($dependency) }
            }

            if ($script:managerCalculations -contains $registryName) { $needsManagerIndex = $true }
        } else {
            if ($adProperties -notcontains $source) { $adProperties.Add($source) }
        }

        $columnPlan += @{
            key               = $columnKey
            header            = if ($columnConfig.header) { [string]$columnConfig.header } else { $columnKey }
            source            = $source
            format            = [string]$columnConfig.format
            isDate            = [bool]$columnConfig.isDate
            isNumber          = [bool]$columnConfig.isNumber
            align             = [string]$columnConfig.align
            replace           = $columnConfig.replace
            width             = $columnConfig.width
            conditionalFormat = $columnConfig.conditionalFormat
            # A multi-value attribute is joined into one cell
            join              = [bool]$columnConfig.join
        }
    }

    if ($columnPlan.Count -eq 0) { throw "Profile '$reportProfile' has no columns. Name some with -includeAttributes." }
    # Each header is a key in the row, so two columns with one header would overwrite each other
    $duplicateHeaders = @($columnPlan | Group-Object { $_.header } | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Name })
    if ($duplicateHeaders) { throw "Two columns share the header '$($duplicateHeaders -join "', '")'. Give one a different header, such as name(Header)." }

    # --- Company name -> code lookup -----------------------------------------
    $companyNameToCode = (Get-CompanyLookup -config $config).nameToCode

    # --- Manager overrides (people managed from outside this domain) ---------
    $managerOverrides = @{}
    if ($environment.managerOverrides) {
        foreach ($overrideProperty in $environment.managerOverrides.PSObject.Properties) {
            if ($overrideProperty.Name -like '_*') { continue }
            $managerOverrides[$overrideProperty.Name] = $overrideProperty.Value
        }
    }

    # --- Search scopes: where each site is searched, and who is kept or skipped -
    # A profile names scopes from environment.json (or raw OUs, full path with the site):
    #   only:    just those scopes' accounts (their OUs; their username patterns within the normal search)
    #   include: the site's normal search (searchOU) plus those scopes
    #   exclude: scopes skipped; without one, every scope. [] skips nothing
    # A scope named in only or include always wins over exclude: what a profile names, it gets.
    # Read directly, not through $getSetting, and with ',': an empty list must stay a list
    $readScopes = {
        param($key)
        if ($profileConfig.PSObject.Properties[$key]) { return , @($profileConfig.$key) }
        if ($defaults.PSObject.Properties[$key]) { return , @($defaults.$key) }
        return $null
    }
    $onlyScopes = & $readScopes 'only'
    $includeScopes = & $readScopes 'include'
    $excludeScopes = & $readScopes 'exclude'
    if ($onlyScopes -and $includeScopes) { throw "Profile '$reportProfile' sets both only and include. Use one: only replaces the normal search, include adds to it." }
    $namedScopes = @(@($onlyScopes) + @($includeScopes) | Where-Object { $_ })

    $baseOU = [string]$environment.baseOU
    $siteLookup = @{}
    $scopeLookup = @{}

    foreach ($siteCode in $sites) {
        $siteConfig = $environment.sites.$siteCode
        if (-not $siteConfig) { throw "Site '$siteCode' is not defined in environment.json." }

        $keepRules = Get-ScopeRules -config $config -site $siteCode -names $namedScopes
        # Every scope (or the profile's exclude), minus the ones it names
        $skipRules = Get-ScopeRules -config $config -site $siteCode -names $excludeScopes
        if ($namedScopes) {
            $skipRules = Get-ScopeRules -config $config -site $siteCode -names @($skipRules.names | Where-Object { $namedScopes -notcontains $_ })
        }

        # only: the scopes' OUs, plus the normal search when a username pattern has to be found in it
        $searchOUs = if ($onlyScopes) {
            @($keepRules.searchOUs) + @(if ($keepRules.userRegex) { $keepRules.normalSearch })
        } else {
            @($keepRules.normalSearch) + @($keepRules.searchOUs)
        }

        $siteLookup[$siteCode] = @{
            code      = $siteCode
            name      = [string]$siteConfig.name
            searchOU  = @($searchOUs | Where-Object { $_ } | Select-Object -Unique)
            worksheet = [string]$siteConfig.name
            table     = ($siteCode.ToUpper() + '_DATA')
        }
        $scopeLookup[$siteCode] = @{ keep = $keepRules; skip = $skipRules; onlyKept = [bool]$onlyScopes }
    }

    # --- Object types this profile reports on --------------------------------
    # Outer @() keeps a single result an array
    $objectTypes = @(@(& $getSetting 'objectTypes' @('user', 'contact')) | ForEach-Object { ([string]$_).ToLower() })

    # Row filters name column keys and run on the finished row, so they work on calculated columns too.
    # requireAny: at least one has a value. requireAll: every one does. enabledOnly: never drops contacts.
    $resolveFilterColumns = {
        param($settingName)

        $filterHeaders = @()
        foreach ($filterKey in @(& $getSetting $settingName @())) {
            $filterColumn = $columnPlan | Where-Object { $_.key -eq $filterKey } | Select-Object -First 1

            if (-not $filterColumn) {
                throw "Profile '$reportProfile' uses '$settingName' with column '$filterKey', which is not one of its own columns. Filters run on the finished row, so the column has to be in the profile's 'columns' list."
            }

            $filterHeaders += $filterColumn.header
        }
        return $filterHeaders
    }

    $requireAny = @(& $resolveFilterColumns 'requireAny')
    $requireAll = @(& $resolveFilterColumns 'requireAll')
    $enabledOnly = [bool](& $getSetting 'enabledOnly' $false)

    # The filter needs the attribute even when no column displays it.
    if ($enabledOnly -and $adProperties -notcontains 'enabled') { $adProperties.Add('enabled') }

    # Excel options merge (defaults, then profile), so a profile can change one key and keep the rest
    $excelSettings = @{}
    foreach ($optionSource in @($defaults.excel, $profileConfig.excel)) {
        if (-not $optionSource) { continue }
        foreach ($option in $optionSource.PSObject.Properties) {
            if ($option.Name -like '_*') { continue }
            $excelSettings[$option.Name] = $option.Value
        }
    }

    # --- Manager index: one query for every manager --------------------------
    # Each entry keeps that manager's own manager DN, so the upper manager needs no second lookup, and whether
    # they're enabled and visible in Exchange, so the org chart walk needs none either
    $managerIndex = @{}
    if ($needsManagerIndex) {
        $allManagers = Get-ADUser -SearchBase $baseOU -Filter 'DirectReports -like "*"' -Properties DisplayName, Manager, Enabled, msExchHideFromAddressLists -ErrorAction Stop | Select-Object -Property *

        foreach ($manager in $allManagers) {
            $managerIndex[$manager.DistinguishedName] = @{
                displayName = $manager.DisplayName
                managerDN   = $manager.Manager
                enabled     = [bool]$manager.Enabled
                hidden      = ($manager.msExchHideFromAddressLists -eq $true)
            }
        }
    }

    # sortBy names a column by its key or, failing that, its header; rows are sorted on the header.
    # A name that's neither passes through, and the script warns that it isn't a column
    $sortHeaders = @(foreach ($sortItem in @(@(& $getSetting 'sortBy' @()) | Where-Object { $_ })) {
            $sortColumn = @($columnPlan | Where-Object { $_.key -eq [string]$sortItem })[0]
            if ($sortColumn) { $sortColumn.header } else { [string]$sortItem }
        })

    # Extra columns on a named profile get their own file, so they never overwrite that profile's report
    $fileName = [string](& $getSetting 'fileName' '{site} Report.xlsx')
    if ($includeAttributes -and $reportProfile -ne [string]$reports.defaults.customProfile) {
        $fileName = [IO.Path]::GetFileNameWithoutExtension($fileName) + ' - Custom' + [IO.Path]::GetExtension($fileName)
    }

    # Contacts can't answer user-only properties, so they get their own list
    $contactProperties = @($adProperties | Where-Object { $script:userOnlyProperties -notcontains $_ })

    return @{
        profileName       = $reportProfile
        profileConfig     = $profileConfig
        excelOptions      = $excelSettings
        fileName          = $fileName
        outputPath        = [string](& $getSetting 'outputPath' '{Data}')
        readOnly          = [bool](& $getSetting 'readOnly' $false)
        # Outer @() keeps a single sort column an array; the script counts it
        sortBy            = $sortHeaders
        sortDescending    = [bool](& $getSetting 'sortDescending' $false)
        requireAny        = $requireAny
        requireAll        = $requireAll
        enabledOnly       = $enabledOnly
        objectTypes       = $objectTypes
        columns           = $columnPlan
        adProperties      = @($adProperties)
        contactProperties = $contactProperties
        companyNameToCode = $companyNameToCode
        managerOverrides  = $managerOverrides
        managers          = $managerIndex
        needsManagerIndex = $needsManagerIndex
        # Rows walk past Upper Manager only when a column asks for it
        managerLevels     = [Math]::Max(2, $levels)
        # What fills the levels after a chain ends: blank, repeat (the last manager again), or text as given
        managerChainEnd   = [string](& $getSetting 'managerChainEnd' 'blank')
        topLevelManager   = [string]$environment.reportRules.topLevelManager
        # A manager the report can't see counts as in the org chart only when the site says so;
        # missing means false
        assumeOutsideManagersEnabled = ($environment.reportRules.assumeOutsideManagersEnabled -eq $true)
        # Each manager's org chart answer, worked out once per run (keyed 'dn:{DN}' or 'name:{override name}')
        orgChartCache     = @{}
        sites             = $siteLookup
        scopes            = $scopeLookup
    }
}

#endregion [REPORTING - CONTEXT]

#region [REPORTING - DATA RETRIEVAL]

<#
.SYNOPSIS
    Queries one site and returns finished report rows.
.DESCRIPTION
    One AD query per object type and branch; excluded objects are dropped and the rest go
    through Get-ADReportRow. No AD calls happen after this.
.PARAMETER context
    The context from Get-ADReportContext.
.PARAMETER site
    The site code to query.
.EXAMPLE
    $rows = Get-ADReportData -context $reportContext -site 'HQ'
#>
function Get-ADReportData {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)][hashtable]$context,
        [Parameter(Mandatory)][string]$site
    )

    $siteInfo = $context.sites[$site]
    $siteScopes = $context.scopes[$site]

    # A List, because += rebuilds the whole array on every row
    $reportRows = New-Object System.Collections.Generic.List[object]

    # Overlapping branches in searchOU would otherwise list the same object twice
    $seenDNs = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($objectType in $context.objectTypes) {

        foreach ($searchBase in $siteInfo.searchOU) {

            # Plain copies made in the fetch's own pipeline: an object from a pinned DC is slow to read later
            $adObjects = switch ($objectType) {
                'user' {
                    Get-ADUser -SearchBase $searchBase -Filter * -Properties $context.adProperties -ErrorAction Stop | Select-Object -Property *
                }
                'contact' {
                    Get-ADObject -SearchBase $searchBase -LDAPFilter '(&(objectCategory=person)(objectClass=contact))' -Properties $context.contactProperties -ErrorAction Stop | Select-Object -Property *
                }
                default {
                    throw "Unsupported objectType '$objectType' in reports.json. Use 'user' and/or 'contact'."
                }
            }

            foreach ($adObject in $adObjects) {

                # HashSet.Add returns false for a DN already seen
                if (-not $seenDNs.Add([string]$adObject.DistinguishedName)) { continue }

                # A scope the profile names keeps its accounts; otherwise the skipped scopes drop theirs.
                # Account names first (contacts have none), then OUs
                $isKept = ($siteScopes.keep.userRegex -and $adObject.SamAccountName -and $adObject.SamAccountName -match $siteScopes.keep.userRegex) -or
                    ($siteScopes.keep.ouRegex -and $adObject.DistinguishedName -match $siteScopes.keep.ouRegex)
                if ($siteScopes.onlyKept -and -not $isKept) { continue }

                if (-not $isKept -and (($siteScopes.skip.userRegex -and $adObject.SamAccountName -and $adObject.SamAccountName -match $siteScopes.skip.userRegex) -or
                    ($siteScopes.skip.ouRegex -and $adObject.DistinguishedName -match $siteScopes.skip.ouRegex))) {
                    continue
                }

                # Disabled users, when the profile wants enabled only (contacts have no enabled state)
                if ($context.enabledOnly -and $objectType -eq 'user' -and $adObject.Enabled -ne $true) { continue }

                $row = Get-ADReportRow -adObject $adObject -context $context -objectType $objectType

                # Row filters on the finished row; a flag, because 'continue' here would only skip a header
                $keepRow = $true

                if ($context.requireAny.Count -gt 0) {
                    $keepRow = $false
                    foreach ($filterHeader in $context.requireAny) {
                        if (-not [string]::IsNullOrWhiteSpace([string]$row.$filterHeader)) {
                            $keepRow = $true
                            break
                        }
                    }
                }

                if ($keepRow -and $context.requireAll.Count -gt 0) {
                    foreach ($filterHeader in $context.requireAll) {
                        if ([string]::IsNullOrWhiteSpace([string]$row.$filterHeader)) {
                            $keepRow = $false
                            break
                        }
                    }
                }

                if (-not $keepRow) { continue }

                $reportRows.Add($row)
            }
        }
    }

    return $reportRows
}

#endregion [REPORTING - DATA RETRIEVAL]

#region [REPORTING - ROW BUILDER]

<#
.SYNOPSIS
    Private. Turns one AD object into one ordered report row.
.DESCRIPTION
    Raw attributes are read off the object; 'calc:' columns go to Get-ADReportCalculation.
    The manager chain is worked out once per row because three calculations need it.
.PARAMETER adObject
    The user or contact from AD.
.PARAMETER context
    The context from Get-ADReportContext.
.PARAMETER objectType
    'user' or 'contact'.
.EXAMPLE
    Get-ADReportRow -adObject $adObject -context $context -objectType 'user'
#>
function Get-ADReportRow {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]$adObject,
        [Parameter(Mandatory)][hashtable]$context,
        [Parameter(Mandatory)][string]$objectType
    )

    # --- Resolve manager / upper manager once for this row -------------------
    # A manager override in environment.json is about a person, so it applies wherever that person
    # appears in the chain (as the row or one level up). It's the only way to show managers outside
    # this domain; delete managerOverrides to turn it off.
    $managerInfo = @{
        managerName      = $null
        upperManagerName = $null
        chain            = @()
    }

    if ($context.needsManagerIndex) {

        $managerEntry = $null
        $upperManagerEntry = $null

        $rowOverride = $null
        if ($adObject.DisplayName) { $rowOverride = $context.managerOverrides[[string]$adObject.DisplayName] }

        if ($rowOverride -and $rowOverride.manager) {
            # An override is taken as given
            $managerInfo.managerName = [string]$rowOverride.manager
        } elseif ($adObject.Manager) {
            $managerEntry = $context.managers[$adObject.Manager]

            if ($managerEntry) {
                $managerInfo.managerName = $managerEntry.displayName
            } else {
                # Contact, outside the search base or in another domain: show the CN, not the DN
                $managerInfo.managerName = Get-NameFromDN $adObject.Manager
            }
        }

        if ($rowOverride -and $rowOverride.upperManager) {
            $managerInfo.upperManagerName = [string]$rowOverride.upperManager
        } else {
            # If the manager has an override, its manager is this row's upper manager
            $managerOverride = $null
            if ($managerInfo.managerName) {
                $managerOverride = $context.managerOverrides[[string]$managerInfo.managerName]
            }

            if ($managerOverride -and $managerOverride.manager) {
                $managerInfo.upperManagerName = [string]$managerOverride.manager
            } elseif ($managerEntry -and $managerEntry.managerDN) {
                $upperManagerEntry = $context.managers[$managerEntry.managerDN]

                if ($upperManagerEntry) {
                    $managerInfo.upperManagerName = $upperManagerEntry.displayName
                } else {
                    # The usual case for anyone whose chain leaves this domain
                    $managerInfo.upperManagerName = Get-NameFromDN $managerEntry.managerDN
                }
            }
        }

        # The top person manages themselves, so their direct reports' upper manager is them too
        if ($context.topLevelManager -and $managerInfo.managerName -eq $context.topLevelManager) {
            $managerInfo.upperManagerName = $context.topLevelManager
        }

        # --- Levels 3 and up (-managerLevels) ------------------------------------
        # The same walk: an override for the person one level down wins, then the index. It stops at the
        # top of the chain (the top-level manager, or anyone shown again: someone managing themselves or a
        # loop), and where the chain leaves the index (outside the managed branch), leaving the rest blank
        $chain = @($managerInfo.managerName, $managerInfo.upperManagerName)
        if ($context.managerLevels -gt 2 -and $managerInfo.upperManagerName) {
            $chainEntry = if ($upperManagerEntry -and $upperManagerEntry.displayName -eq $managerInfo.upperManagerName) { $upperManagerEntry } else { $null }

            for ($level = 3; $level -le $context.managerLevels; $level++) {
                $previousName = [string]$chain[-1]
                if ($context.topLevelManager -and $previousName -eq $context.topLevelManager) { break }

                $nextName = $null
                $nextEntry = $null
                $previousOverride = $context.managerOverrides[$previousName]

                if ($previousOverride -and $previousOverride.manager) {
                    $nextName = [string]$previousOverride.manager
                } elseif ($chainEntry -and $chainEntry.managerDN) {
                    $nextEntry = $context.managers[$chainEntry.managerDN]
                    $nextName = if ($nextEntry) { $nextEntry.displayName } else { Get-NameFromDN $chainEntry.managerDN }
                }

                if (-not $nextName -or $chain -contains $nextName) { break }
                $chain += $nextName
                $chainEntry = $nextEntry
            }

            # However the chain ended (the top, a loop, or leaving the branch), the levels after it show
            # managerChainEnd, so a blank never has to be guessed at. Levels 1 and 2 are never filled
            $chainEnd = $context.managerChainEnd
            if ($chainEnd -and $chainEnd -ne 'blank') {
                $fill = if ($chainEnd -eq 'repeat') { [string]$chain[-1] } else { $chainEnd }
                while ($chain.Count -lt $context.managerLevels) { $chain += $fill }
            }
        }
        $managerInfo.chain = $chain
    }

    $row = [ordered]@{}

    foreach ($column in $context.columns) {

        $value = if ($column.source -like 'calc:*') {
            Get-ADReportCalculation -name $column.source.Substring(5) -adObject $adObject -context $context -objectType $objectType -managerInfo $managerInfo
        } else {
            $adObject.$($column.source)
        }
        # Excel gets a GUID as text, the form Update-ADEmployee reads back
        if ($value -is [guid]) { $value = $value.ToString() }

        if ($column.join -and $null -ne $value) { $value = @($value) -join '; ' }

        # Optional regex rewrite (attributes.json report.replace, e.g. '+1 555 123 4567' -> '123.4567'); no match = unchanged
        if ($column.replace -and $value) {
            $replacePattern = [string]$column.replace.pattern
            if ($replacePattern) {
                $value = [string]$value -replace $replacePattern, ([string]$column.replace.with)
            }
        }

        # Excel needs a real date to sort and format; Hired (extensionAttribute5) is text in AD
        if ($column.isDate -and $value -is [long]) {
            # A Windows file time (pwdLastSet, lastLogonTimestamp): 0 and the largest value both mean never
            $value = if ($value -gt 0 -and $value -lt [long]::MaxValue) { [datetime]::FromFileTime($value) } else { $null }
        } elseif ($column.isDate -and $value -and $value -isnot [datetime]) {
            $parsedDate = [datetime]::MinValue
            if ([datetime]::TryParse([string]$value, [ref]$parsedDate)) { $value = $parsedDate.Date }
            # Unparseable values stay as they are
        }

        # A number column (attributes.json report.number): a plain whole number is written as one, so a sort can't
        # bring back Excel's "number stored as text" flag. Leading zeros, other text and over 15 digits (Excel's
        # precision) stay text, as written
        if ($column.isNumber -and $value -is [string] -and $value -match '^(0|[1-9]\d{0,14})$') { $value = [long]$value }

        $row[$column.header] = $value
    }

    return [PSCustomObject]$row
}

<#
.SYNOPSIS
    Private. Works out one named calculation for one AD object.
.DESCRIPTION
    One branch per entry in $script:reportCalculations.
.PARAMETER name
    The calculation's name, without 'calc:'.
.PARAMETER adObject
    The user or contact from AD.
.PARAMETER context
    The context from Get-ADReportContext.
.PARAMETER objectType
    'user' or 'contact'.
.PARAMETER managerInfo
    The row's resolved manager chain, from Get-ADReportRow.
.EXAMPLE
    Get-ADReportCalculation -name 'inOrgChart' -adObject $adObject -context $context -objectType 'user' -managerInfo $managerInfo
#>
function Get-ADReportCalculation {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)][string]$name,
        [Parameter(Mandatory)]$adObject,
        [Parameter(Mandatory)][hashtable]$context,
        [Parameter(Mandatory)][string]$objectType,
        [hashtable]$managerInfo = @{}
    )

    switch ($name) {

        'objectType' {
            return $(if ($objectType -eq 'user') {
                    'User'
                } else {
                    'Contact'
                })
        }

        'username' {
            # Contacts have no logon name
            return $(if ($objectType -eq 'user') {
                    $adObject.SamAccountName
                } else {
                    $null
                })
        }

        'companyCode' {
            $companyName = [string]$adObject.Company
            if (-not $companyName) { return $null }
            if ($context.companyNameToCode.ContainsKey($companyName)) {
                return $context.companyNameToCode[$companyName]
            }
            # Unmapped company: show the raw value so it's visible
            return $companyName
        }

        'manager' { return $managerInfo.managerName }

        'upperManager' { return $managerInfo.upperManagerName }

        # Manager 3, Manager 4 ... from the chain Get-ADReportRow walked
        { $_ -match '^manager\d+$' } {
            $level = [int]$name.Substring(7)
            $chain = @($managerInfo.chain)
            return $(if ($chain.Count -ge $level) { $chain[$level - 1] } else { $null })
        }

        'enabled' {
            # Contacts have no enabled state; report them as enabled
            return $(if ($objectType -eq 'user') {
                    [bool]$adObject.Enabled
                } else {
                    $true
                })
        }

        'exchHidden' {
            return $(if ($adObject.msExchHideFromAddressLists -eq $true) {
                    'HIDDEN'
                } else {
                    $null
                })
        }

        'inOrgChart' {
            # In the org chart only if the row and every manager up to topLevelManager are enabled and visible in
            # Exchange (contacts have no enabled state). A manager who isn't in the chart takes everyone
            # below them out. No manager at all, a loop, or a manager with no manager of their own who isn't the
            # top: not in the chart
            if ($objectType -eq 'user' -and $adObject.Enabled -ne $true) { return $false }
            if ($adObject.msExchHideFromAddressLists -eq $true) { return $false }

            $rowName = [string]$adObject.DisplayName
            if ($context.topLevelManager -and $rowName -eq $context.topLevelManager) { return $true }

            # The first step up: the row's override wins, then AD's manager. Steps are keyed by DN, or by name for
            # an override (it names a person, not an account)
            $rowOverride = if ($rowName) { $context.managerOverrides[$rowName] } else { $null }
            $step = if ($rowOverride -and $rowOverride.manager) { 'name:' + [string]$rowOverride.manager } elseif ($adObject.Manager) { 'dn:' + [string]$adObject.Manager } else { $null }
            if (-not $step) { return $false }

            # Bottom-up, but each manager's answer is kept for the run, so rows under the same manager reuse it
            $cache = $context.orgChartCache
            $visited = @()
            $inChart = $null
            while ($null -eq $inChart) {
                if ($cache.ContainsKey($step)) { $inChart = $cache[$step]; break }
                # Back to someone already passed: a loop never reaches the top
                if ($visited -contains $step) { $inChart = $false; break }
                $visited += $step

                # An override's person is taken as given (no account to check)
                $entry = $null
                if ($step.StartsWith('name:')) {
                    $name = $step.Substring(5)
                } else {
                    $entry = $context.managers[$step.Substring(3)]
                    $name = if ($entry) { [string]$entry.displayName } else { Get-NameFromDN $step.Substring(3) }
                }

                if ($entry -and (-not $entry.enabled -or $entry.hidden)) { $inChart = $false; break }
                if ($context.topLevelManager -and $name -eq $context.topLevelManager) { $inChart = $true; break }

                $override = $context.managerOverrides[[string]$name]
                if ($override -and $override.manager) {
                    $step = 'name:' + [string]$override.manager
                } elseif ($entry -and $entry.managerDN) {
                    $step = 'dn:' + [string]$entry.managerDN
                } elseif ($entry) {
                    # No manager of their own, and not the top
                    $inChart = $false
                } else {
                    # A manager the report can't see (outside baseOU, another domain, a contact): the site's setting
                    # decides, as searching other domains would slow the report badly
                    $inChart = $context.assumeOutsideManagersEnabled
                }
            }

            # Everyone passed on the way shares the answer
            foreach ($passed in $visited) { $cache[$passed] = $inChart }
            return $inChart
        }

        'ouPath' { return Get-OUPath -distinguishedName $adObject.DistinguishedName }

        default {
            throw "No implementation for calculation 'calc:$name'. Add a branch to Get-ADReportCalculation."
        }
    }
}

#endregion [REPORTING - ROW BUILDER]

#region [ACCOUNT CREATION]

# Shared by the update and conversion scripts, so both create accounts the same way.

<#
.SYNOPSIS
    Private. Checks a password against the domain policy and returns the reasons it fails.
.DESCRIPTION
    An empty result means it passes. Checks length and Windows complexity; history and minimum
    age don't apply to a new account. A custom password filter on the DCs can still reject it.
    The unmanaged copy of the plain text is zeroed afterwards; it never passes through a command, so
    PowerShell's module logging can't record it. The managed copy lasts until .NET clears it.
.PARAMETER password
    The password to check.
.PARAMETER policy
    The domain policy from Get-ADDefaultDomainPasswordPolicy, or $null to skip the checks.
.PARAMETER displayName
    The account's display name; its 3+ character parts may not appear in the password.
.PARAMETER samAccountName
    The logon name; it may not appear in the password.
.EXAMPLE
    $failures = Test-PasswordPolicy -password $securePassword -policy $policy -displayName 'Doe, John' -samAccountName 'doe1'
#>
function Test-PasswordPolicy {
    param(
        [Parameter(Mandatory)][System.Security.SecureString]$password,
        $policy,
        [string]$displayName,
        [string]$samAccountName
    )

    $failures = @()

    if ($password.Length -eq 0) { return @('A password is required.') }

    $minimumLength = if ($policy -and $policy.MinPasswordLength) { [int]$policy.MinPasswordLength } else { 0 }

    $complexityRequired = if ($policy) { [bool]$policy.ComplexityEnabled } else { $false }

    if ($minimumLength -gt 0 -and $password.Length -lt $minimumLength) {
        $failures += "Domain minimum is $minimumLength characters (yours is $($password.Length))."
    }

    if (-not $complexityRequired) { return $failures }

    $unmanagedString = [System.IntPtr]::Zero
    $plainPassword = $null

    try {
        $unmanagedString = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($password)
        $plainPassword = [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($unmanagedString)

        # Three of five character categories, per the Windows policy
        $categories = 0
        if ($plainPassword -cmatch '[A-Z]') {
            $categories++
        }
        if ($plainPassword -cmatch '[a-z]') {
            $categories++
        }
        if ($plainPassword -match '[0-9]') {
            $categories++
        }
        if ($plainPassword -match '[^a-zA-Z0-9]') {
            $categories++
        }

        if ($categories -lt 3) {
            $failures += "Must contain 3 of: uppercase, lowercase, digit, symbol (found $categories)."
        }

        # Must not contain the logon name, when that name is 3+ characters.
        if ($samAccountName -and $samAccountName.Length -ge 3 -and $plainPassword -match [regex]::Escape($samAccountName)) {
            $failures += "Must not contain the username '$samAccountName'."
        }

        # Must not contain any 3+ character piece of the display name, split as AD splits it
        foreach ($token in ($displayName -split '[,\.\-_#\s\t]+')) {
            if ($token.Length -ge 3 -and $plainPassword -match [regex]::Escape($token)) {
                $failures += "Must not contain '$token' from the display name."
            }
        }
    } finally {
        if ($unmanagedString -ne [System.IntPtr]::Zero) {
            [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($unmanagedString)
        }
        $plainPassword = $null
    }

    return $failures
}

<#
.SYNOPSIS
    Gets a password for a new account that meets the domain policy: typed, or generated.
.DESCRIPTION
    Because it's checked here, New-ADUser won't reject it, so the account is created in one call.
    With -generateProfile nothing is asked: a password is made by New-RandomPassword, checked the
    same way (it may happen to contain the username) and made again on a miss. Nothing is printed:
    the caller shows a generated password once the account exists, so a failed creation never shows
    one. It is never logged.
.PARAMETER prompt
    The question to show.
.PARAMETER policy
    The domain policy from Get-ADDefaultDomainPasswordPolicy, or $null to skip the checks.
.PARAMETER displayName
    The account's display name, for the complexity check.
.PARAMETER samAccountName
    The logon name, for the complexity check.
.PARAMETER tryCount
    How many failed attempts are allowed.
.PARAMETER generateProfile
    A password profile in toolkit.json (such as 'activeDirectory') to generate from instead of asking.
.PARAMETER reuseFor
    A name for a password shared by many accounts (an account type such as 'LTO', accounts.json
    accountTypes passwordPrompt 'batch'). The first call asks, once, with no confirmation; later calls
    with the same name return it without asking, after checking it against that account's own names.
    Kept in the module for the run only (each script reloads the module), never written anywhere.
.EXAMPLE
    $password = Read-ValidatedPassword -prompt "Password for 'doe1':" -policy $policy -displayName 'Doe, John' -samAccountName 'doe1'
.EXAMPLE
    $password = Read-ValidatedPassword -prompt "Password for 'doe1':" -policy $policy -displayName 'Doe, John' -samAccountName 'doe1' -generateProfile 'activeDirectory'
#>
function Read-ValidatedPassword {
    param(
        [Parameter(Mandatory)][string]$prompt,
        $policy,
        [string]$displayName,
        [string]$samAccountName,
        [int]$tryCount = 5,
        [string]$generateProfile,
        [string]$reuseFor
    )

    # A shared password typed earlier in this run: no prompt, but it must still suit this account's names
    if (-not $script:reusedPasswords) { $script:reusedPasswords = @{} }
    if ($reuseFor -and $script:reusedPasswords.ContainsKey($reuseFor)) {
        $reused = $script:reusedPasswords[$reuseFor]
        $failures = @(Test-PasswordPolicy -password $reused -policy $policy -displayName $displayName -samAccountName $samAccountName)
        if ($failures.Count) { throw "The $reuseFor password typed earlier in this run doesn't suit '$samAccountName': $($failures -join '; ')" }
        return $reused
    }

    for ($attempt = 1; $attempt -le $tryCount; $attempt++) {

        $plainPassword = $null
        if ($generateProfile) {
            $plainPassword = New-RandomPassword -profile $generateProfile
            # Built one character at a time: ConvertTo-SecureString is a command, and module logging (where it's turned on) would
            # write the plain text to the event log as its parameter
            $password = New-Object System.Security.SecureString
            foreach ($character in $plainPassword.ToCharArray()) { $password.AppendChar($character) }
            $password.MakeReadOnly()
        } else {
            Write-Console "`n$prompt" -kind prompt
            $password = Read-Host -AsSecureString
        }

        $failures = @(Test-PasswordPolicy -password $password -policy $policy -displayName $displayName -samAccountName $samAccountName)

        if ($failures.Count -eq 0) {
            if ($reuseFor) { $script:reusedPasswords[$reuseFor] = $password }
            return $password
        }

        # A generated miss is just made again; a typed one is explained
        if (-not $generateProfile) {
            foreach ($failure in $failures) { Write-Console "  ! $failure" -kind warning }
        }
    }

    if ($generateProfile) {
        throw "No generated password met the domain policy in $tryCount tries. Check password profile '$generateProfile' in toolkit.json against the domain minimum length ($(if ($policy) { $policy.MinPasswordLength } else { 'unknown' }))."
    }
    throw "No policy-compliant password after $tryCount attempts."
}

<#
.SYNOPSIS
    Fills {sn}, {givenName} and {token:N} placeholders in a name template.
.DESCRIPTION
    Used for logon names (accounts.json) and email prefixes (exchange.json). Values lose their accents
    ('Accouñt' -> account, 'Müller' -> muller; ß, æ, ø, œ and ł spelled out) and are lower-cased and
    stripped of anything AD or SMTP rejects; literal characters such as '.' stay. {n} is left
    for Resolve-NewUsername. {sn} is the primary surname word: suffixes and words with no letters are
    dropped and the last word left wins ('Allen Doe' -> doe, 'Doe Sr.' -> doe, 'Account 1' -> account).
    AD's own sn keeps the full surname.
.PARAMETER template
    The template, such as '{sn:7}{n}' or '{givenName:1}.{sn}'.
.PARAMETER surname
    The surname part of the name.
.PARAMETER givenName
    The given name.
.PARAMETER suffixes
    Suffixes to ignore when picking the surname word, such as 'Jr' and 'Sr'.
.EXAMPLE
    Expand-NameTemplate -template '{givenName:1}.{sn}' -surname 'Doe Sr.' -givenName 'John' -suffixes 'Jr', 'Sr'
#>
function Expand-NameTemplate {
    param(
        [Parameter(Mandatory)][string]$template,
        [string]$surname,
        [string]$givenName,
        [string[]]$suffixes = @()
    )

    $sanitize = {
        param($text)
        if (-not $text) { return '' }
        # An accent is dropped from its letter (ñ -> n), rather than the letter going with it
        return ((ConvertTo-PlainText -text ([string]$text)) -replace '[^a-z0-9]', '')
    }

    $primarySurname = $surname

    if ($surname) {
        $surnameWords = @($surname -split '\s+' | Where-Object { $_ })

        # Everything but letters removed first, so 'Sr.' matches 'Sr' and a word with no letters ('1') is dropped
        # like a suffix; \p{L} keeps accented letters. -notcontains ignores case
        $keptWords = @($surnameWords | Where-Object {
                $lettersOnly = $_ -replace '[^\p{L}]', ''
                $lettersOnly -and $suffixes -notcontains $lettersOnly
            })

        # A name made only of dropped words keeps its words
        if ($keptWords.Count -eq 0) { $keptWords = $surnameWords }
        if ($keptWords.Count -gt 0) { $primarySurname = $keptWords[-1] }
    }

    $result = $template

    $tokens = [ordered]@{
        'sn'        = (& $sanitize $primarySurname)
        'givenName' = (& $sanitize $givenName)
    }

    foreach ($tokenName in $tokens.Keys) {

        $tokenValue = $tokens[$tokenName]

        # {token:N}: the first N characters (looped, a template may use it twice)
        while ($result -match ('\{' + $tokenName + ':(\d+)\}')) {
            $length = [int]$Matches[1]
            $slice = if ($tokenValue.Length -ge $length) { $tokenValue.Substring(0, $length) } else { $tokenValue }
            $result = $result -replace ('\{' + $tokenName + ':' + $length + '\}'), $slice
        }

        $result = $result -replace ('\{' + $tokenName + '\}'), $tokenValue
    }

    return $result
}

<#
.SYNOPSIS
    Works out a new user's logon name and has the operator approve it.
.DESCRIPTION
    A name from the sheet is used without a prompt if AD will take it and it's free. If it's taken or
    unusable (characters other than a-z, 0-9, '.', '_' and '-', or more than 20 characters), a warning
    says why and the template's name is offered instead. Otherwise the template is expanded and
    offered (Enter accepts). A typed name is held to the same rules. Typing a name that already
    starts with the template's prefix (such as 'hq-lto-') doesn't get the prefix twice. An AD error
    during the lookup stops, rather than reading as 'free'.
.PARAMETER displayName
    The person's display name, shown at the prompt.
.PARAMETER template
    The username template, such as '{sn:7}{n}'.
.PARAMETER sheetUsername
    A username supplied in the sheet, if any.
.PARAMETER jobTitle
    Shown at the prompt so the operator can see why an account type's template was chosen.
.PARAMETER surname
    The surname part of the name.
.PARAMETER givenName
    The given name.
.PARAMETER suffixes
    Suffixes to ignore when picking the surname word.
.PARAMETER tryCount
    How many rejected answers are allowed.
.EXAMPLE
    $username = Resolve-NewUsername -displayName 'Doe, John' -template '{sn:7}{n}' -surname 'Doe' -givenName 'John'
#>
function Resolve-NewUsername {
    param(
        [Parameter(Mandatory)][string]$displayName,
        [Parameter(Mandatory)][string]$template,
        [string]$sheetUsername,
        [string]$jobTitle,
        [string]$surname,
        [string]$givenName,
        [string[]]$suffixes = @(),
        [int]$tryCount = 5
    )

    $isTaken = {
        param($candidate)
        # Get-ADObject and domain-wide: a group or computer holding the name collides too. No match is no
        # result, not an error, so any error (a DC down) is real and must not read as 'free'
        return [bool](Get-ADObject -LDAPFilter "(sAMAccountName=$candidate)" -ErrorAction Stop)
    }

    # Why AD would refuse a logon name, or nothing. Checked before the lookup, so the filter only ever
    # sees these characters ('*' would match every account)
    $whyUnusable = {
        param($candidate)
        if ($candidate -notmatch '^[a-z0-9._-]+$') { return "'$candidate' contains characters AD will not accept in a logon name" }
        if ($candidate.Length -gt 20) { return "'$candidate' is $($candidate.Length) characters; a logon name is at most 20" }
    }

    $prefix = ''

    $sheetName = if ($sheetUsername) { $sheetUsername.Trim().ToLower() } else { '' }
    if ($sheetName) {
        $problem = & $whyUnusable $sheetName
        if (-not $problem -and (& $isTaken $sheetName)) { $problem = "'$sheetName' is already taken" }

        if ($problem) {
            # Asked at the prompt instead, with the template's name as the suggestion
            Write-Console "Username from the sheet: $problem." -kind warning
        } else {
            Write-Console "Username '$sheetName' (from sheet)" -kind detail
            return $sheetName
        }
    }

    # The prefix is the literal text before the first token, so it can't drift from the template
    if ($template -match '^([^{]+)') { $prefix = $Matches[1] }

    $suggestion = Expand-NameTemplate -template $template -surname $surname -givenName $givenName -suffixes $suffixes

    if ($suggestion -match '\{n\}') {
        $resolved = $null
        for ($counter = 1; $counter -le 99; $counter++) {
            $attempt = $suggestion -replace '\{n\}', $counter
            # An unusable name isn't looked up: it's offered, and the prompt says why it won't do
            if ((& $whyUnusable $attempt) -or -not (& $isTaken $attempt)) {
                $resolved = $attempt
                break
            }
        }
        $suggestion = if ($resolved) { $resolved } else { $suggestion -replace '\{n\}', '1' }
    }

    for ($attempt = 1; $attempt -le $tryCount; $attempt++) {

        Write-Console "`nUsername for '$displayName'" -kind prompt -noNewline
        if ($jobTitle) { Write-Console "  [$jobTitle]" -kind detail -noNewline }
        Write-Console "`n  Suggested: " -noNewline
        Write-Console $suggestion -kind prompt
        Write-Console "  Press Enter to accept, or type a replacement:" -kind detail

        $typed = (Read-Host).Trim()
        $username = if ($typed) { $typed.ToLower() } else { $suggestion }

        if ($prefix -and $typed -and -not $username.StartsWith($prefix, [System.StringComparison]::OrdinalIgnoreCase)) {
            $username = $prefix + $username
            Write-Console "  Scheme prefix applied: $username" -kind detail
        }

        if (-not $username) {
            Write-Console "A username is required." -kind warning
            continue
        }
        $problem = & $whyUnusable $username
        if ($problem) {
            Write-Console "$problem." -kind warning
            continue
        }
        if (& $isTaken $username) {
            Write-Console "'$username' is already taken." -kind warning
            continue
        }

        return $username
    }

    Write-Console "No usable username after $tryCount attempts." -kind warning
    return $null
}

<#
.SYNOPSIS
    Works out a new account's AD flags: the account type's options over the newAccount defaults.
.DESCRIPTION
    Also guards a conflict AD refuses outright: ChangePasswordAtLogon can't be combined with
    CannotChangePassword or PasswordNeverExpires.
.PARAMETER accountsConfig
    The accounts.json config.
.PARAMETER accountType
    The matched accountTypes entry, or $null.
.PARAMETER displayName
    The account's display name, for the warning when the guard steps in.
.EXAMPLE
    $flags = Resolve-NewAccountFlags -accountsConfig $accountsConfig -accountType $accountType -displayName 'Doe, John'
#>
function Resolve-NewAccountFlags {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]$accountsConfig,
        $accountType,
        [string]$displayName
    )

    $accountFlags = @{
        enabled               = [bool]$accountsConfig.newAccount.enabled
        changePasswordAtLogon = [bool]$accountsConfig.newAccount.changePasswordAtLogon
        passwordNeverExpires  = [bool]$accountsConfig.newAccount.passwordNeverExpires
        cannotChangePassword  = [bool]$accountsConfig.newAccount.cannotChangePassword
    }

    if ($accountType -and $accountType.options) {
        foreach ($option in $accountType.options.PSObject.Properties) {
            if ($option.Name -like '_*') { continue }
            if (-not $accountFlags.ContainsKey($option.Name)) {
                Write-Console "accountTypes option '$($option.Name)' is not one this toolkit understands - ignored." -kind warning
                continue
            }
            $accountFlags[$option.Name] = [bool]$option.Value
        }
    }

    if ($accountFlags.changePasswordAtLogon -and
        ($accountFlags.cannotChangePassword -or $accountFlags.passwordNeverExpires)) {

        $who = if ($displayName) { "'$displayName': " } else { '' }
        Write-Console "${who}changePasswordAtLogon cannot combine with cannotChangePassword or passwordNeverExpires. Turning it off for this account." -kind warning
        $accountFlags.changePasswordAtLogon = $false
    }

    return $accountFlags
}

<#
.SYNOPSIS
    Works out everything a new user needs before it's created: username, password and AD flags.
.DESCRIPTION
    Shared by Update-ADEmployee and Convert-ADAccount so the two can't drift. The first
    accounts.json accountTypes entry whose whenJobTitle matches the job title picks the username
    template, the password mode and the flags; with no match, username.default and the run's mode
    apply. The username is agreed at the prompt (Resolve-NewUsername). With no username agreed, it
    returns at once with only the account type filled in: no password is asked, and the caller
    decides what that means (Update skips the row, Convert stops).
    The password: an account type with its own passwordPrompt 'batch' asks once per run for every
    account of that type; otherwise a whole-run batchPassword is used when the caller has one;
    otherwise it's typed, or generated when the mode is 'generate'. It is never printed here: the
    caller shows a generated one once the account exists.
.PARAMETER accountsConfig
    The accounts.json config.
.PARAMETER displayName
    The person's display name, shown at the prompts.
.PARAMETER jobTitle
    The job title, matched against accountTypes whenJobTitle.
.PARAMETER surname
    The surname, for the username template.
.PARAMETER givenName
    The given name, for the username template.
.PARAMETER sheetUsername
    A username supplied in the sheet, if any (Update-ADEmployee).
.PARAMETER passwordMode
    The run's mode from newAccount.passwordPrompt: generate, perUser or batch. An account type's own
    passwordPrompt overrides it.
.PARAMETER passwordProfileName
    The toolkit.json password profile used when the mode is 'generate'.
.PARAMETER passwordPolicy
    The domain policy from Get-ADDefaultDomainPasswordPolicy, or $null to skip the checks.
.PARAMETER batchPassword
    One password for every account in this run (Update-ADEmployee's batch mode), or $null.
.PARAMETER skipPassword
    Asks for (or makes) no password: pass $WhatIfPreference, since a trial run creates nothing.
.EXAMPLE
    $plan = Resolve-NewUserPlan -accountsConfig $accountsConfig -displayName 'Doe, John' -jobTitle 'Operator' -surname 'Doe' -givenName 'John' -passwordMode 'perUser' -passwordProfileName 'activeDirectory' -passwordPolicy $policy
#>
function Resolve-NewUserPlan {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]$accountsConfig,
        [Parameter(Mandatory)][string]$displayName,
        [string]$jobTitle,
        [string]$surname,
        [string]$givenName,
        [string]$sheetUsername,
        [string]$passwordMode,
        [string]$passwordProfileName,
        $passwordPolicy,
        [System.Security.SecureString]$batchPassword,
        [switch]$skipPassword
    )

    # One job-title match drives the username template, the password mode and the AD flags
    $accountType = @(@($accountsConfig.accountTypes) | Where-Object {
            $_.whenJobTitle -and $jobTitle -match $_.whenJobTitle
        })[0]

    # The type's own mode wins; its batch is one password typed at its first account this run
    $typeMode = if ($accountType -and $accountType.passwordPrompt) { [string]$accountType.passwordPrompt } else { $passwordMode }
    $typeName = if ($accountType -and $accountType.name) { [string]$accountType.name } elseif ($accountType) { [string]$accountType.whenJobTitle } else { '' }

    $plan = [PSCustomObject]@{
        username       = $null
        password       = $null
        flags          = $null
        accountType    = $accountType
        typeName       = $typeName
        typeMode       = $typeMode
        sharedPassword = [bool]($typeMode -eq 'batch' -and $accountType -and $accountType.passwordPrompt)
    }

    $usernameTemplate = if ($accountType -and $accountType.usernameTemplate) { [string]$accountType.usernameTemplate } else { [string]$accountsConfig.username.default }

    # sn is the full surname for AD; the template shortens it for the logon name only
    $plan.username = Resolve-NewUsername `
        -displayName $displayName `
        -template $usernameTemplate `
        -sheetUsername $sheetUsername `
        -jobTitle $jobTitle `
        -surname $surname `
        -givenName $givenName `
        -suffixes @($accountsConfig.name.suffixes | Where-Object { $_ })

    # No username agreed: the caller decides, so nothing more is asked
    if (-not $plan.username) { return $plan }

    if (-not $skipPassword) {
        $plan.password = if ($plan.sharedPassword) {
            Read-ValidatedPassword `
                -prompt "Password for every $typeName account in this run:" `
                -policy $passwordPolicy `
                -displayName $displayName `
                -samAccountName $plan.username `
                -reuseFor $typeName
        } elseif ($batchPassword) {
            $batchPassword
        } else {
            Read-ValidatedPassword `
                -prompt "Password for '$($plan.username)':" `
                -policy $passwordPolicy `
                -displayName $displayName `
                -samAccountName $plan.username `
                -generateProfile $(if ($typeMode -eq 'generate') { $passwordProfileName } else { '' })
        }
    }

    $plan.flags = Resolve-NewAccountFlags -accountsConfig $accountsConfig -accountType $accountType -displayName $displayName

    return $plan
}

#endregion [ACCOUNT CREATION]
