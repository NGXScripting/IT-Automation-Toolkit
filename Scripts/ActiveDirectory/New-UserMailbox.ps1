<#PSScriptInfo
.AUTHOR NGX Scripting
.CONTACT https://github.com/NGXScripting
#>

<#
.SYNOPSIS
    Gives an existing Active Directory user an Exchange mailbox with its standard addresses: SMTP,
    and X400 when createX400 is on.

.DESCRIPTION
    Connects to Exchange first, so a server or permissions problem shows before any names are
    typed. Then type one username or several ('doe3, mann4, smith5'). There's no confirmation
    step: the only prompt is for a name whose numbered SMTP addresses are all taken. Server, database,
    domain and address templates come from exchange.json, per site; the site comes from the
    account's company. A site with no block there has no Exchange server, and the script won't
    guess one. Each new mailbox ends up with exactly its standard addresses (SMTP, plus X400 when
    createX400 is true); the address policy is switched off first. createX400 is one setting for the
    whole toolkit, at the top of exchange.json; missing means false, and then x400Template isn't
    needed.

    This script makes NEW mailboxes. An account that already has a mailbox and an X400 address
    is skipped; with createX400 true, one whose mailbox has no X400 gets only the X400 added (with
    it false, any existing mailbox is skipped). Any other existing recipient is skipped. Every
    address is checked free before anything changes (an X400 collision puts the number on the
    surname: S=Doe2), and if a step fails after Enable-Mailbox the new mailbox is disabled again.

.PARAMETER username
    One or more logon names. Omit to be prompted (comma-separated works). Supplied names are
    processed and the script exits instead of returning to the prompt. One value may hold several
    names ('doe3,mann4'), as at the prompt, so powershell.exe -File can pass a list.

.PARAMETER site
    Site code whose exchange.json block to use, instead of the one the account's company gives.
    Only needed when the company is missing or not in environment.json.

.PARAMETER domainController
    Use this domain controller for AD and Exchange instead of finding one. Update-ADEmployee
    -createMailbox passes its own, so the accounts it just created are found at once.

.PARAMETER quiet
    No banner (it clears the screen), no Summary header and no closing key press. For a run
    started by another script in the same window: Update-ADEmployee -createMailbox uses it.

.EXAMPLE
    .\New-UserMailbox.ps1
    Prompts; EXIT or CA finishes.

.EXAMPLE
    .\New-UserMailbox.ps1 -username doe3, mann4, smith5

.EXAMPLE
    .\New-UserMailbox.ps1 -username brtest1 -site BR

.EXAMPLE
    .\New-UserMailbox.ps1 -username doe3 -WhatIf
    Connects and works out the addresses, but creates nothing. The run record is written with
    whatIf true and '(WhatIf)' in its name.
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [string[]]$username,

    [string]$site,

    [string]$domainController,

    [switch]$quiet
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
    Asks for one or more usernames on one line; returns $null when the operator is finished.
.DESCRIPTION
    Commas, semicolons and spaces all separate, so a list pasted from a ticket works. Empty
    entries (a trailing comma) are dropped.
.PARAMETER prompt
    The question to show.
.PARAMETER showHint
    Also show how to enter several names and how to finish. Only the first prompt needs it.
.PARAMETER tryCount
    How many empty answers are allowed.
.EXAMPLE
    $typedNames = Read-UsernameList -prompt 'Username(s) to give a mailbox:' -showHint
#>
function Read-UsernameList {
    param(
        [Parameter(Mandatory)][string]$prompt,
        [switch]$showHint,
        [int]$tryCount = 3
    )

    for ($attempt = 1; $attempt -le $tryCount; $attempt++) {

        Write-Console "`n$prompt" -kind prompt
        if ($showHint) { Write-Console "  Several at once is fine: doe3, mann4, smith5      (EXIT or CA to finish)" -kind detail }

        $typed = (Read-Host).Trim()

        if (-not $typed) { continue }
        if ($typed -match '^(exit|quit|cancel|ca)$') { return $null }

        $names = @($typed -split '[,;\s]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })

        if ($names.Count -gt 0) { return $names }

        Write-Console "No usernames found in that." -kind warning
    }

    throw "No usernames entered after $tryCount attempts."
}

<#
.SYNOPSIS
    Works out which mail environment an account belongs to, and returns its settings.
.DESCRIPTION
    In order: -site if given; else the account's company (name -> code -> site); else the only
    site in exchange.json, with a warning. Returns $null when none applies rather than guessing a
    server. The result is exchange.json's defaults with the site's block on top.
.PARAMETER exchangeConfig
    The exchange.json config.
.PARAMETER config
    Hashtable from Get-ToolkitConfig with an 'environment' key.
.PARAMETER companyName
    The company name AD holds for the account.
.PARAMETER nameToCode
    Company name -> code, from Get-CompanyLookup.
.PARAMETER siteOverride
    The -site value, if given.
.EXAMPLE
    $setting = Resolve-MailboxSetting -exchangeConfig $exchangeConfig -config $config -companyName $user.Company -nameToCode $companies.nameToCode
#>
function Resolve-MailboxSetting {
    param(
        [Parameter(Mandatory)]$exchangeConfig,
        [Parameter(Mandatory)][hashtable]$config,
        [string]$companyName,
        [hashtable]$nameToCode,
        [string]$siteOverride
    )

    $environment = $config['environment']

    $configuredSites = @(
        $exchangeConfig.sites.PSObject.Properties |
        Where-Object { $_.Name -notlike '_*' } |
        ForEach-Object { $_.Name }
    )

    $siteCode = $null

    if ($siteOverride) {
        $trimmedOverride = $siteOverride.Trim().ToUpper()
        if ($configuredSites -notcontains $trimmedOverride) {
            throw "Site '$trimmedOverride' has no block in exchange.json. Configured: $($configuredSites -join ', ')."
        }
        $siteCode = $trimmedOverride
    } elseif ($companyName -and $nameToCode -and $nameToCode.ContainsKey($companyName)) {

        $companyCode = $nameToCode[$companyName]

        # Test the property list: PSCustomObject has no ContainsKey, and Strict Mode throws on a missing property
        if ($environment.companies.PSObject.Properties.Name -contains $companyCode) {
            $candidateSite = [string]$environment.companies.$companyCode.site
            if ($candidateSite -and $configuredSites -contains $candidateSite) { $siteCode = $candidateSite }
        }
    }

    if (-not $siteCode -and $configuredSites.Count -eq 1) {
        $siteCode = $configuredSites[0]
        Write-Console "No site could be resolved from company '$companyName', so the only configured site ('$siteCode') is being used." -kind warning
    }

    if (-not $siteCode) { return $null }

    $setting = [ordered]@{}
    foreach ($source in @($exchangeConfig.defaults, $exchangeConfig.sites.$siteCode)) {
        if (-not $source) { continue }
        foreach ($property in $source.PSObject.Properties) {
            if ($property.Name -like '_*') { continue }
            $setting[$property.Name] = $property.Value
        }
    }
    $setting['site'] = $siteCode
    # One toggle for the whole toolkit, read from the top level only: a site block can't change it.
    # Missing (or anything but true) is false: no X400 unless the config asks for one
    $setting['createX400'] = $exchangeConfig.createX400 -eq $true

    foreach ($required in @('connectionUri', 'mailboxDatabase', 'smtpDomain', 'smtpTemplate') + @(if ($setting['createX400']) { 'x400Template' })) {
        if (-not $setting[$required]) {
            throw "exchange.json is missing '$required' for site '$siteCode' (and it has no default)."
        }
    }

    return [PSCustomObject]$setting
}

<#
.SYNOPSIS
    Finds a free SMTP address, and a free X400 when createX400 is true, for an account, asking the
    operator only if every SMTP candidate is taken.
.DESCRIPTION
    SMTP: tries the template result, then the same with 2, 3 ... appended ('j.doe', 'j.doe2').
    When all are taken it asks for a local part, and returns $null if none is given.
    X400: the number goes on the surname ('S=Doe2'), found separately from the SMTP number. Names
    lose their accents, keep their capitals, and are cut to X.400's 16 (G) and 40 (S) characters,
    the number included. Throws if every X400 candidate is taken. Returns an object with smtp and x400
    (x400 empty when createX400 is false: none is looked for).
.PARAMETER user
    The AD user (needs GivenName, Surname and DisplayName).
.PARAMETER setting
    The site's settings from Resolve-MailboxSetting.
.PARAMETER suffixes
    Name suffixes to ignore when building the address.
.PARAMETER x400Only
    Find only the X400 (smtp comes back empty), for a mailbox that has no X400 yet.
.PARAMETER tryCount
    How many typed addresses may be refused.
.EXAMPLE
    $addresses = Resolve-MailboxAddress -user $user -setting $setting -suffixes $nameSuffixes
#>
function Resolve-MailboxAddress {
    param(
        [Parameter(Mandatory)]$user,
        [Parameter(Mandatory)]$setting,
        [string[]]$suffixes = @(),
        [switch]$x400Only,
        [int]$tryCount = 3
    )

    # Two checks: the address filter, and the address as an identity (catches it held as an alias).
    # A quote is doubled inside the filter, so an X400 holding O'Brien can't break its quoting
    $isTaken = {
        param($address)

        $filterAddress = $address -replace "'", "''"
        $byFilter = @(Get-Recipient -Filter "EmailAddresses -eq '$filterAddress'" -ErrorAction SilentlyContinue)
        $byIdentity = @(Get-Recipient -Identity $address -ErrorAction SilentlyContinue)

        return [bool]($byFilter.Count -or $byIdentity.Count)
    }

    $domain = [string]$setting.smtpDomain
    $attempts = if ($setting.collisionAttempts) { [int]$setting.collisionAttempts } else { 5 }

    # createX400 false: no X400 is looked for, and the surname needn't suit one
    $x400Address = ''
    if ($setting.createX400) {
        # X400 first: the number goes on the surname ('S=Doe2'). Capitals stay, so Expand-PathToken, not
        # Expand-NameTemplate. X.400 has no accents and Exchange refuses a G over 16 or an S over 40 characters,
        # so accents are dropped, characters outside X.400's set go, and the surname is cut to leave
        # room for its number. AD's own names keep the accent
        $x400Text = { param($text) ((ConvertTo-PlainText -text ([string]$text) -keepCase) -replace "[^A-Za-z0-9 '()+,\-./:=?]", '').Trim() }
        $x400Given = & $x400Text $user.GivenName
        if ($x400Given.Length -gt 16) { $x400Given = $x400Given.Substring(0, 16).TrimEnd() }
        $x400Base = & $x400Text $user.Surname
        if (-not $x400Base) { throw "The surname '$($user.Surname)' has no letters an X400 address can hold." }

        $x400Address = $null
        for ($i = 1; $i -le $attempts; $i++) {
            $number = if ($i -eq 1) { '' } else { [string]$i }
            $x400Surname = $x400Base.Substring(0, [Math]::Min($x400Base.Length, 40 - $number.Length)).TrimEnd() + $number
            $candidate = Expand-PathToken -text ([string]$setting.x400Template) -tokens @{
                sn        = $x400Surname
                givenName = $x400Given
            }

            if (-not (& $isTaken $candidate)) {
                $x400Address = $candidate
                break
            }
        }
        if (-not $x400Address) {
            throw "Every X400 address from S=$x400Base through S=$x400Base$attempts is already in use."
        }
    }

    if ($x400Only) { return [PSCustomObject]@{ smtp = ''; x400 = $x400Address } }

    $prefix = Expand-NameTemplate -template ([string]$setting.smtpTemplate) `
        -surname ([string]$user.Surname) -givenName ([string]$user.GivenName) -suffixes $suffixes

    if (-not $prefix) {
        throw "The smtpTemplate '$($setting.smtpTemplate)' produced an empty prefix for '$($user.DisplayName)'."
    }

    for ($i = 1; $i -le $attempts; $i++) {

        $candidate = if ($i -eq 1) { "$prefix@$domain" } else { "$prefix$i@$domain" }

        if (-not (& $isTaken $candidate)) { return [PSCustomObject]@{ smtp = $candidate; x400 = $x400Address } }
    }

    # Everything the template can make is taken: ask rather than skip
    Write-Console "Every address from '$prefix@$domain' through '$prefix$attempts@$domain' is already in use." -kind warning

    for ($attempt = 1; $attempt -le $tryCount; $attempt++) {

        Write-Console "  Type a local part to use instead, without '@$domain', or press Enter to skip:" -kind prompt
        $typed = (Read-Host).Trim()

        if (-not $typed) { return $null }

        # The same characters the template allows, so a typed address can't break the rules; an accent is
        # dropped from its letter (ñ -> n) rather than the letter going with it
        $manual = ((ConvertTo-PlainText -text $typed) -replace '[^a-z0-9._-]', '')

        if (-not $manual) {
            Write-Console "'$typed' leaves nothing usable once the characters SMTP rejects are removed." -kind warning
            continue
        }

        $candidate = "$manual@$domain"

        if (& $isTaken $candidate) {
            Write-Console "'$candidate' is already in use as well." -kind warning
            continue
        }

        return [PSCustomObject]@{ smtp = $candidate; x400 = $x400Address }
    }

    Write-Console "No usable address after $tryCount attempts." -kind warning
    return $null
}

<#
.SYNOPSIS
    Builds one account entry for the run record. Every username asked about gets exactly one.
.PARAMETER logonName
    The username asked about. Not called -username, which is the script's own parameter.
.PARAMETER outcome
    created, x400Added, skipped, failed or notFound. A fixed list, so a typo fails here.
.PARAMETER displayName
    The account's display name.
.PARAMETER site
    The site whose mail settings were used.
.PARAMETER smtp
    The primary SMTP address.
.PARAMETER x400
    The X400 address set by this run.
.PARAMETER database
    The mailbox database.
.PARAMETER detail
    Why, for skipped, failed and notFound entries.
.PARAMETER errorDetail
    The Get-ErrorDetail record, for failures.
.EXAMPLE
    $userRecord += New-MailboxEntry -logonName 'doe3' -outcome 'notFound' -detail 'no account with that logon name'
#>
function New-MailboxEntry {
    param(
        # AllowEmptyString: this is called from catch blocks, which must never fail on binding
        [Parameter(Mandatory)][AllowEmptyString()][string]$logonName,

        [Parameter(Mandatory)]
        [ValidateSet('created', 'x400Added', 'skipped', 'failed', 'notFound')]
        [string]$outcome,

        [string]$displayName = '',
        [string]$site = '',
        [string]$smtp = '',
        [string]$x400 = '',
        [string]$database = '',
        [string]$detail = '',

        # Not $error: that's PowerShell's automatic error collection
        $errorDetail = $null
    )

    return [PSCustomObject]@{
        username    = $logonName
        displayName = $displayName
        outcome     = $outcome
        site        = $site
        smtp        = $smtp
        x400        = $x400
        database    = $database
        detail      = $detail
        error       = $errorDetail
    }
}

#endregion [FUNCTIONS]

#region [MAIN]

# Modules throw; only this block decides what to print and which exit code to return.
$exitCode = 0

# -Verbose on this script doesn't reach module functions, so it's forwarded to Write-ErrorReport.
$verboseRequested = ($VerbosePreference -ne 'SilentlyContinue')

# Site -> session, opened at the start and closed in finally. Only one session's commands can be
# imported at a time (they share names), hence the separate import trackers.
$sessions = @{}
$importedSite = $null
$importedModule = $null
$promptCount = 0

# Set before the try, so catch and finally can tell whether a record exists yet
$runRecord = $null
$recordPath = $null
$recordWarned = $false

# Brings the run record up to date and writes it: at the start, after every account, and in finally.
# Dot-sourced ('. $saveRecord'), so it reads and sets this script's own variables. A failed write is
# not fatal (Exchange may already have changed) but exits 1 so the missing record shows; warned once.
$saveRecord = {
    if (-not $runRecord) { return }

    $runRecord.counts.requested = $requestedCount
    $runRecord.counts.created = $createdCount
    $runRecord.counts.x400Added = $x400AddedCount
    $runRecord.counts.skipped = $skippedCount
    $runRecord.counts.failed = $failedCount

    # The sites the accounts belonged to; the connected ones until there are accounts
    $accountSites = @($userRecord | ForEach-Object { $_.site } | Where-Object { $_ } | Select-Object -Unique)
    # @(): an 'if' expression would unroll a one-site list into a bare string
    $runRecord.sites = @(if ($accountSites) { $accountSites } else { $startSites })

    $runRecord.inputs.usernames = @($userRecord | ForEach-Object { $_.username })
    $runRecord.items = $userRecord
    $runRecord.warnings = $runWarnings

    try {
        Export-JsonRecord -record $runRecord -path $recordPath | Out-Null
    } catch {
        $exitCode = 1
        if (-not $recordWarned) {
            Write-Console "Could not write the run record to '$recordPath': $($_.Exception.Message)" -kind warning
            $recordWarned = $true
        }
    }
}

# Opens a site's session (once) and imports its commands. Dot-sourced ('. $connectSite $setting'),
# not a function, so the import and the trackers land in the script's own scope.
# Implicit remoting (Import-PSSession), not Invoke-Command: Exchange's endpoint runs in no-language
# mode and rejects script blocks. -CommandName keeps the import fast.
$connectSite = {
    param($siteSetting)

    if (-not $sessions.ContainsKey($siteSetting.site)) {
        Write-Console "Connecting to $($siteSetting.connectionUri)" -kind detail
        $sessions[$siteSetting.site] = New-PSSession -ConfigurationName Microsoft.Exchange `
            -ConnectionUri $siteSetting.connectionUri -Authentication $siteSetting.authentication -ErrorAction Stop
    }

    if ($importedSite -ne $siteSetting.site) {

        if ($importedModule) {
            Remove-Module -ModuleInfo $importedModule -Force -ErrorAction SilentlyContinue -WhatIf:$false
            $importedModule = $null
        }

        # Import-PSSession defines each proxy with Set-Item, which obeys a session-wide -WhatIf (VS Code's
        # Run, or powershell -File ... -WhatIf): it would skip them all and import nothing. Off for the
        # import only; the changes themselves are still checked with ShouldProcess
        $sessionWhatIf = $global:WhatIfPreference
        $global:WhatIfPreference = $false

        try {
            $importedModule = Import-PSSession -Session $sessions[$siteSetting.site] `
                -CommandName ($exchangeCommands + $undoCommand) `
                -DisableNameChecking -AllowClobber -ErrorAction Stop
        } catch {
            # PowerShell's own wording ('The attribute cannot be added because variable to ...') names a
            # variable but not where it lives; say which, whether this window holds it, and how to clear it
            $isVariableClash = $_.Exception -is [System.Management.Automation.ValidationMetadataException] -and
                $_.Exception.Message -match 'variable (\S+) with value'
            if (-not $isVariableClash) { throw }

            $clashName = $Matches[1]
            $leftover = Get-Variable -Name $clashName -Scope Global -ErrorAction SilentlyContinue
            $found = if ($leftover) {
                "This PowerShell window holds a variable `$$clashName (value '$($leftover.Value)')"
            } else {
                "A variable `$$clashName (value '') is in scope"
            }

            throw [System.Exception]::new("Import-PSSession could not load the Exchange commands. $found with a validation rule that the import conflicts with. Variables like this are left behind when scripts run in a shared session (the ISE's and VS Code's Run). Run New-UserMailbox in a new PowerShell window, or clear it first with: Remove-Variable $clashName -Scope Global", $_.Exception)
        } finally {
            $global:WhatIfPreference = $sessionWhatIf
        }

        # Import-PSSession silently skips commands the account's RBAC roles don't allow, so
        # check what this import actually brought in
        $importedCommands = @((Get-Command -Module $importedModule.Name -ErrorAction SilentlyContinue).Name)
        $missingCommands = @($exchangeCommands | Where-Object { $importedCommands -notcontains $_ })

        if ($missingCommands.Count -gt 0) {
            throw "The Exchange session at $($siteSetting.connectionUri) did not provide: $($missingCommands -join ', '). Exchange only exposes the cmdlets the account running this script is entitled to, so this is an RBAC role, not a typo - Enable-Mailbox needs 'Mail Recipient Creation', the rest need 'Mail Recipients'. Either run this as an account holding that role, or have it added. What the session did provide: $($importedCommands -join ', ')."
        }

        # Set only after the check, so a failed check is reported again for the next account
        $importedSite = $siteSetting.site
    }
}

try {
    Show-ScriptBanner -scriptPath $PSCommandPath -quiet:$quiet
    # -WhatIf: every change is checked with ShouldProcess and skipped; the record says what would have happened
    if ($WhatIfPreference) { Write-Console "WhatIf: nothing will be changed. The run record shows what would have happened." -kind warning }

    # --- Configuration ---------------------------------------------------------
    $config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'accounts', 'exchange'
    $exchangeConfig = $config['exchange']

    $configuredSites = @(
        $exchangeConfig.sites.PSObject.Properties |
        Where-Object { $_.Name -notlike '_*' } |
        ForEach-Object { $_.Name }
    )
    if ($configuredSites.Count -eq 0) {
        throw "exchange.json has no sites, so there is no Exchange server to connect to."
    }

    $baseOU = [string]$config['environment'].baseOU
    $nameSuffixes = @($config['accounts'].name.suffixes | Where-Object { $_ })

    # Checked now, not after a successful run, which is the wrong moment to find it missing
    $runRecordPath = [string](Get-ToolkitConfig -system 'Global' -configs 'toolkit')['toolkit'].runRecords.'New-UserMailbox'
    if (-not $runRecordPath) { throw "toolkit.json's runRecords has no path for New-UserMailbox." }

    # The only Exchange commands used. Enable-Mailbox needs the 'Mail Recipient Creation' role;
    # the rest come with 'Mail Recipients'.
    $exchangeCommands = @('Get-Recipient', 'Get-Mailbox', 'Enable-Mailbox', 'Set-Mailbox')

    # Only needed to undo a half-made mailbox, so it's imported when the account's roles allow it
    # but not required: without it, a failed step is reported for a manual clean-up instead
    $undoCommand = 'Disable-Mailbox'

    Initialize-ExternalModules -modules 'ActiveDirectory'

    # One domain controller that answers, for AD and Exchange alike, so a just-created account is found
    $domainController = Connect-DomainController -config $config -domainController $domainController
    foreach ($exchangeCommand in @($exchangeCommands + $undoCommand)) { $PSDefaultParameterValues["$($exchangeCommand):DomainController"] = $domainController }
    Write-Console "Domain controller: $domainController" -kind detail

    $companies = Get-CompanyLookup -config $config

    # The sites connected at the start: every configured site, or just -site
    $startSites = @(if ($site) { $site.Trim().ToUpper() } else { $configuredSites })

    $requestedCount = 0
    $createdCount = 0
    $x400AddedCount = 0
    $skippedCount = 0
    $failedCount = 0

    # Plain arrays, not List[object]: a stored List breaks with 'Argument types do not match'
    $userRecord = @()
    $runWarnings = @()

    # --- The run record --------------------------------------------------------
    # Written now and rewritten after every account, so an abandoned run still leaves one
    $isSingleRun = [bool]$username
    $recordPath = Expand-PathToken -text $runRecordPath
    if ($WhatIfPreference) { $recordPath = $recordPath -replace '\.json$', ' (WhatIf).json' }

    $inputMode = if ($isSingleRun) { 'parameter' } else { 'prompt' }

    $runRecord = New-RunRecord -scriptPath $PSCommandPath -domainController $domainController -sites $startSites -isWhatIf:$WhatIfPreference -inputs ([PSCustomObject]@{
            mode         = $inputMode
            usernames    = @()
            siteOverride = [string]$site
            quiet        = [bool]$quiet
        }) -counts ([PSCustomObject]@{
            requested = 0
            created   = 0
            x400Added = 0
            skipped   = 0
            failed    = 0
        })

    # Before any change, and stops the run if it can't be written: no new mailbox without a record
    Export-JsonRecord -record $runRecord -path $recordPath | Out-Null

    # --- Connect before asking for names ---------------------------------------
    # After the record exists, so a connection or RBAC failure is recorded too. Before the prompt, so
    # a dead server or a missing role stops the run before any names are typed. The last site
    # connected stays imported.
    foreach ($startSite in $startSites) {
        . $connectSite (Resolve-MailboxSetting -exchangeConfig $exchangeConfig -config $config -siteOverride $startSite)
    }

    # Names on the command line: process those and exit; otherwise the prompt is the loop. Split like the
    # prompt (powershell.exe -File hands a list over as one 'doe3,mann4' value); Where-Object matters:
    # @($username) with no parameter is @($null), not empty
    $queue = @($username | ForEach-Object { ([string]$_) -split '[,;\s]+' } | Where-Object { $_ })

    while ($true) {

        if ($queue.Count -eq 0) {

            if ($isSingleRun) { break }

            # The how-to line only on the first prompt
            $typedNames = Read-UsernameList -prompt 'Username(s) of the existing account(s) to give a mailbox:' -showHint:($promptCount -eq 0)
            $promptCount++

            # $null means finished
            if ($null -eq $typedNames) {
                Write-Console "`nNothing further to create."
                break
            }

            $queue = @($typedNames)
        }

        foreach ($name in $queue) {

            if ([string]::IsNullOrWhiteSpace($name)) { continue }

            $requestedCount++

            # Each account is contained: a failure is recorded and the run moves on
            $mailboxEnabled = $false
            # An entry written before the first Exchange change, replaced by the real outcome
            $entryPending = $false

            try {
                # --- Find the account ----------------------------------------------
                # -Identity throws for a name that doesn't exist, whatever -ErrorAction says: not found is
                # a skipped name; anything else (no rights, a DC gone) is this account's failure
                $user = $null
                try {
                    $user = Get-ADUser -Identity $name -Properties GivenName, Surname, DisplayName, Company, UserPrincipalName, DistinguishedName -ErrorAction Stop | Select-Object -Property *
                } catch {
                    if ($_.CategoryInfo.Reason -ne 'ADIdentityNotFoundException') { throw }
                }

                if (-not $user) {
                    Write-Console $name -verb 'not found' -reason 'no account with that logon name' -kind warning
                    $skippedCount++
                    $userRecord += New-MailboxEntry -logonName $name -outcome 'notFound' -detail 'no account with that logon name'
                    continue
                }

                $displayName = if ($user.DisplayName) { [string]$user.DisplayName } else { [string]$user.Name }

                # Only accounts inside the managed branch, as in the conversion script
                if ($user.DistinguishedName -notlike "*,$baseOU") {
                    Write-Console $name -verb 'skipped' -reason 'outside the managed branch' -kind warning
                    $skippedCount++
                    $userRecord += New-MailboxEntry -logonName $name -outcome 'skipped' -displayName $displayName `
                        -detail "lives at $($user.DistinguishedName), outside $baseOU"
                    continue
                }

                # Both name parts are needed: the SMTP prefix and the X400 come from them
                if (-not $user.GivenName -or -not $user.Surname) {
                    Write-Console $name -verb 'skipped' -reason 'givenName and sn must both be set' -kind warning
                    $skippedCount++
                    $userRecord += New-MailboxEntry -logonName $name -outcome 'skipped' -displayName $displayName `
                        -detail 'givenName or sn is empty in AD, so no address can be built'
                    $runWarnings += [PSCustomObject]@{
                        item     = $name
                        category = 'nameParts'
                        message  = 'givenName or sn is empty - fix the account, then re-run this name'
                    }
                    continue
                }

                # --- Which mail environment ----------------------------------------
                $setting = Resolve-MailboxSetting -exchangeConfig $exchangeConfig -config $config `
                    -companyName ([string]$user.Company) -nameToCode $companies.nameToCode -siteOverride $site

                if (-not $setting) {
                    Write-Console $name -verb 'skipped' -reason 'no site could be resolved' -kind warning
                    $skippedCount++
                    $userRecord += New-MailboxEntry -logonName $name -outcome 'skipped' -displayName $displayName `
                        -detail "company '$($user.Company)' maps to no site with an exchange.json block - re-run with -site"
                    $runWarnings += [PSCustomObject]@{
                        item     = $name
                        category = 'site'
                        message  = "company '$($user.Company)' resolved to no configured site"
                    }
                    continue
                }

                # --- Session for that site ---------------------------------------
                # Already open from the start; an account at another site switches the import
                . $connectSite $setting

                # --- Already a recipient? ------------------------------------------
                # This script makes new mailboxes: an existing one is left alone, except that a
                # missing X400 is added when createX400 is true
                $existing = Get-Recipient -Identity $user.DistinguishedName -ErrorAction SilentlyContinue
                $addX400Only = $false

                if ($existing) {
                    $existingPrimary = [string]$existing.PrimarySmtpAddress
                    $hasX400 = [bool](@($existing.EmailAddresses) | Where-Object { [string]$_ -like 'X400:*' })

                    if ([string]$existing.RecipientType -ne 'UserMailbox') {
                        Write-Console $name -verb 'skipped' -reason "already a $($existing.RecipientType), not a mailbox" -kind warning
                        $skippedCount++
                        $userRecord += New-MailboxEntry -logonName $name -outcome 'skipped' -displayName $displayName `
                            -site $setting.site -smtp $existingPrimary -detail "already a $($existing.RecipientType); left untouched"
                        continue
                    }

                    # createX400 false: a mailbox is never missing an X400, so any existing one is complete
                    if ($hasX400 -or -not $setting.createX400) {
                        $complete = if ($hasX400) { ' and an X400' } else { '' }
                        Write-Console $name -verb 'skipped' -reason "already has a mailbox ($existingPrimary)$complete" -kind warning
                        $skippedCount++
                        $userRecord += New-MailboxEntry -logonName $name -outcome 'skipped' -displayName $displayName `
                            -site $setting.site -smtp $existingPrimary -detail "already has a mailbox$(if ($hasX400) { ' and an X400 address' })"
                        continue
                    }

                    $addX400Only = $true
                }

                # --- Work out the addresses ----------------------------------------
                # All are checked free before anything changes, so a taken X400 can't leave a half-made mailbox
                $addresses = Resolve-MailboxAddress -user $user -setting $setting -suffixes $nameSuffixes -x400Only:$addX400Only

                if (-not $addresses) {
                    Write-Console $name -verb 'skipped' -reason 'no address agreed' -kind warning
                    $skippedCount++
                    $userRecord += New-MailboxEntry -logonName $name -outcome 'skipped' -displayName $displayName `
                        -site $setting.site -detail 'every candidate address was taken and none was supplied'
                    $runWarnings += [PSCustomObject]@{
                        item     = $name
                        category = 'address'
                        message  = 'the numbered address range is exhausted for this name'
                    }
                    continue
                }

                $x400Address = $addresses.x400

                # --- Existing mailbox: add the X400 only ---------------------------
                if ($addX400Only) {
                    # Add, not replace: every address the mailbox already holds stays. Checked explicitly:
                    # the imported Exchange proxies don't see this script's -WhatIf
                    if ($PSCmdlet.ShouldProcess($name, "Add X400 $x400Address")) {
                        Set-Mailbox -Identity $user.DistinguishedName -EmailAddresses @{ Add = $x400Address } -ErrorAction Stop | Out-Null
                    }

                    $x400AddedCount++
                    Write-Console $displayName -verb 'x400 added' -reason $existingPrimary -kind success
                    Write-Console "            X400: $x400Address" -kind detail

                    $userRecord += New-MailboxEntry -logonName $name -outcome 'x400Added' -displayName $displayName `
                        -site $setting.site -smtp $existingPrimary -x400 $x400Address -database ([string]$existing.Database)
                    continue
                }

                # --- Create ---------------------------------------------------------
                $smtpAddress = $addresses.smtp

                # The planned values, replaced by what Exchange holds when the mailbox is really made
                $primaryAddress = $smtpAddress
                $databaseName = [string]$setting.mailboxDatabase

                # Checked explicitly: the imported Exchange proxies don't see this script's -WhatIf
                # SMTP, plus the X400 when createX400 found one
                $newAddresses = @("SMTP:$smtpAddress") + @($x400Address | Where-Object { $_ })
                $addressList = (@($smtpAddress, $x400Address) | Where-Object { $_ }) -join ', '
                if ($PSCmdlet.ShouldProcess($name, "Create mailbox ($addressList) on $databaseName")) {
                    # Recorded before the first Exchange change, so a window closed here still names the half-made mailbox
                    $userRecord += New-MailboxEntry -logonName $name -outcome 'failed' -displayName $displayName -site $setting.site `
                        -smtp $smtpAddress -x400 $x400Address -database $databaseName -detail 'started and not finished: check this mailbox by hand'
                    $entryPending = $true
                    . $saveRecord

                    Enable-Mailbox -Identity $user.DistinguishedName -Database $setting.mailboxDatabase -ErrorAction Stop | Out-Null
                    $mailboxEnabled = $true

                    # Address policy off first, then the addresses, in two calls (the order proven against this org)
                    Set-Mailbox -Identity $user.DistinguishedName `
                        -EmailAddressPolicyEnabled ([bool]$setting.emailAddressPolicyEnabled) -ErrorAction Stop | Out-Null

                    # Exactly these addresses, replacing the ones Enable-Mailbox gave it
                    Set-Mailbox -Identity $user.DistinguishedName `
                        -EmailAddresses $newAddresses -ErrorAction Stop | Out-Null

                    # Read back what Exchange holds, so the record shows the result, not the request
                    $mailbox = Get-Mailbox -Identity $user.DistinguishedName -ErrorAction SilentlyContinue |
                    Select-Object PrimarySmtpAddress, Database

                    if ($mailbox -and $mailbox.PrimarySmtpAddress) { $primaryAddress = [string]$mailbox.PrimarySmtpAddress }
                    if ($mailbox -and $mailbox.Database) { $databaseName = [string]$mailbox.Database }
                }

                $createdCount++
                Write-Console $displayName -verb 'created' -reason $primaryAddress -kind success
                if ($x400Address) { Write-Console "            X400: $x400Address" -kind detail }

                $createdEntry = New-MailboxEntry -logonName $name -outcome 'created' `
                    -displayName $displayName -site $setting.site -smtp $primaryAddress `
                    -x400 $x400Address -database $databaseName
                if ($entryPending) { $userRecord[-1] = $createdEntry } else { $userRecord += $createdEntry }
            } catch {
                $exitCode = 1

                # Kept: the undo below has its own catch, which replaces $_
                $failure = $_

                # One line per account here; the detail goes in the record
                $message = $failure.Exception.Message
                Write-Console $name -verb 'failed' -reason $message -kind error

                # A mailbox this run enabled is disabled again, so nothing half-made is left.
                # Disable-Mailbox, not Remove-Mailbox: Remove-Mailbox deletes the AD user too
                if ($mailboxEnabled) {
                    try {
                        Disable-Mailbox -Identity $user.DistinguishedName -Confirm:$false -ErrorAction Stop | Out-Null
                        $message += ' The new mailbox was disabled again.'
                        Write-Console "            the new mailbox was disabled again" -kind warning
                    } catch {
                        $message += " The new mailbox could not be disabled again: $($_.Exception.Message)"
                        Write-Console "The half-made mailbox for '$name' could not be disabled again; disable it by hand. $($_.Exception.Message)" -kind warning
                    }
                }

                $failedCount++
                $failedEntry = New-MailboxEntry -logonName $name -outcome 'failed' -detail $message `
                    -errorDetail (Get-ErrorDetail -errorRecord $failure)
                if ($entryPending) { $userRecord[-1] = $failedEntry } else { $userRecord += $failedEntry }
            } finally {
                # Written after every account, in finally so skipped and failed accounts land too
                $runRecord.result = if ($failedCount -gt 0) { 'completed with errors' } else { 'success' }
                . $saveRecord
            }
        }

        $queue = @()

        if ($isSingleRun) { break }
    }

    # Also set here, for a run that ended before any account
    $runRecord.result = if ($failedCount -gt 0) { 'completed with errors' } else { 'success' }

    # --- Summary ---------------------------------------------------------------
    if ($requestedCount -gt 0) {

        # -quiet: the calling script has its own Summary, so this one is just the counts line
        if (-not $quiet) { Write-Console 'Summary' -kind section }
        # Every count on one line; a count of zero is left out, apart from requested and created
        $summaryCounts = [ordered]@{ 'Requested' = $requestedCount; 'Created' = $createdCount; 'X400 added' = $x400AddedCount; 'Skipped' = $skippedCount; 'Failed' = $failedCount; 'Warnings' = $runWarnings.Count }
        Write-Console ('  ' + (@($summaryCounts.GetEnumerator() | Where-Object { $_.Key -in 'Requested', 'Created' -or $_.Value } | ForEach-Object { "$($_.Key) $($_.Value)" }) -join ' | '))
        Write-Console ''
    }
} catch {
    # Anything outside a single account: config, modules, the prompt, or a session that wouldn't open
    $exitCode = 1

    Write-ErrorReport -errorRecord $_ -heading 'MAILBOX CREATION FAILED' -recordPath $recordPath -Verbose:$verboseRequested

    if ($runRecord) {
        $runRecord.result = 'failed'
        $runRecord.error = Get-ErrorDetail -errorRecord $_
    } else {
        Write-Console "No run record was written - the run failed before reaching it.`n" -kind detail
    }
} finally {
    # A run started inside the session (VS Code's Run dot-sources it) leaves no pinned DC behind
    if ($PSDefaultParameterValues) {
        foreach ($pinned in @($PSDefaultParameterValues.Keys | Where-Object { $_ -eq '*-AD*:Server' -or $_ -like '*:DomainController' })) { $PSDefaultParameterValues.Remove($pinned) }
    }
    # The last write, whatever happened
    if ($runRecord) {
        . $saveRecord

        $shownRecordPath = ConvertTo-DisplayPath -path $recordPath
        if ($shownRecordPath -and -not $recordWarned) { Write-Console "  Run record: $shownRecordPath`n" -kind detail }
    }

    # Close every session whatever happened: the imported commands first, then their sessions
    # -WhatIf:$false: clean-up, never a change worth previewing
    if ($importedModule) { Remove-Module -ModuleInfo $importedModule -Force -ErrorAction SilentlyContinue -WhatIf:$false }

    foreach ($openSession in $sessions.Values) {
        Remove-PSSession -Session $openSession -ErrorAction SilentlyContinue -WhatIf:$false
    }

    # -quiet: the calling script carries on in this window, so nothing waits for a key
    if (-not $quiet) { Wait-BeforeExit -pause }
}

exit $exitCode

#endregion [MAIN]