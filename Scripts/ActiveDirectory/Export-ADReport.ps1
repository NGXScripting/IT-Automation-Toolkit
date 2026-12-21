<#PSScriptInfo
.AUTHOR NGX Scripting
.CONTACT https://github.com/NGXScripting
#>

<#
.SYNOPSIS
    Exports Active Directory users and contacts to a formatted Excel report.

.DESCRIPTION
    Columns, formats, file names and read-only flags come from reports.json; sites, OUs and
    companies from environment.json, and the search scopes a profile's only, include or exclude
    name. Every report run writes a JSON run record under Logs\ActiveDirectory\Export-ADReport
    (one item per site worksheet).

.PARAMETER site
    Site code to report on, or ALL for every site in one workbook (one worksheet each).
    Omit to be prompted for site and profile together.

.PARAMETER reportProfile
    Profile name from reports.json (hr, diagnostic-hr, it, ...), one of its aliases from
    reports.json (diag-hr), or any unambiguous prefix of a name. Aliases: -profile, -p.
    Without -site, the prompt asks only for the site and uses this profile. Omit to use the default profile.

.PARAMETER managerLevels
    How many levels of managers to show: Manager, Upper Manager, then Manager 3, Manager 4 ...
    They replace the profile's manager columns (or go at the end if it has none). Omit to use the
    profile as it is. At most defaults.maxManagerLevels in reports.json. Levels past the top of a
    chain show managerChainEnd from reports.json ('<--' today). A whole number: 3.2 is refused,
    not rounded. At the prompt: -m N (which wins over this when both are given). Alias: -m.

.PARAMETER includeAttributes
    Extra columns, comma-separated and quoted as one value: a column key from attributes.json
    (employee, manager, inOrgChart ...) or any LDAP attribute, each with an optional header in
    brackets. Alone, it builds a report of just those columns (the custom profile, its own file).
    With -p, they follow that profile's columns and ' - Custom' is added to the file name, so the
    profile's own report is never overwritten. Command line only.

.PARAMETER outputPath
    Overrides the profile's destination. Ending in .xlsx means a full file path; anything
    else is a folder, and the profile's file name is used.

.PARAMETER quiet
    For scheduled tasks: no banner, no prompts, no closing countdown. -site is required.

.PARAMETER listProfiles
    Lists the available profiles and exits without touching AD.

.EXAMPLE
    .\Export-ADReport.ps1
    Prompts for site and profile: 'ALL', 'ALL -p it', 'HQ -p diag-hr', or 'CA' to cancel.

.EXAMPLE
    .\Export-ADReport.ps1 -site HQ -p diag-hr

.EXAMPLE
    .\Export-ADReport.ps1 -site HQ -p hr -managerLevels 4
    The HR report with Manager, Upper Manager, Manager 3 and Manager 4. At the prompt: HQ -p hr -m 4

.EXAMPLE
    .\Export-ADReport.ps1 -site HQ -includeAttributes 'employee, username, ipPhone(Extension), whenCreated(Created)'
    A report of just those four columns: 'HQ Custom Report.xlsx'.

.EXAMPLE
    .\Export-ADReport.ps1 -site HQ -p hr -includeAttributes 'ipPhone(Extension)'
    The HR columns plus Extension, saved as 'HQ Org Chart Report - Custom.xlsx'.

.EXAMPLE
    .\Export-ADReport.ps1 -site ALL -p hr -outputPath '\\fileserver\HR\Directory' -quiet
    Scheduled-task form: writes the read-only HR copy to a share and never waits.
#>

[CmdletBinding()]
param(
    [string]$site,

    # $profile is a built-in variable, so the parameter is $reportProfile with -profile as an alias
    [Alias('profile', 'p')]
    [string]$reportProfile,

    # Text, not [int]: an [int] parameter rounds 3.2 to 3 before the script sees it
    [Alias('m')]
    [string]$managerLevels,

    [string]$includeAttributes,

    [string]$outputPath,

    [switch]$quiet,

    [switch]$listProfiles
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
    Turns a partial, aliased or missing profile name into a real one.
.DESCRIPTION
    An exact name wins, then an alias from reports.json ('diag-hr' -> 'diagnostic-hr'), then a
    unique prefix ('ph' -> 'phonebook'). An ambiguous prefix throws and lists the candidates.
    Nothing supplied means the default profile.
.PARAMETER requested
    The name as typed, or empty.
.PARAMETER validProfiles
    Every profile name in reports.json.
.PARAMETER profileAliases
    Alias -> profile name, from each profile's 'aliases' list.
.PARAMETER defaultProfile
    The profile to use when nothing was requested.
.EXAMPLE
    Resolve-ReportProfileName -requested 'diag-hr' -validProfiles $validProfiles -profileAliases $profileAliases -defaultProfile 'hr'
#>
function Resolve-ReportProfileName {
    param(
        [string]$requested,
        [Parameter(Mandatory)][string[]]$validProfiles,
        [hashtable]$profileAliases = @{},
        [string]$defaultProfile
    )

    if (-not $requested) {
        if (-not $defaultProfile) {
            throw "No profile was specified and reports.json has no 'defaultProfile' in its defaults block."
        }
        # Resolved the same way as user input, so a typo in the JSON surfaces here.
        $requested = $defaultProfile
    }

    $requested = $requested.Trim()

    # Exact first, so a short name can never be shadowed by a longer one starting with it.
    $exactMatch = @($validProfiles | Where-Object { $_ -eq $requested })
    if ($exactMatch.Count -eq 1) { return $exactMatch[0] }

    if ($profileAliases.ContainsKey($requested)) { return $profileAliases[$requested] }

    $prefixMatches = @($validProfiles | Where-Object { $_ -like "$requested*" })

    if ($prefixMatches.Count -eq 1) { return $prefixMatches[0] }
    if ($prefixMatches.Count -gt 1) {
        throw "Profile '$requested' is ambiguous - it matches: $($prefixMatches -join ', ')"
    }

    throw "Unknown report profile '$requested'. Valid profiles: $($validProfiles -join ', ')"
}

<#
.SYNOPSIS
    Asks for site and profile on one line and parses the answer.
.DESCRIPTION
    Accepts: 'ALL' (default profile), 'HQ -p it', 'HQ -p=diag-hr', 'HQ -p hr -m 4', or 'CA' to
    cancel. A profile is always named with -p, manager levels with -m. Re-asks on bad input.
    Returns @{ site; profile; managerLevels; cancelled } (managerLevels 0 when not given).
.PARAMETER siteChoices
    Valid site codes, plus ALL.
.PARAMETER validProfiles
    Every profile name in reports.json.
.PARAMETER profileAliases
    Alias -> profile name, from reports.json.
.PARAMETER defaultProfile
    The profile used when none is typed.
.PARAMETER maxManagerLevels
    The most manager levels -m may ask for (maxManagerLevels in reports.json); 0 when it isn't set,
    which refuses -m.
.PARAMETER tryCount
    How many bad answers are allowed before giving up.
.EXAMPLE
    $request = Read-ReportRequest -siteChoices $siteChoices -validProfiles $validProfiles -profileAliases $profileAliases -defaultProfile 'hr'
#>
function Read-ReportRequest {
    param(
        [Parameter(Mandatory)][string[]]$siteChoices,
        [Parameter(Mandatory)][string[]]$validProfiles,
        [hashtable]$profileAliases = @{},
        [string]$defaultProfile,
        [int]$maxManagerLevels,
        [int]$tryCount = 3
    )

    for ($attempt = 1; $attempt -le $tryCount; $attempt++) {

        Write-Console "`nEnter a site code, optionally with a profile:" -kind prompt
        Write-Console "  Sites    : $($siteChoices -join ', ')" -kind detail
        Write-Console "  Profiles : $($validProfiles -join ', ')   (default: $defaultProfile)" -kind detail
        Write-Console "  Examples : ALL     |     ALL -p it     |     HQ -p diag-hr     |     HQ -p hr -m 4 (manager levels)" -kind detail
        Write-Console "  Cancel   : CA" -kind detail

        $rawInput = Read-Host
        if (-not $rawInput) { continue }

        $tokens = @($rawInput.Trim() -split '\s+' | Where-Object { $_ })
        $siteToken = $tokens[0].ToUpper()

        if ($siteToken -eq 'CA') { return @{ site = $null; profile = $null; managerLevels = 0; cancelled = $true } }

        # Scan everything after the site for -p and -m. Last one wins.
        $profileToken = $null
        $levelsToken = $null
        $unknownFlag = $null

        for ($i = 1; $i -lt $tokens.Count; $i++) {

            $token = $tokens[$i]

            # Anything that is not a flag is ignored, so stray words are harmless.
            if ($token -notmatch '^[-/]') { continue }

            $flag = $token.TrimStart('-', '/')

            # -p=hr  /  -p:diag-hr   (value attached to the flag)
            if ($flag -match '^p[:=](.+)$') {
                $profileToken = $Matches[1]
                continue
            }

            # -p hr                  (value is the following token)
            if ($flag -eq 'p') {
                if ($i + 1 -lt $tokens.Count) {
                    $profileToken = $tokens[$i + 1]
                    $i++
                }
                continue
            }

            # -m 4, -m=4, -managerLevels 4
            if ($flag -match '^(m|managerLevels)[:=](.+)$') {
                $levelsToken = $Matches[2]
                continue
            }
            if ($flag -in @('m', 'managerLevels')) {
                $levelsToken = if ($i + 1 -lt $tokens.Count) { $tokens[$i + 1] } else { '' }
                $i++
                continue
            }

            # Anything else ('-diag') is refused: a profile is always named with -p
            $unknownFlag = $token
        }

        # Validate both together so the operator fixes everything in one retry.
        try {
            if ($siteChoices -notcontains $siteToken) {
                throw "Unknown site '$siteToken'. Valid sites: $($siteChoices -join ', ')"
            }

            if ($unknownFlag) { throw "'$unknownFlag' isn't an option here. Name a profile with -p, for example: $siteToken -p diag-hr" }

            $resolvedProfile = Resolve-ReportProfileName -requested $profileToken -validProfiles $validProfiles -profileAliases $profileAliases -defaultProfile $defaultProfile

            $levels = 0
            if ($null -ne $levelsToken) {
                # The cap lives only in reports.json, so without it there is nothing to check -m against
                if ($maxManagerLevels -lt 1) { throw "reports.json has no defaults.maxManagerLevels, so -m can't be used. Add it to the defaults block." }
                if ($levelsToken -notmatch '^\d+$' -or [int]$levelsToken -lt 1 -or [int]$levelsToken -gt $maxManagerLevels) {
                    throw "-m needs a number of manager levels from 1 to $maxManagerLevels, for example: $siteToken -p $resolvedProfile -m 4"
                }
                $levels = [int]$levelsToken
            }

            return @{ site = $siteToken; profile = $resolvedProfile; managerLevels = $levels; cancelled = $false }
        } catch {
            Write-Console "`n$($_.Exception.Message)" -kind warning
            if ($attempt -lt $tryCount) {
                Write-Console "Attempts left: $($tryCount - $attempt)" -kind detail
            }
        }
    }

    throw "Too many invalid attempts at the site/profile prompt."
}

#endregion [FUNCTIONS]

#region [MAIN]

# Modules throw; only this block decides what to print and which exit code to return.
$exitCode = 0

# 'exit' still runs the finally block, so the quick paths set this to skip the closing countdown.
$skipWait = $false

# -Verbose on this script doesn't reach module functions, so it's forwarded to Write-ErrorReport.
$verboseRequested = ($VerbosePreference -ne 'SilentlyContinue')

# Set before the try, so catch and finally can tell whether a record exists yet
$runRecord = $null
$recordPath = $null
$recordWarned = $false

# Writes the run record: once the site and profile are known, and in finally. Dot-sourced, so it sets
# this script's own variables. Never fatal: a report changes nothing, and HR still needs the file.
# Exit 1 on a failed write, so a scheduled run shows the record is missing; warned once
$saveRecord = {
    if (-not $runRecord) { return }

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

try {
    Show-ScriptBanner -scriptPath $PSCommandPath -quiet:$quiet

    Initialize-ExternalModules -modules 'ImportExcel', 'ActiveDirectory'

    # --- Load configuration ----------------------------------------------------
    $config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'reports', 'attributes'

    # Valid choices come from the configs, so adding a site or profile in JSON is enough.
    $validSites = @($config['environment'].sites.PSObject.Properties.Name | Where-Object { $_ -notlike '_*' })
    $validProfiles = @($config['reports'].profiles.PSObject.Properties.Name | Where-Object { $_ -notlike '_*' })

    # Alias -> profile, from each profile's optional 'aliases' list
    $profileAliases = @{}
    foreach ($profileName in $validProfiles) {
        foreach ($alias in @($config['reports'].profiles.$profileName.aliases | Where-Object { $_ })) {
            $profileAliases[[string]$alias] = $profileName
        }
    }

    if ($listProfiles) {
        $defaultProfileName = [string]$config['reports'].defaults.defaultProfile

        Write-Console 'Report Profiles' -kind section
        foreach ($profileName in $validProfiles) {
            $marker = if ($profileName -eq $defaultProfileName) { '*' } else { ' ' }
            Write-Console ("{0} {1,-14} {2}" -f $marker, $profileName, $config['reports'].profiles.$profileName.description)

            $aliasList = @($config['reports'].profiles.$profileName.aliases | Where-Object { $_ })
            if ($aliasList) { Write-Console ("  {0,-14} aliases: {1}" -f '', ($aliasList -join ', ')) -kind detail }
        }
        Write-Console "`n  * = default. A profile, an alias or any unambiguous prefix works with -p." -kind detail
        Write-Console "  Sites: $($validSites -join ', '), ALL`n"
        $skipWait = $true
        exit 0
    }

    # --- Manager levels from the command line ---------------------------------
    # Checked the same way as -m at the prompt: a whole number from 1 to the cap in reports.json
    $maxManagerLevels = [int]$config['reports'].defaults.maxManagerLevels
    $requestedLevels = 0
    if ($managerLevels) {
        $managerLevels = $managerLevels.Trim()
        if ($maxManagerLevels -lt 1) { throw "reports.json has no defaults.maxManagerLevels, so -managerLevels can't be used. Add it to the defaults block." }
        if ($managerLevels -notmatch '^\d+$' -or [int]$managerLevels -lt 1 -or [int]$managerLevels -gt $maxManagerLevels) {
            throw "-managerLevels needs a whole number from 1 to $maxManagerLevels; '$managerLevels' isn't one."
        }
        $requestedLevels = [int]$managerLevels
    }

    # --- Resolve site + profile ------------------------------------------------
    $siteChoices = @($validSites) + 'ALL'
    $defaultProfile = [string]$config['reports'].defaults.defaultProfile

    # -includeAttributes on its own builds the custom profile (just those columns, its own file name)
    if ($includeAttributes) {
        $includeAttributes = $includeAttributes.Trim()
        $defaultProfile = [string]$config['reports'].defaults.customProfile
        if (-not $defaultProfile) { throw "reports.json has no defaults.customProfile, so -includeAttributes has no profile to build on. Add it to the defaults block." }
    }

    # -p without -site: the prompt then asks only for the site, with this profile as its default ('HQ -p it' still overrides it)
    if ($reportProfile) {
        $defaultProfile = Resolve-ReportProfileName -requested $reportProfile -validProfiles $validProfiles -profileAliases $profileAliases -defaultProfile $defaultProfile
    }

    if ($site) {
        $site = $site.Trim().ToUpper()

        if ($site -eq 'CA') {
            Write-Console "`nCancelled - no report was generated.`n" -kind warning
            $skipWait = $true
            exit 0
        }

        if ($siteChoices -notcontains $site) {
            throw "Unknown site '$site'. Valid values: $($siteChoices -join ', ')"
        }

        # Same resolver the prompt uses, so an alias, a prefix and no profile at all all work.
        $reportProfile = Resolve-ReportProfileName -requested $reportProfile -validProfiles $validProfiles -profileAliases $profileAliases -defaultProfile $defaultProfile
    } else {
        # Nothing on the command line, so ask for site and profile together.
        if ($quiet) {
            throw "-site is required when running with -quiet. Valid values: $($siteChoices -join ', ')"
        }

        $request = Read-ReportRequest -siteChoices $siteChoices -validProfiles $validProfiles -profileAliases $profileAliases -defaultProfile $defaultProfile -maxManagerLevels $maxManagerLevels

        if ($request.cancelled) {
            Write-Console "`nCancelled - no report was generated.`n" -kind warning
            $skipWait = $true
            exit 0
        }

        $site = $request.site
        $reportProfile = $request.profile
        # -m at the prompt wins; otherwise a -managerLevels from the command line still counts
        if ($request.managerLevels) { $requestedLevels = $request.managerLevels }
    }

    $isAllSites = ($site -eq 'ALL')
    $sitesToProcess = if ($isAllSites) { $validSites } else { @($site) }

    Write-Console 'Loading' -kind section
    Write-Console "Site: $site  |  Profile: $reportProfile$(if ($requestedLevels) { "  |  Manager levels: $requestedLevels" })"

    # One domain controller that answers, used by every AD command in the run
    $domainController = Connect-DomainController -config $config
    Write-Console "Domain controller: $domainController" -kind detail

    # --- Run record ------------------------------------------------------------
    $runRecordPath = [string](Get-ToolkitConfig -system 'Global' -configs 'toolkit')['toolkit'].runRecords.'Export-ADReport'
    if (-not $runRecordPath) { throw "toolkit.json's runRecords has no path for Export-ADReport." }
    $recordPath = Expand-PathToken -text $runRecordPath -tokens @{ site = $site; profile = $reportProfile }

    $runRecord = New-RunRecord -scriptPath $PSCommandPath -domainController $domainController -sites $sitesToProcess -inputs ([PSCustomObject]@{
            site              = $site
            profile           = $reportProfile
            managerLevels     = $requestedLevels
            includeAttributes = [string]$includeAttributes
            outputPath        = [string]$outputPath
            quiet             = [bool]$quiet
        }) -counts ([PSCustomObject]@{
            accounts   = 0
            worksheets = 0
        })
    . $saveRecord

    # --- Build the run context -------------------------------------------------
    # Column plan, AD property list, lookups and search scopes in one call (plus the one manager query).
    # Built before Gathering, so a -managerLevels above the cap stops the run before any AD query
    $reportContext = Get-ADReportContext -config $config -reportProfile $reportProfile -sites $sitesToProcess -managerLevels $requestedLevels -includeAttributes $includeAttributes

    Write-Console "Columns: $($reportContext.columns.Count)  |  AD attributes requested: $($reportContext.adProperties.Count)" -kind detail
    if ($reportContext.needsManagerIndex) {
        Write-Console "Manager index: $($reportContext.managers.Count) managers" -kind detail
    }

    # --- Gather each site ------------------------------------------------------
    Write-Console 'Gathering Accounts' -kind section

    # Only sort on columns this profile has: sorting on a missing one silently does nothing.
    $profileHeaders = $reportContext.columns.header
    $sortColumns = @($reportContext.sortBy | Where-Object { $profileHeaders -contains $_ })
    $unknownSortColumns = @($reportContext.sortBy | Where-Object { $profileHeaders -notcontains $_ })

    if ($unknownSortColumns) {
        Write-Console "Profile '$reportProfile' sorts by '$($unknownSortColumns -join "', '")', which is not among its columns. Ignoring that." -kind warning -hold
    }

    $sheets = @()
    $totalAccounts = 0

    foreach ($siteCode in $sitesToProcess) {

        $siteInfo = $reportContext.sites[$siteCode]
        $rows = Get-ADReportData -context $reportContext -site $siteCode

        if ($sortColumns.Count -gt 0) {
            $rows = $rows | Sort-Object -Property $sortColumns -Descending:$reportContext.sortDescending
        }

        Write-Console "$($siteInfo.name) ($siteCode)" -verb 'gathered' -reason "$(@($rows).Count) accounts" -kind success
        $totalAccounts += @($rows).Count

        $runRecord.items += [PSCustomObject]@{
            site      = $siteCode
            worksheet = $siteInfo.worksheet
            accounts  = @($rows).Count
            # 'gathered' until the workbook is saved, so a failed export doesn't read as exported
            outcome   = if (@($rows).Count -gt 0) { 'gathered' } else { 'empty' }
        }

        if (@($rows).Count -gt 0) {
            $sheets += @{
                name      = $siteInfo.worksheet
                tableName = $siteInfo.table
                data      = $rows
            }
        }
    }

    if ($sheets.Count -eq 0) {
        throw "No accounts were returned for $site. Check the searchOU values in environment.json and the profile's search scopes (only, include, exclude)."
    }

    # --- Resolve the destination ----------------------------------------------
    # {site} is blank for an ALL-sites run, hence the tidy-up on the file name.
    $pathTokens = @{
        site        = if ($isAllSites) { '' } else { $site }
        siteName    = if ($isAllSites) { 'All Sites' } else { $reportContext.sites[$site].name }
        profile     = $reportProfile
        profileName = $reportProfile
    }

    $reportFileName = ((Expand-PathToken -text $reportContext.fileName -tokens $pathTokens).Trim() -replace '\s{2,}', ' ')

    if ($outputPath) {
        $outputPath = $outputPath.Trim()

        # A path ending in .xlsx is a full file path; anything else is a folder.
        if ($outputPath -like '*.xlsx') {
            $reportPath = Expand-PathToken -text $outputPath -tokens $pathTokens
        } else {
            $reportPath = Join-Path (Expand-PathToken -text $outputPath -tokens $pathTokens) $reportFileName
        }
    } else {
        $reportPath = Join-Path (Expand-PathToken -text $reportContext.outputPath -tokens $pathTokens) $reportFileName
    }

    # The resolved destination replaces whatever -outputPath was given
    $runRecord.inputs.outputPath = $reportPath

    # --- Export ----------------------------------------------------------------
    Write-Console 'Exporting to Excel' -kind section

    # Held in a local first: binding a switch to a property expression (-readOnly:$x.y)
    # is fragile, whereas -readOnly:$bool is not.
    $isReadOnly = [bool]$reportContext.readOnly

    Export-ReportExcel `
        -sheets $sheets `
        -path $reportPath `
        -columnSpecs $reportContext.columns `
        -excelOptions $reportContext.excelOptions `
        -readOnly:$isReadOnly | Out-Null

    $runRecord.counts.accounts = $totalAccounts
    $runRecord.counts.worksheets = $sheets.Count
    foreach ($item in @($runRecord.items | Where-Object { $_.outcome -eq 'gathered' })) { $item.outcome = 'exported' }
    $runRecord.result = 'success'

    # What went into the file under the export; where it went (and the run record) under Summary
    Write-Console "Accounts: $totalAccounts"
    Write-Console "Worksheets: $(($sheets.name) -join ', ')"

    Write-Console 'Summary' -kind section
    Write-Console "  Saved to: $reportPath" -kind success
    if ($isReadOnly) {
        Write-Console '  File attribute set to read-only - it opens read-only but is not password protected, so a save-a-copy still works.' -kind detail
    }
    Write-Console ''
} catch {
    $exitCode = 1

    $failedContext = if ($site) { "Site $site, profile $reportProfile" } else { '' }

    Write-ErrorReport -errorRecord $_ -heading 'REPORT FAILED' -context $failedContext -recordPath $recordPath -Verbose:$verboseRequested

    if ($runRecord) {
        $runRecord.result = 'failed'
        $runRecord.error = Get-ErrorDetail -errorRecord $_
    }
} finally {
    # A run started inside the session (VS Code's Run dot-sources it) leaves no pinned DC behind
    if ($PSDefaultParameterValues) { $PSDefaultParameterValues.Remove('*-AD*:Server') }
    # The last write, whatever happened
    if ($runRecord) {
        . $saveRecord

        $shownRecordPath = ConvertTo-DisplayPath -path $recordPath
        if ($shownRecordPath -and -not $recordWarned -and -not $quiet) { Write-Console "  Run record: $shownRecordPath`n" -kind detail }
    }

    # Keeps a double-clicked window readable; skipped for scheduled runs and the quick paths.
    $noWait = ($quiet -or $skipWait)
    Wait-BeforeExit -countdownSeconds 5 -nonInteractive:$noWait
}

exit $exitCode

#endregion [MAIN]