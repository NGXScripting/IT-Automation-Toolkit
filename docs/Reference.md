# Reference

**Toolkit version:** 1.0.0. One version covers every script and module.

Every script and function in the toolkit, with its parameters. **Generated from the help in the code** by `Tools\Build-Reference.ps1`, so the code is the source of truth: if the two disagree, fix the help in the code and run the tool again.

**Reading the tables:** *Default* shows `Required` for mandatory parameters, the default value in code, `Off` for switches, or — when there is none. `Get-Help {script or function} -Full` shows the same text in the console.

## Contents

- **Scripts:** [Convert-ADAccount](#convert-adaccount) · [Export-ADReport](#export-adreport) · [New-UserMailbox](#new-usermailbox) · [Sync-ADGroups](#sync-adgroups) · [Sync-ADPlacement](#sync-adplacement) · [Update-ADEmployee](#update-ademployee)
- **Module:** [ITAT.ActiveDirectory.Core](#module-itatactivedirectorycore)
- **Module:** [ITAT.Global.Core](#module-itatglobalcore)

## Scripts

### Convert-ADAccount

`Scripts\ActiveDirectory\Convert-ADAccount.ps1`

Converts an Active Directory user into a contact, or a contact into a user.

AD can't change an object's class, so a conversion is a replace, in this order:

1. read the source and write the conversion record
2. rename the source to '{name}.OLD', freeing its name
3. create the replacement in the same OU
4. move any direct reports to their new manager
5. delete the parked source, and finish the record; if any direct report couldn't be repointed, the parked source is kept (exit 1) and those reports are listed in the record, since deleting it would clear their manager

Renaming first is the safety net: if creation fails, the name is put back and the source is untouched. Every prompt comes before the YES confirmation, which also says when a user has mail addresses (its mailbox is disconnected with it). The attributes carried over (convert blocks) and the stamp come from attributes.json; the record path from toolkit.json's runRecords. The object is found with one search: an exact username, or a display name or part of one. Several matches are listed with type, username, job title, company, manager and OU to pick from. The direction follows from the pick: a user becomes a contact, a contact a user.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-convertTo` | `string` | — | 'User' or 'Contact': searches only for objects to convert to this type. Optional: without it the type of the object picked decides. Does one conversion and exits. Allowed: `User`, `Contact`. |
| `-identity` | `string` | — | A username, or a display name or part of one, searched as at the prompt. Does one conversion and exits. |

```powershell
.\Convert-ADAccount.ps1
# Prompts for a username or display name, and returns after each conversion. CA exits.
.\Convert-ADAccount.ps1 -identity jdoe1
# Converts the user jdoe1 to a contact.
.\Convert-ADAccount.ps1 -convertTo User -identity 'Doe, John'
# Searches contacts only; one exact display name is taken without a list.
.\Convert-ADAccount.ps1 -convertTo Contact -identity jdoe1
.\Convert-ADAccount.ps1 -convertTo Contact -identity jdoe1 -WhatIf
# Reads the source and shows the plan, with no YES prompt, then stops before the first change.
# The record is written with whatIf true and '(WhatIf)' in its name.
```

**Helper functions inside Convert-ADAccount** (not callable from outside the script):

#### Get-ConversionSource

Finds the object to convert from one search: an exact username, or a display name.

Tried in this order, so a known name never costs a prompt:

1. an exact username (users only), found domain-wide and refused outside the managed branch
2. one display name equal to the search
3. display names containing the search: one match is taken, several are listed to pick from

The list shows each object's type, display name, username, job title, company, manager and OU. Users and contacts are searched together unless -sourceType narrows it. The search is LDAP-escaped and filtered on class (an unfiltered search once offered a live user for deletion). Objects parked by an unfinished conversion ('{name}.OLD') are never offered. Returns $null if nothing is picked.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-search` | `string` | Required | What the operator typed: a username, a full display name or part of one. |
| `-sourceType` | `string` | `''` | 'User' or 'Contact' searches only that type (from -convertTo); empty searches both. Allowed: ``, `User`, `Contact`. |
| `-baseOU` | `string` | Required | The managed branch; anything outside it is refused. |
| `-properties` | `string[]` | Required | AD properties to load on the source. |
| `-renameSuffix` | `string` | `'.OLD'` | The parking suffix ('.OLD'), used to spot a conversion that stopped halfway. |
| `-maximumListed` | `int` | `30` | The longest list shown; more matches than this ask for a longer search. Default 30. |

```powershell
$sourceObject = Get-ConversionSource -search 'Doe' -baseOU $baseOU -properties $readProperties
```

### Export-ADReport

`Scripts\ActiveDirectory\Export-ADReport.ps1`

Exports Active Directory users and contacts to a formatted Excel report.

Columns, formats, file names and read-only flags come from reports.json; sites, OUs and companies from environment.json, and the search scopes a profile's only, include or exclude name. Every report run writes a JSON run record under Logs\ActiveDirectory\Export-ADReport (one item per site worksheet).

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-site` | `string` | — | Site code to report on, or ALL for every site in one workbook (one worksheet each). Omit to be prompted for site and profile together. |
| `-reportProfile` | `string` | — | Profile name from reports.json (hr, diagnostic-hr, it, ...), one of its aliases from reports.json (diag-hr), or any unambiguous prefix of a name. Aliases: -profile, -p. Without -site, the prompt asks only for the site and uses this profile. Omit to use the default profile. |
| `-managerLevels` | `string` | — | How many levels of managers to show: Manager, Upper Manager, then Manager 3, Manager 4 ... They replace the profile's manager columns (or go at the end if it has none). Omit to use the profile as it is. At most defaults.maxManagerLevels in reports.json. Levels past the top of a chain show managerChainEnd from reports.json ('<--' today). A whole number: 3.2 is refused, not rounded. At the prompt: -m N (which wins over this when both are given). Alias: -m. |
| `-includeAttributes` | `string` | — | Extra columns, comma-separated and quoted as one value: a column key from attributes.json (employee, manager, inOrgChart ...) or any LDAP attribute, each with an optional header in brackets. Alone, it builds a report of just those columns (the custom profile, its own file). With -p, they follow that profile's columns and ' - Custom' is added to the file name, so the profile's own report is never overwritten. Command line only. |
| `-outputPath` | `string` | — | Overrides the profile's destination. Ending in .xlsx means a full file path; anything else is a folder, and the profile's file name is used. |
| `-quiet` | `switch` | Off | For scheduled tasks: no banner, no prompts, no closing countdown. -site is required. |
| `-listProfiles` | `switch` | Off | Lists the available profiles and exits without touching AD. |

```powershell
.\Export-ADReport.ps1
# Prompts for site and profile: 'ALL', 'ALL -p it', 'HQ -p diag-hr', or 'CA' to cancel.
.\Export-ADReport.ps1 -site HQ -p diag-hr
.\Export-ADReport.ps1 -site HQ -p hr -managerLevels 4
# The HR report with Manager, Upper Manager, Manager 3 and Manager 4. At the prompt: HQ -p hr -m 4
.\Export-ADReport.ps1 -site HQ -includeAttributes 'employee, username, ipPhone(Extension), whenCreated(Created)'
# A report of just those four columns: 'HQ Custom Report.xlsx'.
.\Export-ADReport.ps1 -site HQ -p hr -includeAttributes 'ipPhone(Extension)'
# The HR columns plus Extension, saved as 'HQ Org Chart Report - Custom.xlsx'.
.\Export-ADReport.ps1 -site ALL -p hr -outputPath '\\fileserver\HR\Directory' -quiet
# Scheduled-task form: writes the read-only HR copy to a share and never waits.
```

**Helper functions inside Export-ADReport** (not callable from outside the script):

#### Resolve-ReportProfileName

Turns a partial, aliased or missing profile name into a real one.

An exact name wins, then an alias from reports.json ('diag-hr' -> 'diagnostic-hr'), then a unique prefix ('ph' -> 'phonebook'). An ambiguous prefix throws and lists the candidates. Nothing supplied means the default profile.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-requested` | `string` | — | The name as typed, or empty. |
| `-validProfiles` | `string[]` | Required | Every profile name in reports.json. |
| `-profileAliases` | `hashtable` | `@{}` | Alias -> profile name, from each profile's 'aliases' list. |
| `-defaultProfile` | `string` | — | The profile to use when nothing was requested. |

```powershell
Resolve-ReportProfileName -requested 'diag-hr' -validProfiles $validProfiles -profileAliases $profileAliases -defaultProfile 'hr'
```

#### Read-ReportRequest

Asks for site and profile on one line and parses the answer.

Accepts: 'ALL' (default profile), 'HQ -p it', 'HQ -p=diag-hr', 'HQ -p hr -m 4', or 'CA' to cancel. A profile is always named with -p, manager levels with -m. Re-asks on bad input. Returns @{ site; profile; managerLevels; cancelled } (managerLevels 0 when not given).

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-siteChoices` | `string[]` | Required | Valid site codes, plus ALL. |
| `-validProfiles` | `string[]` | Required | Every profile name in reports.json. |
| `-profileAliases` | `hashtable` | `@{}` | Alias -> profile name, from reports.json. |
| `-defaultProfile` | `string` | — | The profile used when none is typed. |
| `-maxManagerLevels` | `int` | — | The most manager levels -m may ask for (maxManagerLevels in reports.json); 0 when it isn't set, which refuses -m. |
| `-tryCount` | `int` | `3` | How many bad answers are allowed before giving up. |

```powershell
$request = Read-ReportRequest -siteChoices $siteChoices -validProfiles $validProfiles -profileAliases $profileAliases -defaultProfile 'hr'
```

### New-UserMailbox

`Scripts\ActiveDirectory\New-UserMailbox.ps1`

Gives an existing Active Directory user an Exchange mailbox with its standard addresses: SMTP, and X400 when createX400 is on.

Connects to Exchange first, so a server or permissions problem shows before any names are typed. Then type one username or several ('doe3, mann4, smith5'). There's no confirmation step: the only prompt is for a name whose numbered SMTP addresses are all taken. Server, database, domain and address templates come from exchange.json, per site; the site comes from the account's company. A site with no block there has no Exchange server, and the script won't guess one. Each new mailbox ends up with exactly its standard addresses (SMTP, plus X400 when createX400 is true); the address policy is switched off first. createX400 is one setting for the whole toolkit, at the top of exchange.json; missing means false, and then x400Template isn't needed.

This script makes NEW mailboxes. An account that already has a mailbox and an X400 address is skipped; with createX400 true, one whose mailbox has no X400 gets only the X400 added (with it false, any existing mailbox is skipped). Any other existing recipient is skipped. Every address is checked free before anything changes (an X400 collision puts the number on the surname: S=Doe2), and if a step fails after Enable-Mailbox the new mailbox is disabled again.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-username` | `string[]` | — | One or more logon names. Omit to be prompted (comma-separated works). Supplied names are processed and the script exits instead of returning to the prompt. One value may hold several names ('doe3,mann4'), as at the prompt, so powershell.exe -File can pass a list. |
| `-site` | `string` | — | Site code whose exchange.json block to use, instead of the one the account's company gives. Only needed when the company is missing or not in environment.json. |
| `-domainController` | `string` | — | Use this domain controller for AD and Exchange instead of finding one. Update-ADEmployee -createMailbox passes its own, so the accounts it just created are found at once. |
| `-quiet` | `switch` | Off | No banner (it clears the screen), no Summary header and no closing key press. For a run started by another script in the same window: Update-ADEmployee -createMailbox uses it. |

```powershell
.\New-UserMailbox.ps1
# Prompts; EXIT or CA finishes.
.\New-UserMailbox.ps1 -username doe3, mann4, smith5
.\New-UserMailbox.ps1 -username brtest1 -site BR
.\New-UserMailbox.ps1 -username doe3 -WhatIf
# Connects and works out the addresses, but creates nothing. The run record is written with
# whatIf true and '(WhatIf)' in its name.
```

**Helper functions inside New-UserMailbox** (not callable from outside the script):

#### Read-UsernameList

Asks for one or more usernames on one line; returns $null when the operator is finished.

Commas, semicolons and spaces all separate, so a list pasted from a ticket works. Empty entries (a trailing comma) are dropped.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-prompt` | `string` | Required | The question to show. |
| `-showHint` | `switch` | Off | Also show how to enter several names and how to finish. Only the first prompt needs it. |
| `-tryCount` | `int` | `3` | How many empty answers are allowed. |

```powershell
$typedNames = Read-UsernameList -prompt 'Username(s) to give a mailbox:' -showHint
```

#### Resolve-MailboxSetting

Works out which mail environment an account belongs to, and returns its settings.

In order: -site if given; else the account's company (name -> code -> site); else the only site in exchange.json, with a warning. Returns $null when none applies rather than guessing a server. The result is exchange.json's defaults with the site's block on top.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-exchangeConfig` | `object` | Required | The exchange.json config. |
| `-config` | `hashtable` | Required | Hashtable from Get-ToolkitConfig with an 'environment' key. |
| `-companyName` | `string` | — | The company name AD holds for the account. |
| `-nameToCode` | `hashtable` | — | Company name -> code, from Get-CompanyLookup. |
| `-siteOverride` | `string` | — | The -site value, if given. |

```powershell
$setting = Resolve-MailboxSetting -exchangeConfig $exchangeConfig -config $config -companyName $user.Company -nameToCode $companies.nameToCode
```

#### Resolve-MailboxAddress

Finds a free SMTP address, and a free X400 when createX400 is true, for an account, asking the operator only if every SMTP candidate is taken.

SMTP: tries the template result, then the same with 2, 3 ... appended ('j.doe', 'j.doe2'). When all are taken it asks for a local part, and returns $null if none is given. X400: the number goes on the surname ('S=Doe2'), found separately from the SMTP number. Names lose their accents, keep their capitals, and are cut to X.400's 16 (G) and 40 (S) characters, the number included. Throws if every X400 candidate is taken. Returns an object with smtp and x400 (x400 empty when createX400 is false: none is looked for).

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-user` | `object` | Required | The AD user (needs GivenName, Surname and DisplayName). |
| `-setting` | `object` | Required | The site's settings from Resolve-MailboxSetting. |
| `-suffixes` | `string[]` | `@()` | Name suffixes to ignore when building the address. |
| `-x400Only` | `switch` | Off | Find only the X400 (smtp comes back empty), for a mailbox that has no X400 yet. |
| `-tryCount` | `int` | `3` | How many typed addresses may be refused. |

```powershell
$addresses = Resolve-MailboxAddress -user $user -setting $setting -suffixes $nameSuffixes
```

#### New-MailboxEntry

Builds one account entry for the run record. Every username asked about gets exactly one.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-logonName` | `string` | Required | The username asked about. Not called -username, which is the script's own parameter. |
| `-outcome` | `string` | Required | created, x400Added, skipped, failed or notFound. A fixed list, so a typo fails here. Allowed: `created`, `x400Added`, `skipped`, `failed`, `notFound`. |
| `-displayName` | `string` | `''` | The account's display name. |
| `-site` | `string` | `''` | The site whose mail settings were used. |
| `-smtp` | `string` | `''` | The primary SMTP address. |
| `-x400` | `string` | `''` | The X400 address set by this run. |
| `-database` | `string` | `''` | The mailbox database. |
| `-detail` | `string` | `''` | Why, for skipped, failed and notFound entries. |
| `-errorDetail` | `object` | `$null` | The Get-ErrorDetail record, for failures. |

```powershell
$userRecord += New-MailboxEntry -logonName 'doe3' -outcome 'notFound' -detail 'no account with that logon name'
```

### Sync-ADGroups

`Scripts\ActiveDirectory\Sync-ADGroups.ps1`

Puts each user at a site into the department group and the role group that match their AD department and job title.

Rules come from rbacGroupings.json, per site. It reads the site's normal search (searchOU in environment.json) and skips the search scopes there that rbacGroupings.json's global.exclude names (service, admin, test ...; contractors are grouped). Two scopes:

```text
departments  each user's department -> its department group (departmentPrefix). A department
             with no rule goes to the site's ungrouped department group.
roles        each user's job title -> its role group (rolePrefix): one role per person. A title
             with no rule goes to the site's ungrouped role group. A blank title, or one matching
             employeeStandardizations.json's ignoreTitles (service accounts ...), is left alone.
             Roles need employeeStandardizations.json when employeeStandardizations is on in
             environment.json (the run stops without it); off, the file isn't read. Role groups
             in unmanagedRoleGroups (the GLBL groups) are never added to or removed from.
```

Contacts are grouped too when the site's groupContacts is true. The rules are checked before anything else: a missing or misspelled rule list, or a rule without its two values, stops the run with every problem listed and nothing changed (it would otherwise send everyone to the ungrouped group). A user is added to the new group before leaving the old one. The first add or remove that fails stops the run, because a failed change to AD needs looking at straight away. A group that doesn't exist in AD is a warning, and its people are skipped. Every run, including one that stopped, writes a JSON record of its changes under Logs\ActiveDirectory\Sync-ADGroups: one item per change, with outcome 'done', or 'failed' for the change it stopped on. It is rewritten after every change, so a killed run still leaves one.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-site` | `string` | — | Site code to process (one at a time). Omit to be prompted; required when run unattended. |
| `-scope` | `string` | `'all'` | departments, roles or all (the default). A site with no roles and no rolePrefix in rbacGroupings.json skips the roles scope under 'all'; one with a rolePrefix but no roles stops. Allowed: `departments`, `roles`, `all`. |

```powershell
.\Sync-ADGroups.ps1 -site HQ
.\Sync-ADGroups.ps1 -site HQ -scope roles -WhatIf
# Shows every role group change it would make, without making it. The run record is written
# with whatIf true and '(WhatIf)' in its name.
Get-Content '<record>.json' | ConvertFrom-Json | Select-Object -ExpandProperty items | Format-Table
# Reads a run record's changes back as a table.
```

**Helper functions inside Sync-ADGroups** (not callable from outside the script):

#### Get-SiteProfile

Gathers one site's OU and grouping rules; $null if the site isn't defined.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-siteCode` | `string` | Required | The site code, such as 'HQ'. |
| `-config` | `hashtable` | Required | The loaded environment and rbacGroupings configs, from Get-ToolkitConfig. |

```powershell
$siteConfig = Get-SiteProfile -siteCode 'HQ' -config $config
```

### Sync-ADPlacement

`Scripts\ActiveDirectory\Sync-ADPlacement.ps1`

Moves each user and contact at a site into the OU of their department.

Each standard department in employeeStandardizations.json has an OU: a path under the site's users OU, where {company} stands for the person's company OU (from their AD company attribute). Everyone under the users OU is checked; anyone elsewhere is moved there. Left alone, and counted:

- disabled users, and the search scopes (environment.json) that settings.placement.exclude names (service, admin, test, ras, terminated ...; contractors are placed);
- a department that isn't a standard one or alias (listed in the record), or a blank one;
- a department OU that needs a company the account doesn't have, or doesn't exist in AD.

Contacts go to settings.placement.contactOU when that is set. The first move that fails stops the run. Meant to run on a schedule (Update-ADEmployee already places the accounts it creates). With employee standardizations off (employeeStandardizations in environment.json), or on with no employeeStandardizations.json, it stops before reading AD. Every run writes a JSON record (toolkit.json runRecords): one item per move (outcome 'done') and per person left in place (outcome 'leftInPlace', with the reason), so the record names who needs a department or an OU fixed. The console lists both; the warnings sum the reasons.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-site` | `string` | — | Site code to process (one at a time). Omit to be prompted; required when run unattended. |

```powershell
.\Sync-ADPlacement.ps1 -site HQ -WhatIf
# Lists every move it would make, without making it. The record is written with whatIf true and
# '(WhatIf)' in its name.
.\Sync-ADPlacement.ps1 -site HQ
```

### Update-ADEmployee

`Scripts\ActiveDirectory\Update-ADEmployee.ps1`

Updates Active Directory users and contacts from a spreadsheet, and optionally creates accounts for anyone in the sheet who is not yet in AD.

Which sheet columns are read, how they're normalised and which attributes they write come from attributes.json (update blocks); target OUs and username schemes from accounts.json; site and company facts from environment.json. Job titles are checked against their site's standard titles in employeeStandardizations.json (when employeeStandardizations is on in environment.json; on with no file, the run stops before anything changes): an alias becomes the standard title, the description comes from there (never the sheet), and an unknown title, or no title on a new account, holds the row (settings.onUnknown). With employee standardizations off (employeeStandardizations in environment.json, or -ignoreStandards) titles and departments are written as sent, with no description from there and no placement by department. Changes are written row by row, then summarised in a grid (accounts.json changeSummary) and in a JSON run record under Logs\ActiveDirectory\Update-ADEmployee. Periods are removed from names, so 'Doe Sr., John' is written and matched as 'Doe Sr, John'. A row finds its user or contact by accounts.json input.matchKey: displayName (the default: the Employee column), employeeID (the Employee ID column) or objectGUID (the Object GUID column, as the IT reports export it). The key's column is never written on an update, only when an account is created. With employeeID or objectGUID the Employee column is optional: a matched row is labelled with AD's name, and a different name in the sheet is warned about, never written. A row with no key is skipped; a row whose key no account has is held, not created, when an account has its name (that account's key is empty or different) or when it has no name (a new account needs one); objectGUID never creates. Every account created or changed gets the provenance stamp from attributes.json. A cell holding accounts.json input.clearToken ('`<clear>`') clears that attribute on an update; a blank cell never changes anything. A cell holding an Excel error (#N/A, #VALUE! ...) or a date in a column that isn't a date is skipped with a warning. A match key on more than one row is held on every one of them and reported as an error, since the sheet can't say which row is right. If the domain controller stops answering, the run stops at that row instead of failing every row after it.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-sheet` | `string` | — | Sheet name (no extension) in the configured Updates folder. Omit to be prompted. |
| `-worksheet` | `string` | — | The workbook tab to read (alias -tab). Omit, and a workbook with more than one tab asks which; one with a single tab reads it. Ignored for a CSV. |
| `-grid` | `switch` | Off | Show the change summary in the Out-GridView window even when accounts.json's changeSummary says otherwise. |
| `-noCreate` | `switch` | Off | Skip the account-creation prompt entirely. Updates only. |
| `-includeAttributes` | `switch` | Off | Also write the attributes.json entries tagged update.when 'includeAttributes' (Office, Postal Code, Home Drive, Email Hidden? ...), for updates and new accounts alike. Every sheet column no update entry reads is listed. Without it, the columns that need it are listed and not written. Email is never written, with or without it (with it, the Email column is listed as having no update entry). |
| `-createMailbox` | `switch` | Off | Give every user this run creates a mailbox, by running New-UserMailbox.ps1 for them in this window once the creation pass is done (alias -mail). The same as answering 'U -mail' at the creation prompt. Contacts get none. A failed mailbox is a warning and never undoes the update or the creation; the mailbox run writes its own record, and this run's record keeps its exit code and record path. Under -WhatIf the users who would get one are listed. |
| `-ignoreStandards` | `switch` | Off | Employee standardizations off for this whole run, whatever environment.json says: titles and departments are written as sent (no alias swap, nothing held for an unknown or missing title), no description comes from there, and new accounts go to their company OU without moving anyone else. For loading service and test accounts. The run record's inputs say standardizations were off by the switch. |

```powershell
.\Update-ADEmployee.ps1
.\Update-ADEmployee.ps1 -sheet 'September Changes' -grid
.\Update-ADEmployee.ps1 -sheet 'September Changes' -WhatIf
# Reads everything and shows what would be updated or created, without changing AD or asking for
# passwords. The run record is written with whatIf true and '(WhatIf)' in its name.
.\Update-ADEmployee.ps1 -sheet 'Office Moves' -includeAttributes -WhatIf
# Shows what the sheet's Office, Postal Code or other includeAttributes columns would change.
.\Update-ADEmployee.ps1 -sheet 'New Hires' -mail
# Creates the new users (answer U at the prompt), then gives each one a mailbox.
.\Update-ADEmployee.ps1 -sheet 'Service Accounts' -ignoreStandards
# Loads accounts whose titles and departments aren't standard ones, without holding them or placing them.
```

**Helper functions inside Update-ADEmployee** (not callable from outside the script):

#### Select-UpdateSheet

Lists the newest sheets in the Updates folder and lets the operator pick one.

Takes a number from the list, a name (wildcards and partial names work, across the whole folder), or Enter for the newest file. No age cut-off, so last week's sheet stays visible.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-folder` | `string` | Required | The Updates folder. |
| `-extensions` | `string[]` | Required | File extensions to list, such as '.xlsx' and '.csv'. |
| `-recentCount` | `int` | `3` | How many of the newest files to list. |
| `-tryCount` | `int` | `3` | How many unusable answers are allowed. |

```powershell
$filePath = Select-UpdateSheet -folder $updatesFolder -extensions '.xlsx', '.csv' -recentCount 5
```

#### Select-SheetTab

Works out which tab of a workbook to read, asking when there's more than one.

A tab named on the command line must exist (any case). Otherwise a single tab is read, and with several the tabs are listed and the operator picks one by number or name: a workbook with a tab per month would otherwise be read from its first, oldest tab. There's no default, so Enter alone doesn't pick one.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-path` | `string` | Required | The workbook's full path. |
| `-worksheet` | `string` | — | The tab named on the command line, if any. |
| `-tryCount` | `int` | `3` | How many unusable answers are allowed. |

```powershell
$worksheetName = Select-SheetTab -path $filePath -worksheet $worksheet
```

#### Import-EmployeeSheet

Loads the update sheet (Excel or CSV) and normalises every header and value.

Trims everything, renames a column named by an entry's update.aliases in attributes.json to that entry's header ('Division' read as 'Company'), and applies each entry's update.normalize: date columns are parsed and written in the entry's dateFormat (Excel often stores dates as serial numbers), upper and lower change the case, noPeriods (the names) removes periods, and boolean takes true or false only. Two columns for one entry stop the import, before any change. A CSV is read as UTF-8 when its bytes are valid UTF-8, and as Windows-1252 (Excel's plain "CSV") otherwise, the same on Windows PowerShell 5.1 and PowerShell 7; every text value is put in one Unicode form (NFC), as the AD index's names are. A cell holding the clear token (any case) is left blank on the row and its column is listed in the row's _clear note, so every check reads it as 'no change' and only the write clears it. In a column the map reads, an Excel error (#N/A from a lookup) and a date-formatted cell in a column that isn't a date (Excel turning '1-2' into a date) are skipped with a warning, never written. The workbook is read through its own EPPlus package for that, opened by literal path so a name holding [ or ] reads; the file is never changed.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-path` | `string` | Required | The sheet's full path. |
| `-attributeMap` | `object` | Required | The map from Get-AttributeMap. |
| `-worksheet` | `string` | — | The workbook tab to read (from Select-SheetTab). Empty: the first. Not used for a CSV. |
| `-matchAttributeNames` | `switch` | Off | Also read a column named after an entry's AD attribute as that entry ('ipPhone' read as 'Extension'). accounts.json input.matchAttributeNames. |
| `-clearToken` | `string` | — | The cell text that clears an attribute (accounts.json input.clearToken). Empty: none. |
| `-matchColumn` | `string` | — | The header rows are matched on (accounts.json input.matchKey); the sheet must have it. Empty: the update.required entry's (Employee). Warnings name a row by its Employee cell when the sheet has one. |

```powershell
$fileData = Import-EmployeeSheet -path $filePath -attributeMap $attributeMap -clearToken '<clear>'
```

#### Get-UpdateProperties

Builds the AD attributes to write for one sheet row.

Writes every attributes.json entry whose update.when is 'always' (and 'includeAttributes' with that switch), from its column. A lookup turns the sheet's value into what AD stores: managerDN resolves a display name to a DN, companyName a company code to its name, and jobTitle adds the standard title's description (employeeStandardizations.json, checked before the pass). Blank cells are skipped, never written; true and false stay booleans. A column in the row's _clear note (the clear token) gives its attribute a $null value, meaning clear it; a cleared job title clears the description with it. Get-NewAccountAttributes drops those, so creation ignores them. The match key's attribute (-matchAttribute) is left out: an update never changes it.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-employee` | `object` | Required | One normalised sheet row. |
| `-attributeMap` | `object` | Required | The map from Get-AttributeMap. |
| `-companies` | `hashtable` | Required | The lookups from Get-CompanyLookup. |
| `-includeAttributes` | `switch` | Off | Also write the entries tagged 'includeAttributes'. |
| `-userIndex` | `hashtable` | — | The run's user index (Get-ADAccountIndex), where a manager's name is looked up first. |
| `-userOU` | `string` | — | The DN of the OU the account is in, or will be created in; picks between managers with the same name (Resolve-ManagerDN). |
| `-matchAttribute` | `string` | — | The attribute rows are matched on (accounts.json input.matchKey); never written. Left empty when an account is created, so a new account gets its key. |

```powershell
$updateProperties = Get-UpdateProperties -employee $employee -attributeMap $attributeMap -companies $companies
```

#### Get-NewAccountAttributes

Builds the full attribute set for a new user or contact.

The row's attributes (Get-UpdateProperties), plus the name parts, the site's address attributes (a value from the sheet wins) and the creation stamp from attributes.json. Empty values are dropped.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-employee` | `object` | Required | One normalised sheet row. |
| `-nameParts` | `hashtable` | Required | @{ sn; givenName } split from the display name. |
| `-siteDetails` | `object` | — | The address properties from Get-SiteDetails, or $null. Each is written to the attribute of the attributes.json entry with the same key (city -> l); a property with no such entry is not written. |
| `-attributeMap` | `object` | Required | The map from Get-AttributeMap. |
| `-companies` | `hashtable` | Required | The lookups from Get-CompanyLookup. |
| `-includeAttributes` | `switch` | Off | Also write the entries tagged 'includeAttributes'. |
| `-userIndex` | `hashtable` | — | The run's user index, handed to Get-UpdateProperties for the manager lookup. |
| `-userOU` | `string` | — | The OU the account will be created in, handed to Get-UpdateProperties for the manager lookup. |

```powershell
$accountParams = Get-NewAccountAttributes -employee $row -nameParts $nameParts -siteDetails $siteDetails -attributeMap $attributeMap -companies $companies
```

#### Compare-Properties

Lists the attributes that differ between what AD holds and what is about to be written.

Case counts: 'lube tech' in AD and 'Lube Tech' in the sheet is a change, so a corrected capital letter is written.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-oldProperties` | `hashtable` | — | Current values from AD. |
| `-newProperties` | `hashtable` | — | Values about to be written. |
| `-employeeName` | `string` | — | Added to each change, for the console table. |

```powershell
$changes = @(Compare-Properties -oldProperties $currentValues -newProperties $updateProperties -employeeName 'Doe, John')
```

#### New-EmployeeRecord

Builds one employee entry for the run record. Every sheet row gets exactly one.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-employee` | `string` | Required | The display name, or empty for a blank row. |
| `-outcome` | `string` | Required | updated, noChange, created, notFound, failed or skipped. A fixed list, so a typo fails here instead of becoming a new category in the record. Allowed: `updated`, `noChange`, `created`, `notFound`, `failed`, `skipped`. |
| `-type` | `string` | `''` | 'user', 'contact' or empty. Allowed: ``, `user`, `contact`. |
| `-detail` | `string` | `''` | Why, for skipped, failed and notFound rows. |
| `-username` | `string` | `''` | The new account's logon name, for created users. |
| `-changes` | `object` | `@()` | The attribute changes. Pass a plain array, not a List (a stored List breaks with 'Argument types do not match'). |

```powershell
$employeeRecord += New-EmployeeRecord -employee 'Doe, John' -outcome 'noChange' -type 'user'
```

#### Show-ChangeSummary

Shows what the run changed, one row per person: in an Out-GridView window, as a list in this window, or not at all.

For the operator's eyes only, built from the run record's items; the record keeps every change as it was written. One column per attribute that changed for anyone, named by its attributes.json header and in that file's order; entries with "summary": false are left out. An update reads 'old → new', a new account shows its values, a manager shows as a name rather than a DN. OU is where a new account was created, or an updated account's move. Rows with nothing to show (no change, held, skipped) are left out.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-items` | `array` | — | The run record's employee entries (New-EmployeeRecord), with their changes, placement and OU. |
| `-attributeMap` | `object` | Required | From Get-AttributeMap. |
| `-view` | `string` | `'grid'` | grid, table or none (accounts.json changeSummary). table prints one block per person, filled cells only. Allowed: `grid`, `table`, `none`. |

```powershell
Show-ChangeSummary -items $employeeRecord -attributeMap $attributeMap -view 'grid'
```

## Module ITAT.ActiveDirectory.Core

`Modules\ITAT.ActiveDirectory.Core\` · 21 exported, 3 private

| Function | Exported | Purpose |
|---|---|---|
| [Connect-DomainController](#connect-domaincontroller) | Yes | Finds a domain controller that answers, and has every AD command in the run use it. |
| [Get-CompanyLookup](#get-companylookup) | Yes | Builds the company code, name and OU lookups from environment.json. |
| [Get-ADAccountIndex](#get-adaccountindex) | Yes | Indexes every user and contact under baseOU by displayName, and by a match key, in two AD queries. |
| [ConvertTo-MatchKey](#convertto-matchkey) | Yes | One match-key value in the form both the sheet and AD are compared in. |
| [Get-NameFromDN](#get-namefromdn) | Yes | Pulls the name out of a DN, so a manager outside the index shows as 'Doe, John' not a DN. |
| [Get-OUPath](#get-oupath) | Yes | Shows a DN's first four OUs as 'users > parentOU > ...', to tell duplicate names apart. |
| [Resolve-ManagerDN](#resolve-managerdn) | Yes | Turns a manager's display name into a DN, picking between duplicates. |
| [Get-SiteDetails](#get-sitedetails) | Yes | Returns the address and location properties for a company code. |
| [Get-AttributeMap](#get-attributemap) | Yes | Loads attributes.json: every attribute the toolkit updates, carries, stamps or reports, checked once. |
| [Get-Standardizations](#get-standardizations) | Yes | Loads the standardizations: today the employee standards (employeeStandardizations.json), checked once. |
| [Resolve-Standardization](#resolve-standardization) | Yes | Checks one job title or department against a site's standard list. |
| [Resolve-PlacementOU](#resolve-placementou) | Yes | Works out the OU a person belongs in from their standard department, and checks it exists. |
| [Resolve-AccountPlacement](#resolve-accountplacement) | Yes | Decides whether one AD account sits in its department's OU. Nothing is changed in AD. |
| [Get-ScopeRules](#get-scoperules) | Yes | Builds one site's rules for a set of search scopes from environment.json. |
| [Get-ADReportContext](#get-adreportcontext) | Yes | Builds everything a report run needs, once: columns, AD properties, lookups, search scopes. |
| [Get-ADReportData](#get-adreportdata) | Yes | Queries one site and returns finished report rows. |
| [Get-ADReportRow](#get-adreportrow) | No | Turns one AD object into one ordered report row. |
| [Get-ADReportCalculation](#get-adreportcalculation) | No | Works out one named calculation for one AD object. |
| [Test-PasswordPolicy](#test-passwordpolicy) | No | Checks a password against the domain policy and returns the reasons it fails. |
| [Read-ValidatedPassword](#read-validatedpassword) | Yes | Gets a password for a new account that meets the domain policy: typed, or generated. |
| [Expand-NameTemplate](#expand-nametemplate) | Yes | Fills {sn}, {givenName} and {token:N} placeholders in a name template. |
| [Resolve-NewUsername](#resolve-newusername) | Yes | Works out a new user's logon name and has the operator approve it. |
| [Resolve-NewAccountFlags](#resolve-newaccountflags) | Yes | Works out a new account's AD flags: the account type's options over the newAccount defaults. |
| [Resolve-NewUserPlan](#resolve-newuserplan) | Yes | Works out everything a new user needs before it's created: username, password and AD flags. |

### Connect-DomainController

Finds a domain controller that answers, and has every AD command in the run use it.

Tries environment.json's domainControllers in order; with none listed, the one Windows picks (DNS, the nearest in the AD site), then once more with a fresh lookup if that one is silent. A DC answers when its AD Web Services port (9389, what the AD module talks to) accepts a connection within dcTimeoutSeconds (environment.json; default 5). Without this, a missing network shows as the first AD command waiting AD Web Services' full 2 minutes. The DC that answers becomes the -Server of every AD command, in this module and in the calling script (through PSDefaultParameterValues), so an account created and then read back or moved is always on the same DC. Nothing answering throws, before anything is read or changed.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-config` | `hashtable` | Required | Hashtable from Get-ToolkitConfig with an 'environment' key. |
| `-domainController` | `string` | — | Use this DC (a caller's, such as Update-ADEmployee handing its own to New-UserMailbox) instead of the list. Still checked. |

```powershell
$domainController = Connect-DomainController -config $config
```

### Get-CompanyLookup

Builds the company code, name and OU lookups from environment.json.

Returns three hashtables:

```text
codeToName   HQ01 -> 'Example Fiber LLC'       (what AD stores in 'company')
nameToCode   'Example Fiber LLC' -> HQ01       (what reports show)
codeToOU     HQ01 -> full DN of the target OU  (<company.ou>,<site.usersOU>,<baseOU>)
```

codeToOU needs each company's 'site' key.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-config` | `hashtable` | Required | Hashtable from Get-ToolkitConfig with an 'environment' key. |

```powershell
$companies = Get-CompanyLookup -config $config
$companies.codeToOU['HQ01']
```

### Get-ADAccountIndex

Indexes every user and contact under baseOU by displayName, and by a match key, in two AD queries.

Each name maps to every account carrying it, so a .Count above 1 means a duplicate name. Keys ignore periods ('Doe Sr, John' finds 'Doe Sr., John'), because the toolkit writes names without them; look names up with their periods removed. keyUsers and keyContacts index the same accounts by -matchKey: for displayName they are the name indexes; for employeeID or objectGUID each value (ConvertTo-MatchKey form) maps to every account carrying it. An account without the value is left out of the key indexes only.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-config` | `hashtable` | Required | Hashtable from Get-ToolkitConfig with an 'environment' key. |
| `-properties` | `string[]` | `@()` | Extra AD properties to load on each account, beyond DisplayName, SamAccountName and DN. |
| `-matchKey` | `string` | `'displayName'` | displayName (the default), employeeID or objectGUID: accounts.json input.matchKey. Allowed: `displayName`, `employeeID`, `objectGUID`. |

```powershell
$index = Get-ADAccountIndex -config $config
$index.users['Smith, John'].Count
$index = Get-ADAccountIndex -config $config -matchKey 'employeeID'
$index.keyUsers['10234']
```

### ConvertTo-MatchKey

One match-key value in the form both the sheet and AD are compared in.

employeeID: trimmed text, compared exactly (leading zeros kept; a hashtable lookup ignores case). objectGUID: AD's own form, so braces and case don't matter; text that isn't a GUID comes back trimmed and finds nothing. displayName: periods dropped, one Unicode form, as the name index. Blank comes back as an empty string.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-matchKey` | `string` | Required | displayName, employeeID or objectGUID. |
| `-value` | `object` | — | A sheet cell or an AD value (a [guid] for objectGUID). |

```powershell
ConvertTo-MatchKey -matchKey 'objectGUID' -value '{3F2504E0-4F89-11D3-9A0C-0305E82C3301}'
```

### Get-NameFromDN

Pulls the name out of a DN, so a manager outside the index shows as 'Doe, John' not a DN.

Can't simply split on commas: AD escapes the comma inside 'Last, First' as '\,'.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-distinguishedName` | `string` | — | The DN to read. Anything that isn't a DN comes back unchanged. |

```powershell
Get-NameFromDN 'CN=Doe\, John,OU=users,DC=example,DC=com'
```

### Get-OUPath

Shows a DN's first four OUs as 'users > parentOU > ...', to tell duplicate names apart.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-distinguishedName` | `string` | — | The DN to shorten. |

```powershell
Get-OUPath $user.DistinguishedName
```

### Resolve-ManagerDN

Turns a manager's display name into a DN, picking between duplicates.

With -userIndex the name is looked up there first: its keys ignore periods, as row matching does ('Doe Jr, Bob' finds 'Doe Jr., Bob'), and it costs no AD query. A name not in it (a manager outside baseOU, such as corporate, or one created earlier in the run) is searched for in the whole domain; an AD error there is thrown, not read as 'not found'. One match is returned as-is. With duplicates and environment.json's matchNearestManager true, the one sharing the most OU levels with the user (counted down from the domain root) is picked. A tie, the setting false or missing, or no -userOU asks the operator; a tie offers only the tied managers.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-managerName` | `string` | Required | The manager's display name, as in the sheet. |
| `-userOU` | `string` | — | The DN of the OU the user is in, or will be created in. Used only to pick between duplicates. |
| `-userIndex` | `hashtable` | — | The run's user index from Get-ADAccountIndex. Without it, AD is searched every time. |
| `-config` | `hashtable` | — | Pre-loaded config from Get-ToolkitConfig (environment). Without it environment.json is read, and only when there are duplicates. |

```powershell
Resolve-ManagerDN -managerName 'Doe, John' -userOU 'OU=HQ01,OU=Users,OU=HQ,DC=example,DC=com' -userIndex $userIndex
```

### Get-SiteDetails

Returns the address and location properties for a company code.

Starts from the site's 'properties' in environment.json, then applies the site's 'companyOverrides' for that company. Keys come back exactly as named in the JSON. The site is the company's own 'site' key, never guessed: a company that isn't in environment.json, or has no site, gets a warning and $null.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-companyCode` | `string` | Required | Company code as in environment.json, such as 'HQ01'. |
| `-config` | `hashtable` | — | Pre-loaded config from Get-ToolkitConfig. Pass it in loops so the JSON isn't re-read per user. |

```powershell
(Get-SiteDetails -companyCode 'CL17').street
```

### Get-AttributeMap

Loads attributes.json: every attribute the toolkit updates, carries, stamps or reports, checked once.

Returns 'entries' (key -> entry, in file order, keys ignoring case) and 'stamps' (action -> attribute -> text, already expanded). Each entry has its report column worked out (header, source, format, isDate, isNumber, align, width, replace, conditionalFormat), so every entry can be reported. summary is false for an entry Update-ADEmployee's change summary leaves out. Anything wrong in the file - a summary that isn't true or false, an unknown when, normalize, lookup, calc, stamp action or named conditional format, a date without its format, a report number that isn't true or false or is also a date, two entries claiming one sheet name or updating one attribute, an update to a stamped attribute, or not exactly one required column - stops here with every problem listed, before a script touches AD.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-config` | `hashtable` | Required | Hashtable from Get-ToolkitConfig with an 'attributes' key. |

```powershell
$attributeMap = Get-AttributeMap -config $config
$attributeMap.entries['hired'].update.dateFormat
```

### Get-Standardizations

Loads the standardizations: today the employee standards (employeeStandardizations.json), checked once.

Today this reads only the employee standards: each site's standard job titles and departments. The name is broader on purpose: other standards a site sets (group name prefixes and suffixes, computer locations ...) can be added here later. Returns 'enabled', 'onUnknown' (hold or write), 'ignoreTitles' and 'protectedDescriptions' (regular expressions), 'placement' (settings.placement: placeNewAccounts, placeUpdatedAccounts, contactOU, exclude) and 'sites': site code -> @{ title = @{ standardFor; descriptionFor }; department = @{ standardFor; ouFor } }. standardFor maps a matching key (any case, repeated spaces ignored) of a standard name or alias to the standard name. A site with no titles (or no departments) doesn't check them. The switch is employeeStandardizations in environment.json; a missing key is off. On: the file must exist, or this stops the run before anything changes, so a run never goes ahead without the standards it was set up for. Off: the file isn't read, present or not, so a file dropped in untested changes nothing until the switch is turned on. -ignoreStandards turns them off for one run , but the file is still required and its ignoreTitles and protectedDescriptions still apply. Off (either way): enabled is false, sites is empty and both placement flags are false, so nothing is standardized or placed by department. Anything wrong in a file that is read - an unknown onUnknown, a pattern that isn't a valid regular expression, a title without a description, or one name used twice in a site - stops here with every problem listed, before a script touches AD.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-config` | `hashtable` | Required | Hashtable from Get-ToolkitConfig, with 'environment' and, when the file exists, 'employeeStandardizations' (scripts ask for it with -optional). |
| `-ignoreStandards` | `switch` | Off | Off for this run, whatever the switch says (Update-ADEmployee's switch). |

```powershell
$standards = Get-Standardizations -config $config
$standards = Get-Standardizations -config $config -ignoreStandards:$ignoreStandards
```

### Resolve-Standardization

Checks one job title or department against a site's standard list.

Returns status, value and detail (a title's description, a department's OU path):

```text
standard   the value is a standard name
alias      an alias of a standard name; value is the standard one
unknown    not in the site's list; value is as sent, no detail
ignored    a title matching settings.ignoreTitles (service accounts, SYSTEM ...) and not listed
unchecked  no site, or the site has no list of this kind
```

Matching ignores case and repeated spaces.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-standards` | `object` | Required | From Get-Standardizations. |
| `-kind` | `string` | Required | title or department. Allowed: `title`, `department`. |
| `-site` | `string` | — | The site code (HQ), or empty when it couldn't be worked out. |
| `-value` | `string` | Required | The title or department as sent. |

```powershell
$check = Resolve-Standardization -standards $standards -kind 'title' -site 'HQ' -value 'Lube Tech'
```

### Resolve-PlacementOU

Works out the OU a person belongs in from their standard department, and checks it exists.

A department's 'ou' in employeeStandardizations.json is a path under the site's users OU, where {company} stands for the person's company OU (environment.json companies.{code}.ou). A contact goes to settings.placement.contactOU instead when that is set: a path under the site's OU, {company} allowed. Returns dn (or $null) and reason (why there's no DN: no OU for the department, no company where {company} needs one, or an OU that doesn't exist in AD). An OU is looked up in AD once per session.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-standards` | `object` | Required | From Get-Standardizations. |
| `-environment` | `object` | Required | The environment.json config. |
| `-site` | `string` | Required | The site code. |
| `-department` | `string` | Required | The standard department. |
| `-companyCode` | `string` | — | The person's company code, or empty. |
| `-contact` | `switch` | Off | The object is a contact. |

```powershell
$placement = Resolve-PlacementOU -standards $standards -environment $config['environment'] -site 'HQ' -department 'Production, Line 1' -companyCode 'HQ01'
```

### Resolve-AccountPlacement

Decides whether one AD account sits in its department's OU. Nothing is changed in AD.

The one check behind Sync-ADPlacement and the placement of updated accounts in Update-ADEmployee. status is one of:

```text
excluded     a disabled user, or an account a skipped search scope matches (-skipRules)
leftInPlace  no department, a department that isn't a standard one or alias, or no OU for it
             (no company OU, an OU that doesn't exist): reason says which
placed       already in its department's OU
move         not in it: from and to are the current and target OU
```

The department and company code default to the account's own (its AD department, and the code of its AD company name). Returns status, department (the standard one, or as sent when it isn't standard), from, to and reason.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-account` | `object` | Required | The user or contact from AD, with DistinguishedName, ObjectClass, and for a user Enabled and SamAccountName; Department and Company when no -department or -companyCode is given. |
| `-standards` | `object` | Required | From Get-Standardizations. |
| `-environment` | `object` | Required | The environment.json config. |
| `-site` | `string` | Required | The site code. |
| `-skipRules` | `object` | — | From Get-ScopeRules: the scopes left alone. $null skips nothing but disabled users. |
| `-nameToCode` | `hashtable` | `@{}` | Company name -> code, from Get-CompanyLookup. |
| `-department` | `string` | — | The department to place by (a sheet's), instead of the account's own. |
| `-companyCode` | `string` | — | The company code to place by, instead of the one from the account's company. |

```powershell
$placement = Resolve-AccountPlacement -account $user -standards $standards -environment $config['environment'] -site 'HQ' -skipRules $skipRules -nameToCode $companies.nameToCode
```

### Get-ScopeRules

Builds one site's rules for a set of search scopes from environment.json.

A search scope is a named set of accounts (service, admin, test, ras, terminated, contractors, sharedContacts ...), defined under environment.json's searchScopes (every site) and under each site's searchScopes; the two are combined. Each has 'users' (regular expressions, matched against the whole username) and 'ous' (DN pieces under the base OU, matched anywhere in the DN). -names picks the scopes; without it, every scope. An entry starting with 'OU=' is a raw OU, the full path with its site, and only counts when -site is that site. A name no part of the file defines stops the run, since a typo would otherwise match nobody. Returns names (as given), userRegex and ouRegex ($null when nothing applies), searchOUs (the matched OUs as full DNs, for searching them directly) and normalSearch (the site's searchOU as full DNs; the site's top OU when searchOU is empty).

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-config` | `hashtable` | Required | Hashtable from Get-ToolkitConfig with an 'environment' key. |
| `-site` | `string` | Required | The site code. |
| `-names` | `string[]` | — | Scope names or raw OUs. $null: every scope; an empty list: none. |

```powershell
$skipRules = Get-ScopeRules -config $config -site 'HQ' -names 'service', 'admin', 'test'
$keepRules = Get-ScopeRules -config $config -site 'HQ' -names 'terminated', 'OU=vra,OU=IT,OU=users,OU=parentOU'
```

### Get-ADReportContext

Builds everything a report run needs, once: columns, AD properties, lookups, search scopes.

Also builds the manager index with one AD query, instead of two lookups per row.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-config` | `hashtable` | Required | Hashtable from Get-ToolkitConfig with 'environment', 'reports' and 'attributes'. |
| `-reportProfile` | `string` | Required | Profile name from reports.json, such as 'hr' or 'diagnostic-it'. |
| `-sites` | `string[]` | Required | Site codes this run covers; only these get search scope rules built. |
| `-managerLevels` | `int` | `0` | How many levels of managers to show: Manager, Upper Manager, then Manager 3, Manager 4 ..., in place of the profile's manager columns (or at the end if it has none). 0 uses the profile's managerLevels, or its columns as listed. Capped by maxManagerLevels in reports.json defaults; without it, asking for levels stops the run. The levels after a chain ends show managerChainEnd (reports.json). |
| `-includeAttributes` | `string` | — | Extra columns, comma-separated: a column key from attributes.json (employee, manager, inOrgChart ...) or a raw LDAP attribute, each with an optional header in brackets: 'employee, ipPhone(Extension), whenCreated(Created)'. They follow the profile's columns. Raw attributes are checked against the AD schema first; a multi-value one is joined with '; '. With a profile other than defaults.customProfile, ' - Custom' is added to the file name. |

```powershell
$reportContext = Get-ADReportContext -config $config -reportProfile 'diagnostic-it' -sites @('HQ', 'BR')
$reportContext = Get-ADReportContext -config $config -reportProfile 'custom' -sites @('HQ') -includeAttributes 'employee, ipPhone(Extension)'
$reportContext = Get-ADReportContext -config $config -reportProfile 'hr' -sites @('HQ') -managerLevels 4
```

### Get-ADReportData

Queries one site and returns finished report rows.

One AD query per object type and branch; excluded objects are dropped and the rest go through Get-ADReportRow. No AD calls happen after this.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-context` | `hashtable` | Required | The context from Get-ADReportContext. |
| `-site` | `string` | Required | The site code to query. |

```powershell
$rows = Get-ADReportData -context $reportContext -site 'HQ'
```

### Get-ADReportRow

*Private: used only inside the module.*

Turns one AD object into one ordered report row.

Raw attributes are read off the object; 'calc:' columns go to Get-ADReportCalculation. The manager chain is worked out once per row because three calculations need it.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-adObject` | `object` | Required | The user or contact from AD. |
| `-context` | `hashtable` | Required | The context from Get-ADReportContext. |
| `-objectType` | `string` | Required | 'user' or 'contact'. |

```powershell
Get-ADReportRow -adObject $adObject -context $context -objectType 'user'
```

### Get-ADReportCalculation

*Private: used only inside the module.*

Works out one named calculation for one AD object.

One branch per entry in $script:reportCalculations.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-name` | `string` | Required | The calculation's name, without 'calc:'. |
| `-adObject` | `object` | Required | The user or contact from AD. |
| `-context` | `hashtable` | Required | The context from Get-ADReportContext. |
| `-objectType` | `string` | Required | 'user' or 'contact'. |
| `-managerInfo` | `hashtable` | `@{}` | The row's resolved manager chain, from Get-ADReportRow. |

```powershell
Get-ADReportCalculation -name 'inOrgChart' -adObject $adObject -context $context -objectType 'user' -managerInfo $managerInfo
```

### Test-PasswordPolicy

*Private: used only inside the module.*

Checks a password against the domain policy and returns the reasons it fails.

An empty result means it passes. Checks length and Windows complexity; history and minimum age don't apply to a new account. A custom password filter on the DCs can still reject it. The unmanaged copy of the plain text is zeroed afterwards; it never passes through a command, so PowerShell's module logging can't record it. The managed copy lasts until .NET clears it.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-password` | `System.Security.SecureString` | Required | The password to check. |
| `-policy` | `object` | — | The domain policy from Get-ADDefaultDomainPasswordPolicy, or $null to skip the checks. |
| `-displayName` | `string` | — | The account's display name; its 3+ character parts may not appear in the password. |
| `-samAccountName` | `string` | — | The logon name; it may not appear in the password. |

```powershell
$failures = Test-PasswordPolicy -password $securePassword -policy $policy -displayName 'Doe, John' -samAccountName 'doe1'
```

### Read-ValidatedPassword

Gets a password for a new account that meets the domain policy: typed, or generated.

Because it's checked here, New-ADUser won't reject it, so the account is created in one call. With -generateProfile nothing is asked: a password is made by New-RandomPassword, checked the same way (it may happen to contain the username) and made again on a miss. Nothing is printed: the caller shows a generated password once the account exists, so a failed creation never shows one. It is never logged.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-prompt` | `string` | Required | The question to show. |
| `-policy` | `object` | — | The domain policy from Get-ADDefaultDomainPasswordPolicy, or $null to skip the checks. |
| `-displayName` | `string` | — | The account's display name, for the complexity check. |
| `-samAccountName` | `string` | — | The logon name, for the complexity check. |
| `-tryCount` | `int` | `5` | How many failed attempts are allowed. |
| `-generateProfile` | `string` | — | A password profile in toolkit.json (such as 'activeDirectory') to generate from instead of asking. |
| `-reuseFor` | `string` | — | A name for a password shared by many accounts (an account type such as 'LTO', accounts.json accountTypes passwordPrompt 'batch'). The first call asks, once, with no confirmation; later calls with the same name return it without asking, after checking it against that account's own names. Kept in the module for the run only (each script reloads the module), never written anywhere. |

```powershell
$password = Read-ValidatedPassword -prompt "Password for 'doe1':" -policy $policy -displayName 'Doe, John' -samAccountName 'doe1'
$password = Read-ValidatedPassword -prompt "Password for 'doe1':" -policy $policy -displayName 'Doe, John' -samAccountName 'doe1' -generateProfile 'activeDirectory'
```

### Expand-NameTemplate

Fills {sn}, {givenName} and {token:N} placeholders in a name template.

Used for logon names (accounts.json) and email prefixes (exchange.json). Values lose their accents ('Accouñt' -> account, 'Müller' -> muller; ß, æ, ø, œ and ł spelled out) and are lower-cased and stripped of anything AD or SMTP rejects; literal characters such as '.' stay. {n} is left for Resolve-NewUsername. {sn} is the primary surname word: suffixes and words with no letters are dropped and the last word left wins ('Allen Doe' -> doe, 'Doe Sr.' -> doe, 'Account 1' -> account). AD's own sn keeps the full surname.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-template` | `string` | Required | The template, such as '{sn:7}{n}' or '{givenName:1}.{sn}'. |
| `-surname` | `string` | — | The surname part of the name. |
| `-givenName` | `string` | — | The given name. |
| `-suffixes` | `string[]` | `@()` | Suffixes to ignore when picking the surname word, such as 'Jr' and 'Sr'. |

```powershell
Expand-NameTemplate -template '{givenName:1}.{sn}' -surname 'Doe Sr.' -givenName 'John' -suffixes 'Jr', 'Sr'
```

### Resolve-NewUsername

Works out a new user's logon name and has the operator approve it.

A name from the sheet is used without a prompt if AD will take it and it's free. If it's taken or unusable (characters other than a-z, 0-9, '.', '_' and '-', or more than 20 characters), a warning says why and the template's name is offered instead. Otherwise the template is expanded and offered (Enter accepts). A typed name is held to the same rules. Typing a name that already starts with the template's prefix (such as 'hq-lto-') doesn't get the prefix twice. An AD error during the lookup stops, rather than reading as 'free'.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-displayName` | `string` | Required | The person's display name, shown at the prompt. |
| `-template` | `string` | Required | The username template, such as '{sn:7}{n}'. |
| `-sheetUsername` | `string` | — | A username supplied in the sheet, if any. |
| `-jobTitle` | `string` | — | Shown at the prompt so the operator can see why an account type's template was chosen. |
| `-surname` | `string` | — | The surname part of the name. |
| `-givenName` | `string` | — | The given name. |
| `-suffixes` | `string[]` | `@()` | Suffixes to ignore when picking the surname word. |
| `-tryCount` | `int` | `5` | How many rejected answers are allowed. |

```powershell
$username = Resolve-NewUsername -displayName 'Doe, John' -template '{sn:7}{n}' -surname 'Doe' -givenName 'John'
```

### Resolve-NewAccountFlags

Works out a new account's AD flags: the account type's options over the newAccount defaults.

Also guards a conflict AD refuses outright: ChangePasswordAtLogon can't be combined with CannotChangePassword or PasswordNeverExpires.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-accountsConfig` | `object` | Required | The accounts.json config. |
| `-accountType` | `object` | — | The matched accountTypes entry, or $null. |
| `-displayName` | `string` | — | The account's display name, for the warning when the guard steps in. |

```powershell
$flags = Resolve-NewAccountFlags -accountsConfig $accountsConfig -accountType $accountType -displayName 'Doe, John'
```

### Resolve-NewUserPlan

Works out everything a new user needs before it's created: username, password and AD flags.

Shared by Update-ADEmployee and Convert-ADAccount so the two can't drift. The first accounts.json accountTypes entry whose whenJobTitle matches the job title picks the username template, the password mode and the flags; with no match, username.default and the run's mode apply. The username is agreed at the prompt (Resolve-NewUsername). With no username agreed, it returns at once with only the account type filled in: no password is asked, and the caller decides what that means (Update skips the row, Convert stops). The password: an account type with its own passwordPrompt 'batch' asks once per run for every account of that type; otherwise a whole-run batchPassword is used when the caller has one; otherwise it's typed, or generated when the mode is 'generate'. It is never printed here: the caller shows a generated one once the account exists.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-accountsConfig` | `object` | Required | The accounts.json config. |
| `-displayName` | `string` | Required | The person's display name, shown at the prompts. |
| `-jobTitle` | `string` | — | The job title, matched against accountTypes whenJobTitle. |
| `-surname` | `string` | — | The surname, for the username template. |
| `-givenName` | `string` | — | The given name, for the username template. |
| `-sheetUsername` | `string` | — | A username supplied in the sheet, if any (Update-ADEmployee). |
| `-passwordMode` | `string` | — | The run's mode from newAccount.passwordPrompt: generate, perUser or batch. An account type's own passwordPrompt overrides it. |
| `-passwordProfileName` | `string` | — | The toolkit.json password profile used when the mode is 'generate'. |
| `-passwordPolicy` | `object` | — | The domain policy from Get-ADDefaultDomainPasswordPolicy, or $null to skip the checks. |
| `-batchPassword` | `System.Security.SecureString` | — | One password for every account in this run (Update-ADEmployee's batch mode), or $null. |
| `-skipPassword` | `switch` | Off | Asks for (or makes) no password: pass $WhatIfPreference, since a trial run creates nothing. |

```powershell
$plan = Resolve-NewUserPlan -accountsConfig $accountsConfig -displayName 'Doe, John' -jobTitle 'Operator' -surname 'Doe' -givenName 'John' -passwordMode 'perUser' -passwordProfileName 'activeDirectory' -passwordPolicy $policy
```

## Module ITAT.Global.Core

`Modules\ITAT.Global.Core\` · 15 exported, 2 private

| Function | Exported | Purpose |
|---|---|---|
| [Get-GlobalPaths](#get-globalpaths) | Yes | Returns the toolkit's main folders, worked out from where this module lives. |
| [Wait-BeforeExit](#wait-beforeexit) | Yes | Keeps a console window readable at the end of a run. Never throws, never exits. |
| [Initialize-ExternalModules](#initialize-externalmodules) | Yes | Imports the external modules a script needs, preferring the copy bundled in Dependencies. |
| [Show-ScriptBanner](#show-scriptbanner) | Yes | Clears the console and prints the script's name, the toolkit version, its purpose, author and contact. |
| [Write-Console](#write-console) | Yes | Writes a console line in the toolkit's one layout and color scheme. |
| [Get-ErrorDetail](#get-errordetail) | Yes | Turns a caught error into a flat record of what failed and where. Data only, no output. |
| [Write-ErrorReport](#write-errorreport) | Yes | Prints one report for a caught error: the main message, or the full detail. |
| [New-RunRecord](#new-runrecord) | Yes | Starts a run record with the top level every script's record shares. |
| [Resolve-ToolkitFolder](#resolve-toolkitfolder) | No | Makes sure a folder exists before something is written there; only creates it inside the toolkit. |
| [Export-JsonRecord](#export-jsonrecord) | Yes | Writes one record object to disk as readable JSON and returns the path. |
| [Get-ToolkitConfig](#get-toolkitconfig) | Yes | Loads a system's JSON config files into a hashtable keyed on file name, every string trimmed. |
| [Expand-PathToken](#expand-pathtoken) | Yes | Replaces {Token} placeholders in a string with real values. |
| [ConvertTo-DisplayPath](#convertto-displaypath) | Yes | Shortens a path for display, so the console shows 'Logs\...' instead of the full share path. |
| [ConvertTo-PlainText](#convertto-plaintext) | Yes | Spells text in plain letters, for names leaving AD for a system that has no accents. |
| [New-RandomPassword](#new-randompassword) | Yes | Generates a random password from a password profile in toolkit.json. |
| [ConvertTo-ExcelColumnLetter](#convertto-excelcolumnletter) | No | Turns a column number into Excel letters: 1 -> A, 27 -> AA. |
| [Export-ReportExcel](#export-reportexcel) | Yes | Writes one or more worksheets to an .xlsx file and formats them from a column spec. |

### Get-GlobalPaths

Returns the toolkit's main folders, worked out from where this module lives.

Every path is relative to the toolkit root, so a copy works from any folder or share. The names double as the {tokens} Expand-PathToken understands ({Configs}, {Logs}, {Data}, {Templates} ...).

| Parameter | Type | Default | Description |
|---|---|---|---|

```powershell
(Get-GlobalPaths).Logs
```

### Wait-BeforeExit

Keeps a console window readable at the end of a run. Never throws, never exits.

In VS Code or the ISE it returns at once (the window stays open anyway). In a console it pauses for a key or counts down. With -nonInteractive (scheduled runs) it never waits; with input redirected (no keyboard) it doesn't pause for a key either. Exit codes stay with the calling script.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-countdownSeconds` | `int` | `5` | Seconds to count down in a console window. 0 skips the countdown. |
| `-pause` | `switch` | Off | Wait for a key press instead of counting down. |
| `-nonInteractive` | `switch` | Off | Skip all waiting. Pass it for scheduled runs. |

```powershell
Wait-BeforeExit -countdownSeconds 5 -nonInteractive:$quiet
```

### Initialize-ExternalModules

Imports the external modules a script needs, preferring the copy bundled in Dependencies.

A module in Dependencies\{name}\ is imported from there, flat or in a version folder (the newest version folder wins), so every copy runs the version it was tested with. Anything not bundled (ActiveDirectory comes with RSAT) is imported by name. A module that can't load stops the run. Also sets this session's execution policy to Bypass, silently (process scope only).

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-modules` | `string[]` | `@('ImportExcel', 'ActiveDirectory')` | Names of the modules to import. |

```powershell
Initialize-ExternalModules -modules 'ImportExcel', 'ActiveDirectory'
```

### Show-ScriptBanner

Clears the console and prints the script's name, the toolkit version, its purpose, author and contact.

The version is the toolkit's (ITAT.Global.Core.psd1). The rest comes from the calling script's own header: .AUTHOR and .CONTACT in its PSScriptInfo block, and the first paragraph of its .SYNOPSIS.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-scriptPath` | `string` | Required | The calling script's full path. Pass $PSCommandPath. |
| `-quiet` | `switch` | Off | Print nothing. For scheduled runs. |

```powershell
Show-ScriptBanner -scriptPath $PSCommandPath -quiet:$quiet
```

### Write-Console

Writes a console line in the toolkit's one layout and color scheme.

Kinds and colors: section (DarkCyan, '--------- Text ---------' with a blank line either side), prompt (Cyan: the script waits on you), info (no color), detail (DarkGray: notes, paths), success (Green), warning (Yellow: held, left in place, WhatIf), error (Red). -verb makes an action line: two spaces, the verb padded to 10, then the text (a name), then -reason after the name padded to 24. -hold keeps a detail or warning line for its block instead of printing it: the next section header first prints the held lines as 'Notes' (detail) and 'Warnings' (warning), each line indented under its label. So a script reads its sheet and settings quietly, then shows everything worth knowing in two labelled groups. -deferred keeps a section header until a line is written under it, so a step with nothing to show prints no empty section; another section header first drops it.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-text` | `string` | `''` | The line, the section's name, or the name on an action line. |
| `-kind` | `string` | `'info'` | section, prompt, info (default), detail, success, warning or error. Allowed: `section`, `prompt`, `info`, `detail`, `success`, `warning`, `error`. |
| `-verb` | `string` | — | Makes an action line: updated, held, moved, failed ... |
| `-reason` | `string` | — | What follows the name on an action line. |
| `-hold` | `switch` | Off | Keep a detail or warning line for the Notes or Warnings block. |
| `-noNewline` | `switch` | Off | Leave the cursor on the line, as for a prompt answered on the same line. |
| `-deferred` | `switch` | Off | With -kind section: print the header only once a line is written under it. |

```powershell
Write-Console 'Updating Accounts' -kind section
Write-Console 'Updating Accounts' -kind section -deferred
Write-Console 'Doe, Jane' -verb 'updated' -reason '3 attributes' -kind success
Write-Console "Column 'Division' read as 'Company'." -kind detail -hold
```

### Get-ErrorDetail

Turns a caught error into a flat record of what failed and where. Data only, no output.

Write-ErrorReport prints these fields and JSON records store them, so both always agree. Fields: message, cause (the inner exception, where AD puts its own wording), type, target, scriptName, line, statement, stackTrace (one frame per item, innermost first).

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-errorRecord` | `System.Management.Automation.ErrorRecord` | Required | The $_ from a catch block. |

```powershell
$logRecord.error = Get-ErrorDetail -errorRecord $_
```

### Write-ErrorReport

Prints one report for a caught error: the main message, or the full detail.

Reads Get-ErrorDetail, so the console and any JSON record say the same thing. Empty fields are skipped. Presentation only: no throw, no exit, no Write-Error, and the exit code stays with the caller.

toolkit.json's consoleErrorDetail picks how much is shown. 'short': the heading, the context, the main message and a line saying the full detail is in the run record. 'full': also the inner exception, the target, the line and statement, and the error type. Full detail is shown anyway with -Verbose, when no record file exists yet to hold it, or when the setting can't be read or holds another value. The stack trace goes to Write-Verbose; -Verbose on the script doesn't reach a module, so callers forward it (see the example).

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-errorRecord` | `System.Management.Automation.ErrorRecord` | Required | The $_ from a catch block. |
| `-heading` | `string` | `'FAILED'` | Banner line, such as 'UPDATE FAILED'. |
| `-context` | `string` | — | Optional. What was being processed: the employee, the site, the sheet. |
| `-recordPath` | `string` | — | Optional. The run record this failure goes into. Without it, or before that file exists, the full detail is shown, since the record can't hold it. |

```powershell
Write-ErrorReport -errorRecord $_ -heading 'UPDATE FAILED' -context $who -recordPath $recordPath -Verbose:$verboseRequested
```

### New-RunRecord

Starts a run record with the top level every script's record shares.

script, version (the toolkit version), timestamp, executedBy, sites, result ('incomplete' until the script finishes it), whatIf, inputs, counts, items, warnings and error. Every property exists from the start, because a [PSCustomObject] can't gain properties later. The script fills in items (one per row, account or change, each with an outcome), warnings ({ item; category; message }), counts and the final result.

First, when toolkit.json sets recordRetentionDays, deletes the .json files under the Logs folder last written more than that many days ago (not for -WhatIf). Silent unless a file can't be deleted.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-scriptPath` | `string` | Required | The calling script. Pass $PSCommandPath. |
| `-sites` | `string[]` | `@()` | Site codes the run covers. The script can update them as it goes. |
| `-domainController` | `string` | — | The domain controller the run used (Connect-DomainController). |
| `-inputs` | `object` | `$null` | What the run was given (parameters, sheet, answers), as a [PSCustomObject]. |
| `-counts` | `object` | `$null` | The script's counters, as a [PSCustomObject]. |
| `-isWhatIf` | `switch` | Off | Marks a -WhatIf run, so the record reads as what would have happened. Old records are kept. |

```powershell
$runRecord = New-RunRecord -scriptPath $PSCommandPath -sites @('HQ') -inputs $inputs -counts $counts
```

### Resolve-ToolkitFolder

*Private: used only inside the module.*

Makes sure a folder exists before something is written there; only creates it inside the toolkit.

A missing folder inside the toolkit's own folders (Logs, Data ...) is created. Anything else, such as a share, is the operator's to fix, so it throws instead of creating it.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-folder` | `string` | Required | The folder about to be written to. |

```powershell
Resolve-ToolkitFolder -folder (Split-Path -Parent $path)
```

### Export-JsonRecord

Writes one record object to disk as readable JSON and returns the path.

Tries the write first, because the folder is nearly always there. Only when that fails and the folder is missing is the folder created (inside the toolkit only) and the write tried again. Windows PowerShell 5.1 escapes ' < > & as \u0027 and so on; only those four are turned back, because other escapes are needed for valid JSON.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-record` | `object` | Required | The record. Untyped on purpose: a [PSCustomObject] isn't an IDictionary. |
| `-path` | `string` | Required | Full destination path, with any {tokens} already expanded. |

```powershell
Export-JsonRecord -record $runRecord -path (Expand-PathToken -text $configuredPath) | Out-Null
```

### Get-ToolkitConfig

Loads a system's JSON config files into a hashtable keyed on file name, every string trimmed.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-system` | `string` | Required | Subfolder of Configurations to read, such as 'ActiveDirectory' or 'Global'. |
| `-configs` | `string[]` | — | Config names (without .json) to load. Omit to load every file in the folder. |
| `-optional` | `string[]` | — | Config names (without .json) loaded when their file exists and skipped without an error when it doesn't, such as 'employeeStandardizations'. Only used with -configs. |

```powershell
$config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'reports'
$config['reports'].profiles.hr
$config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment' -optional 'employeeStandardizations'
```

### Expand-PathToken

Replaces {Token} placeholders in a string with real values.

Every Get-GlobalPaths name is a token ({Configs}, {Logs}, {Data} ...), plus {date}, {time} and {username} (who is running it). {date} and {time} use toolkit.json's tokenFormats, or the format written in the token itself: {date:MM-dd-yy}, {time:HH-mm}. '/' and ':' in a format stay as typed. Matching is literal and ignores case, so paths containing '$' pass through untouched.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-text` | `string` | Required | The text holding {tokens}. |
| `-tokens` | `hashtable` | `@{}` | Extra tokens for this call, such as @{ site = 'HQ' }. They win over the built-in ones. |

```powershell
Expand-PathToken -text '{Data}\ActiveDirectory\{site} Report.xlsx' -tokens @{ site = 'HQ' }
Expand-PathToken -text 'Updated on {date:MM/dd/yyyy} by {username}'
```

### ConvertTo-DisplayPath

Shortens a path for display, so the console shows 'Logs\...' instead of the full share path.

Controlled by recordPathDisplay in Configurations\Global\toolkit.json:

```text
relative  a path inside the toolkit folder is shown relative to it (the default)
full      the whole path
none      returns $null, so the caller prints nothing
```

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-path` | `string` | Required | The full path to show. |

```powershell
$shownPath = ConvertTo-DisplayPath -path $recordPath
if ($shownPath) { Write-Console "Run record: $shownPath" -kind detail }
```

### ConvertTo-PlainText

Spells text in plain letters, for names leaving AD for a system that has no accents.

An accent is split from its letter and dropped ('Muñoz' -> munoz, 'Élodie' -> elodie); the few letters that don't split are spelled out (ß -> ss, æ -> ae, ø -> o, œ -> oe, ł -> l, capitals as capitals). Lower-cased unless -keepCase. Used for logon names and SMTP prefixes (lower case) and X400 addresses (capitals kept). Anything else is left for the caller to strip by its own rules.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-text` | `string` | — | The text to spell out. |
| `-keepCase` | `switch` | Off | Keep capitals as they are. |

```powershell
ConvertTo-PlainText -text 'Sæbø-Muñoz' -keepCase   # Saebo-Munoz
```

### New-RandomPassword

Generates a random password from a password profile in toolkit.json.

A profile names its length, its character sets and how many characters each set must give. The minimum is taken from every set, the rest is filled from all the sets together, and the result is shuffled. Every pick uses the cryptographic random generator, never Get-Random, with rejection sampling so no character is likelier than another. A profile's optional firstCharacterFrom lists the sets the first character must come from (activeDirectory: upper and lower, so a pasted password never starts like an Excel formula). One of those characters, picked at random, is swapped to the front, so every minimum still holds. Returns plain text for the caller to show once and convert; never log or record it.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-profileName` | `string` | Required | The profile under passwordProfiles in Configurations\Global\toolkit.json, such as 'activeDirectory'. Also -profile (not the parameter name: $profile is an automatic variable). Aliases: -profile. |

```powershell
$plainPassword = New-RandomPassword -profile 'activeDirectory'
```

### ConvertTo-ExcelColumnLetter

*Private: used only inside the module.*

Turns a column number into Excel letters: 1 -> A, 27 -> AA.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-columnIndex` | `int` | Required | The 1-based column number. |

```powershell
ConvertTo-ExcelColumnLetter 28
```

### Export-ReportExcel

Writes one or more worksheets to an .xlsx file and formats them from a column spec.

EPPlus only, so it runs on servers without Office. The workbook is written to a temp file beside the destination and then moved into place, so an open report is never left half-written.

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-sheets` | `hashtable[]` | Required | One hashtable per worksheet: @{ name = 'Headquarters'; tableName = 'HQ_DATA'; data = $rows } |
| `-path` | `string` | Required | Final .xlsx destination. |
| `-columnSpecs` | `hashtable[]` | — | One definition per column, in data order. Keys: header, format (an Excel number format, for date columns; every other value is written as text), align ('left', 'center', 'right'), width, conditionalFormat (list of @{ rule; value; background; font }). |
| `-excelOptions` | `object` | — | Workbook settings: headerBold, headerFontSize, headerCenter, autoSize, freezeTopRow, fontSize (data cells; the header keeps headerFontSize), boldColumns (column keys whose data cells are bold), and template (an .xlsx whose theme the report inherits; {tokens} are expanded). |
| `-readOnly` | `switch` | Off | Sets the read-only attribute after writing: people can open and save a copy, not overwrite it. |

```powershell
Export-ReportExcel -sheets $sheets -path $reportPath -columnSpecs $context.columns -excelOptions $context.excelOptions -readOnly
```
