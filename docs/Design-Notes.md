# Design Notes

Why the toolkit is built the way it is: every design decision still in force, what it settled, and what was turned down. Grouped by area. For what a setting does, see [Configuration](Configuration.md); for how a run goes, [How It Works](How-It-Works.md).

Each table reads: **Decision** (how it works), **Why**, **Not chosen** (the options turned down).

## Contents

- [Overall shape](#overall-shape)
- [Startup and loading](#startup-and-loading)
- [Configuration](#configuration)
- [Domain controllers and AD access](#domain-controllers-and-ad-access)
- [The attribute map](#the-attribute-map)
- [Updates from HR sheets](#updates-from-hr-sheets)
- [Standard titles and departments](#standard-titles-and-departments)
- [Placement](#placement)
- [Group sync](#group-sync)
- [Search scopes](#search-scopes)
- [Mailboxes](#mailboxes)
- [Conversions](#conversions)
- [Passwords](#passwords)
- [Reports](#reports)
- [Run records](#run-records)
- [-WhatIf](#-whatif)
- [Console output](#console-output)
- [Security](#security)
- [Tests](#tests)
- [Documentation](#documentation)
- [Left for later](#left-for-later)

## Overall shape

| Decision | Why | Not chosen |
|---|---|---|
| **Data in JSON, logic in code.** OUs, names, company codes, UPN suffixes, attribute maps, addresses and paths live in `Configurations\`. Regular expressions in config are fine; expressions that run are not | A new site, column or report is config work, not code work, and the code can be shared as it is | Hard-coded organization data in the scripts |
| **One script per task**, named Verb-Noun (`Export-ADReport`, `Update-ADEmployee`) | Each task can be run, scheduled and given rights on its own; Verb-Noun names need no quoting | Scripts named after the org chart or with prefix marks |
| **One `Sync-ADGroups`** for department and role groups; `-scope` picks one or both | Same AD read, same exclusions, same schedule | Separate department and role scripts |
| **Where code goes:** no AD and no organization knowledge → `ITAT.Global.Core`. Knows AD or the directory's layout **and** has two or more callers → `ITAT.ActiveDirectory.Core`. One caller → it stays in the script | The Global module can be reused anywhere; "touches AD" alone doesn't earn a shared function | One big module; moving everything shared into modules |
| **Modules throw, scripts decide.** A module throws on a broken config or a failed AD call; a few return nothing with a warning when the caller can carry on (a manager or site that can't be resolved). Only the script sets the exit code and exits | One place decides how a run ends; a module never kills the caller's session | Modules calling `exit` |
| **Shared prompts live in the modules** (a username, a password, a duplicate manager) | Every script asks the same question the same way | A copy of each prompt per script |
| **One shared new-user function** for Update-ADEmployee and Convert-ADAccount: account type, username, password and flags. What differs (the sheet's username, the batch password, printing) stays in each script | Two copies had already drifted apart in their prompts | Each script keeping its own |
| **No Excel COM.** Excel files are read and written with EPPlus through the ImportExcel module | Runs on servers with no Office installed | Excel automation |
| **One toolkit version** for every script and module (MAJOR.MINOR.PATCH), kept only in the module manifests: a feature or fix is MINOR, words only PATCH | One number says what a copy of the toolkit is, changed in one place | A version per script; a `.VERSION` in each script held equal by a test |
| **No spaces in folder names** (`ActiveDirectory`, not `Active Directory`) | Paths never need quoting; one name everywhere | Spaces in data folders only |
| **`Templates\`** holds files other files are built from (the Excel theme reports inherit) | Configs hold settings, not artifacts | Keeping the theme under `Configurations\` |

## Startup and loading

| Decision | Why | Not chosen |
|---|---|---|
| **Modules load by path, with `-Force`, from the script's own toolkit copy.** `PSModulePath` is never changed | Self-contained; two copies on one machine never mix | Adding the toolkit to `PSModulePath` |
| **Each module has a `.psd1` manifest**: its version and its only export list | One place for both | `Export-ModuleMember` in the `.psm1` |
| **External modules live in `Dependencies\{Name}\`**, saved there from the PowerShell Gallery (`Save-Module -Path .\Dependencies`). A copy may sit flat or in a version folder; the newest version folder wins; without one, the installed module is used | Every copy runs the version it was tested with; a module saved as PowerShell lays it out works as it is | Requiring an installed module; flat copies only |
| **Script details live in each script's header**: author and contact in `<#PSScriptInfo`, the purpose in `.SYNOPSIS`. One shared function reads them for the banner | Adding a script never means editing a module; credit stays with a script copied on its own | A central table in a module; author and contact in `toolkit.json` |
| **Execution policy is set to Bypass for the process, silently** | It's needed; a message about it is noise | Leaving it out; announcing it |
| **ConstrainedLanguage is checked, not supported.** Each script stops up front with one error naming the mode and the fix (a trusted location, or signed scripts), and says nothing when the mode is fine | EPPlus and Exchange's proxy module can't run there anyway; signing is the real fix | Rewriting about 45 places for ConstrainedLanguage; stating the mode on every run |
| **A dot-sourced script re-runs itself, then removes its parameter variables.** The first statement of every script spots `. .\Script.ps1` (and an editor's F5, which does the same), runs the script again with `&` and its parameters, removes the variables PowerShell left in the caller's scope, and returns. A console variable with a parameter's name is lost | Every run starts clean whatever launched it. PowerShell creates a dot-sourced script's parameters in the caller's scope before the first line runs, validation attributes included, and a leftover one broke the next script | Doing nothing; re-running without the clean-up; cleaning up in `finally` (every variable listed by hand, and nothing runs if the window closes); an editor setting (one editor only) |

## Configuration

| Decision | Why | Not chosen |
|---|---|---|
| **One file per concern** (`toolkit.json` for every system, then one file per AD concern) | Each file has one owner and changes for one reason | One big config; a file per script |
| **Strings are trimmed once, as the configs load.** Script parameters and prompt answers are trimmed where read; values read from AD are not | Covers every input in the fewest places; a stray space can't break a match | Trimming wherever a value is used |
| **Settings that are on or off use `true` / `false`**, named so the value reads plainly (`matchNearestManager`, `createX400`) | No word values to remember | `hold` / `match` style values |
| **A missing switch means off** (`employeeStandardizations`, `createX400`, `assumeOutsideManagersEnabled`) | Nothing new happens until a config asks for it | Missing meaning on; refusing to run until it's set |
| **Each script checks the settings it needs when it starts**, and stops before reading AD | A broken setting fails before anything changes | A full schema check of every key (left for later: the toolkit went out with its basic features first) |
| **`_comment` keys are one line, 150 characters or less**; the detail lives in [Configuration](Configuration.md). Each file's `metadata.description` is its header line | The JSON stays readable, and the detail has one home | Long comments in the JSON |
| **No version numbers inside configs** | Nothing read them, and they drifted from the toolkit's version | Keeping a version per file |

## Domain controllers and AD access

| Decision | Why | Not chosen |
|---|---|---|
| **One domain controller per run.** `domainControllers` is an optional list tried in order (empty: Windows picks); the first whose AD Web Services port answers is used for every AD command, and for Exchange in New-UserMailbox. Losing it mid-run stops the run like a server that's down | A missing network used to take 2 minutes to show. An account created, then read back or moved, is always on the same DC. With the list optional, a new copy works with no setup | A required DC name; checking only, and leaving each command to Windows; failing just the row on a timeout |
| **Every kept AD result becomes a plain object at the fetch** (`Get-ADUser ... \| Select-Object -Property *`). Existence checks and single-value reads are left alone | Later code reads `$user.title` normally; it was the fastest option measured (613 users in 0.88 s against 11.27 s); the values are captured while the query runs, so a network drop later can't blank them; `*` can't leave an attribute out by mistake | Reading through the result's indexer everywhere; dropping the DC pin for reads; an explicit attribute list (a missed name reads empty, silently) |
| **Users and contacts are handed to AD by `ObjectGUID`**, never by the object or its DN. Contacts go into groups through the group's `member` attribute as `<GUID={guid}>` | A GUID never changes; a DN does on a rename or move. Plain objects can't be passed to AD cmdlets anyway. Contacts aren't accepted by the group-member cmdlets | Passing the object; the DN; the SID (contacts have none) |
| **A company's site comes from `environment.json` only**: a company not listed gets a warning and no site | No naming rule or guess in the code | Taking the site from the first letters of the company code |
| **Two managers with the same name:** `matchNearestManager` picks the one sharing the most OU levels with the employee, silently (a tie still asks); off, the operator is always asked. Off in the example configs | Some directories have same-name managers and want the pick made; others want the operator to choose. A site that opts in expects the picks, so no line is printed for each | A naming rule in the code; a console and record line for every automatic pick |
| **A manager is found in the run's account index first, then across the whole domain** | The index costs no query; the domain search still finds managers outside `baseOU` and people created earlier in the same run | The index only |
| **No periods in AD names.** Every name the scripts write drops its periods, and every comparison ignores them, so `Doe Sr.` in a sheet finds `Doe Sr` in AD. Existing names with periods are renamed by hand | Keeps periods out of AD while HR's sheets keep sending them, without creating a second account for the same person | Writing names as sent; renaming existing accounts automatically |

## The attribute map

| Decision | Why | Not chosen |
|---|---|---|
| **One attribute map, `attributes.json`.** Each attribute is defined once, with a block per action: `update`, `convert`, `stamp`, `report`. Every entry can be a report column | Adding one employee detail used to mean editing three scripts. One place per attribute | Separate column maps, header aliases and carry lists per script |
| **Named keys, not a type field** (`when`, `required`, `normalize`, `lookup`, `aliases`, `carry`, `afterCreate`, `calc` ...) | Each choice is named where it applies; readable and ready for a GUI | One abstract `type` per entry |
| **Date formats and sort orders live only in config** (`{date:format}` tokens, `tokenFormats`, an entry's `dateFormat`, `sortBy`) | Nothing about dates or sorting is fixed in code | Formats in code; sorting by AD attribute name |
| **A change note (the stamp)**: one entry writes `{action} by {username} on {date}` into its attribute on every scripted creation, update and conversion. The newest overwrites the last. A row with no change isn't stamped, and the stamp never counts as a change | Shows who last changed an account through the scripts, and how, readable at a glance in AD tools | Stamping only updates and creations; a history of stamps |
| **A site's address values name `attributes.json` entries** (`city` → `l`) | One definition per attribute | A separate site-attribute map that repeated the attribute names |

## Updates from HR sheets

**Matching rows to accounts**

| Decision | Why | Not chosen |
|---|---|---|
| **One match key for the whole toolkit**, `accounts.json` `input.matchKey`: `employeeID`, `objectGUID` or `displayName` (the default when missing) | employeeID suits HR-to-IT sheets; objectGUID suits repeated IT-side fixes; displayName is the default so a directory with little structure in place (no employee IDs in AD) works from the first run; it's a stopgap, because names repeat, and a structured directory should use employeeID | Name plus hire date; a key per site |
| **By employeeID or objectGUID, the name column is optional**; only creating an account needs a name | HR exports are often the ID plus the changed fields | The name column always required |
| **The key's column is never written on an update**, only at creation | The key is how employees are told apart; changing it on a match breaks the next run's match | Writing it like any other column |
| **Keys compare as sheet text, exactly** (trimmed, case ignored); leading zeros get no special handling | No known environment needs more; kept the change small | Dropping leading zeros on both sides |
| **Contacts are matched by the same key as users** | Contacts hold employeeID in AD too | Contacts always matched by name |
| **A missing or unusable key never creates an account and never falls back to the name.** A blank key skips the row; a key no account has, but a name one has, holds the row; a key on two accounts or two rows holds them; an objectGUID that finds nothing is an error | A fallback brings duplicate names back unseen; an account not yet given its key would get a twin | Falling back to the name; creating when the key isn't found |
| **A different name under a key match is a warning only**: the account isn't renamed | Renaming touches several name attributes: a feature of its own | Renaming on a key match |
| **A name on two sheet rows holds every such row**, shown as an error | Either row could be the right one | Taking the first or the last |

**Reading the sheet**

| Decision | Why | Not chosen |
|---|---|---|
| **Header aliases** in the attribute map, applied once at import, case ignored | HR's headers vary ("Division" for "Company"); everything after the import sees one name | Editing the sheet by hand |
| **Two columns for one attribute always stop the import** (a header and its alias too) | One rule for ambiguous sheets; nothing written twice | Warning and ignoring one |
| **A column named after its AD attribute** (`ipPhone`) is read only when `matchAttributeNames` is on. Off by default | A production setup trusts only the names the map lists; a lab can opt in | Always matching attribute names |
| **Workbook tabs:** several tabs ask which one; `-worksheet` names it | A tab per month or year is common, and the oldest is often first | Reading the first tab; refusing without `-worksheet` |
| **A bad cell skips just that cell** (an Excel error, a stray date found by the cell's format); a bad sheet username falls back to the username prompt | The rest of the row is still good data | Holding the whole row |
| **The toolkit opens the workbook itself** (a shared-read file stream and EPPlus), then reads rows with ImportExcel | The path is taken literally (brackets in a file name), and a sheet open in Excel still reads | Escaping the path; a temporary copy (a second copy of HR data on disk); patching ImportExcel |
| **CSV encodings are detected in memory**: valid UTF-8 is UTF-8, anything else Windows-1252. Text is normalized to one Unicode form, AD names too. The file is never rewritten | Same result on Windows PowerShell 5.1 and PowerShell 7 | Requiring "CSV UTF-8"; rewriting the file |

**Writing to AD**

| Decision | Why | Not chosen |
|---|---|---|
| **A blank cell changes nothing; the clear token (`<clear>`) clears the attribute.** A clear is stamped and recorded; a new account reads it as blank; the match column can't be cleared; `clearRefused` lists the columns a clear holds the row for | Nothing is wiped by accident; clearing is explicit. The refused list is a setting because another environment may want those cleared | Clearing on blank cells; a fixed refusal list; a separate clear sheet |
| **Columns tagged `includeAttributes`** are written only with `-includeAttributes`; without it they are listed and recorded, not written | A sheet can't change rarely-updated attributes unless the operator asks | A separate safe-list; writing every column |
| **Email (`mail`) is never written from a sheet** | On a mailbox user Exchange owns it; how sheets and mailboxes go together is a later decision | Writing it behind `-includeAttributes` |
| **The change summary is one row per person**: a column per changed attribute (`old → new`), the OU last, built from the run record | Reads at a glance; the display can't show what the record doesn't hold | One row per change; one cell holding every change; an HTML page |
| **Mailboxes from the update run**: `-createMailbox` runs New-UserMailbox once, as a child process in the same window, for every user the run created. A failed mailbox is a warning and exit 1; it never undoes the update | Reuses the tested script as it is; a child process keeps its Exchange session out of the update's session | A separate window; running it in-process (its module reloads wipe the update's state); moving the mailbox code into a module |
| **The record is saved after each account created and at the end of each pass**, not after every row | Creations are few and can't be undone; rewriting the file after every row of a 1,000-row sheet is slow | Saving after every changed row |

## Standard titles and departments

| Decision | Why | Not chosen |
|---|---|---|
| **Titles and departments are standardized per site in one file**, `employeeStandardizations.json`, kept apart from the group rules (`rbacGroupings.json`) | HR data that changes often, owned apart from access design; HR's wording can't reach AD | One list for every site; a role field on each title |
| **One switch**, `employeeStandardizations` in `environment.json`. On with no file stops the run at startup; off ignores the file; missing means off. `-ignoreStandards` turns it off for one update run (never on) | An untested file dropped in can't affect anyone until the switch is on. Service and test accounts can be loaded in one run | Missing file meaning off; the switch inside the file |
| **An unknown title holds the row** (`onUnknown: hold`), or is written as sent and flagged (`write`). The switch and `onUnknown` stay separate keys | One clear on/off switch, and the hold-or-write choice is worth keeping | One merged key |
| **Each title has its own description**, taken only from the file. Descriptions matching `protectedDescriptions` are never overwritten | Descriptions are exact per site; termination notes and admin accounts keep theirs | Descriptions from the sheet |

## Placement

| Decision | Why | Not chosen |
|---|---|---|
| **Each standard department names an OU** (`{company}` = the person's company OU). Update-ADEmployee places the accounts it creates; Sync-ADPlacement sweeps the whole site on a schedule | One mapping drives creation and clean-up; the sweep runs on its own, with `-WhatIf`, and nothing moves without a record | Placing by title |
| **Updates can move accounts too** (`placeUpdatedAccounts`), through the same check Sync-ADPlacement uses | AD matches HR's data the same day; one check shared by both scripts | Running the whole sweep at the end of an update; moves from the sweep only |
| **Disabled accounts and the scopes in `placement.exclude` are never moved.** Contacts' OU is a setting | Service, admin and test accounts stay where IT put them | Moving everyone with a department |

## Group sync

| Decision                                                                                                                                                                  | Why                                                                                                                                            | Not chosen                                                      |
| ------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------- |
| **Role groups work like department groups**: one role group per standard title, found from config; Sync adds, removes or skips                                            | Same model as department groups                                                                                                                | A separate mechanism at creation or update                      |
| **One role per person.** An unmapped title goes to the ungrouped role group; a blank or ignored title is left alone. Contacts aren't grouped unless `groupContacts` is on | Each title's access can change on its own; service accounts aren't swept in                                                                    | Roles shared by many titles                                     |
| **Shared permissions sit in groups the toolkit never changes** (`unmanagedRoleGroups`); role groups are nested in them by hand                                            | Permissions don't sprawl across one group per title                                                                                            | Sync maintaining the nesting                                    |
| **A user joins the new group before leaving the old one**                                                                                                                 | A failed add leaves them where they were, never with no access                                                                                 | Remove first                                                    |
| **The first failed add or remove stops the run**, and the record is saved first                                                                                           | A failed change to access needs looking at straight away, not buried in a long run                                                             | Carrying on and exiting 1 at the end                            |
| **No permission pre-check, and no re-read before a change**                                                                                                               | A missing right fails at the first write, which stops the run and is recorded. AD's add and remove are silent when membership is already right | Checking the operator's groups; re-reading each person's groups |
| **The rule lists are checked before anything changes** (a missing list, a rule without its values, an empty prefix)                                                       | An empty lookup would send everyone to the ungrouped group and remove them from their real ones                                                | Finding out mid-run                                             |
| **The run is accepted as low-risk**: it runs on a schedule and changes little                                                                                             | Tested before each deployment                                                                                                                  | —                                                               |

## Search scopes

| Decision | Why | Not chosen |
|---|---|---|
| **Named search scopes in `environment.json`**: each lists username patterns and OU pieces, for every site, one site, or both | One concept in one file instead of exclusion lists in four places; it matches how Exchange management scopes and firewall address groups work | Separate exclusion files; named one-off rules |
| **Each script names the scopes it skips; a report profile picks accounts with `only`, `include` or `exclude`.** What a profile names wins over its exclude | A scope can be skipped by one script and used by another (contractors kept out of HR reports but grouped) | An on/off exclusion switch per profile; inclusion lists |
| **Group sync keeps `exclude` only** | It grants access, so exclusions always win | Profiles' include and only |
| **Username patterns match the whole username** | `doe3` never matches `jdoe3` | Matching anywhere in the name |

## Mailboxes

| Decision | Why | Not chosen |
|---|---|---|
| **New-UserMailbox makes new mailboxes only.** An account with a mailbox is skipped, except that a missing X400 is added when X400 is on, every other address kept | The script exists to create mailboxes; replacing addresses on a live one once moved a primary address | Replacing addresses on request |
| **It connects to Exchange before the first prompt** | A dead server or a missing Exchange role stops the run before names are typed | Connecting on the first account |
| **Addresses are checked free before the mailbox is created; a later failure is undone with `Disable-Mailbox`** | `Remove-Mailbox` deletes the AD user as well | `Remove-Mailbox` |
| **X400 is one toggle for the whole toolkit**, `createX400`, off when missing | No X400 unless the config asks; no site needs it to differ | Per-site toggles or address types |
| **On an X400 name collision, the number goes on the surname** (`S=Doe2`), found separately from the SMTP number | Always valid | A number in the initials; skipping X400 for that person |
| **Both addresses use the accent-free spelling** (`Muñoz` → `munoz`, `S=Munoz`); AD's own names keep the accent. One shared function folds names (ñ → n, ß → ss, æ → ae). For X400, characters outside its set are dropped, G is cut to 16 and S to 40 | SMTP can't carry accents, and one spelling across both addresses is clearer. Exchange refuses longer X400 parts. One rule in one place | Keeping accents in X400; failing the account on a stray character |
| **The address policy can be turned off before addresses are written** (`emailAddressPolicyEnabled: false`) | Exchange can't add to or change the addresses afterwards | Leaving the policy on |

## Conversions

| Decision | Why | Not chosen |
|---|---|---|
| **A conversion replaces the object**: the source is renamed aside, the new object created in the same OU, and only then the source deleted | AD can't change an object's class; renaming first is the safety net, since a failed creation puts the name back | Deleting first |
| **The renamed source keeps its suffix on the display name too** | Two objects never share a display name; a run that died halfway reads as an aborted conversion, not a duplicate person | Renaming the CN only |
| **The source is kept when a direct report couldn't be pointed at the new object** (exit 1, the reports listed in the record) | Deleting it would clear those reports' manager | Deleting anyway |
| **Every prompt comes before the YES confirmation**; a user with mail addresses gets a warning line there, not a second confirmation | After YES nothing stops to ask; the operator learns about the mailbox before confirming | A second typed confirmation |
| **One search finds the source**: an exact username, then one exact display name, then display names containing the text (up to 30, with title, company, manager and OU). The direction follows from what was picked | A known name never costs a prompt; same-named people are told apart | A list for every search; a separate username parameter |
| **One run record per conversion** | Each conversion is a unit to look back on | One record per run |
| **A renamed parameter gets no alias** (`-to` became `-convertTo`) unless an alias is asked for | Keeps the parameter set clean | Keeping old names as aliases |

## Passwords

| Decision | Why | Not chosen |
|---|---|---|
| **Password profiles in `toolkit.json`**, generated by one Global function | Any system's password rules, from one function | One fixed rule set; a function in the AD module |
| **Characters people misread are left out** (`I l 1 0 O o`), and `&` (hard to hand-write); every password starts with a letter | Passwords are copied onto paper and into sheets; a leading letter means Excel never reads a pasted one as a formula | Keeping them |
| **A generated password is shown in the console only**, once, after its username is agreed. It is copied by mouse | The most secure option, and the logic stays simple. Ctrl+C stops a PowerShell script | A file of passwords; the clipboard; an unsaved Notepad |
| **A password shared by an account type is typed, never stored**: asked once per run, when the first such account is made, with no confirmation | Typing it now and then is easier than keeping an encrypted copy per Windows account, and a stored copy is a risk in a shared repo | An encrypted file; a secrets vault (a new dependency); the password in config |
| **Every password is checked against the domain policy before anything is written** | A weak password fails before the account exists | Letting AD refuse it mid-creation |

## Reports

| Decision | Why | Not chosen |
|---|---|---|
| **Profiles in `reports.json`**: columns are attribute-map keys; `defaults` apply to every profile | One column library; a profile only says what differs | A column list per report script |
| **`-includeAttributes`** alone builds the custom profile; with a profile it adds columns and ` - Custom` to the file name | Reuses the profiles; a shared read-only file is never overwritten | Always standalone; raw attributes only |
| **Manager levels**: Manager, Upper Manager, Manager 3, 4 ... capped by `maxManagerLevels`, which lives only in `reports.json`. A profile without levels shows its columns as listed | Most reports need only the direct manager; one source of truth for the cap | A fixed default of 2 levels; a fallback cap in code |
| **Where a chain ends is a setting** (`managerChainEnd`: blank, repeat, or text) | A blank no longer has to be guessed at | Filling only at the real top |
| **The org-chart check**: everyone between a person and the top-level manager must be enabled and visible in the address list. A manager the report can't see (outside `baseOU` or the domain) counts as in or out by one setting. Each manager is worked out once per run | One manager outside the chart takes everyone below them out. Other domains can be slow or far away to search | Searching every domain; walking down from the top |
| **A column can be a real number** (`"number": true`): a plain whole number is written as a number; anything else stays text. Every other column stays text | Excel shows a "number stored as text" warning again once a column is sorted; a real number has nothing to warn about. Set in config, so a column is the same type every run | Detecting number columns from the data; ImportExcel's own conversion (it takes `00123` and `1e5` as numbers) |
| **Bold columns and data font size are per profile** | Each report has its own layout needs | A flag in the shared column library |
| **A report is written to a temporary file beside the destination, then moved** | An open report is never left half-written | Writing in place |

## Run records

| Decision | Why | Not chosen |
|---|---|---|
| **One readable JSON file per run, the same layout for every script**: script, version, timestamp, who ran it, sites, result, whatIf, inputs, counts, items (each with an outcome), warnings, error | Readable in Notepad; records read and merge the same way whatever wrote them | JSON Lines with a viewer; a layout per script; CSV |
| **Every record path in `toolkit.json` `runRecords`, keyed by script**; a script with no path stops up front | One place; a new script adds one line | A path key per script spread across config files |
| **`{username}` at the end of every record name** | Two runs in the same second can't collide, and the name shows who ran it | Only some records |
| **A `-WhatIf` run writes its record**, marked, with `(WhatIf)` in the name | A dry run leaves a log of what would have changed | No record for a dry run |
| **The record is rewritten at each point of no return** (each account created, before the first Exchange change, after each conversion step, after each group or OU change) | A closed window runs no `finally`; those changes are few, so the writes cost little | Saving only at the end |
| **Old records are deleted by `recordRetentionDays`** when a script starts its own; only `.json` under `Logs\`; never on `-WhatIf` | One place, so no script can miss it; nothing else is touched | A separate clean-up script; leaving clean-up out |
| **Write first; create a missing folder only inside the toolkit** | A typo in a share path no longer creates a stray folder | Creating any missing folder |
| **One log folder per script**; the console shows the record path relative to the toolkit by default | Finding a run means opening one folder; a full share path is clutter | Mixed folders; always the full path |

## -WhatIf

| Decision | Why | Not chosen |
|---|---|---|
| **Every script that changes AD supports `-WhatIf`, with one check per change** (per update, creation, group add or remove, move, mailbox; one for a whole conversion) | A dry run walks the path a real run does. Module functions and Exchange's proxy commands don't see the script's `-WhatIf`, so each check is explicit | Separate "would ..." outcome words |
| **Outcomes and counts read as if the change happened**; the record's `whatIf: true` and file name say it didn't. A dry run asks for no passwords and skips the conversion's YES | Least code for a clear dry run | A second set of messages |

## Console output

| Decision | Why | Not chosen |
|---|---|---|
| **One console helper, `Write-Console`**, with one color per meaning (prompt, detail, success, warning, error, section) and warnings through it too | The same layout in every script; color always means something; one stream for a GUI later | `Write-Host` and `Write-Warning` beside it; a helper per kind of line |
| **Say nothing unless there's a problem** | A clean run is short; warnings stand out | Progress lines for every step |
| **Short errors by default** (`consoleErrorDetail`); the inner exception, line and type go to the record. `-Verbose`, or a failure before the record exists, shows everything | The operator needs the message; troubleshooting needs the detail | Always the full error |

## Security

| Decision | Why | Not chosen |
|---|---|---|
| **Folder permissions are guidance, not code** ([Security and Operations](Security-and-Operations.md)) | Good practice already solves it; a check in every script is extra logic | A permissions check in each script |
| **No secrets in config or records** (passwords are typed or generated, never stored) | The repo is shared | Storing passwords, encrypted or not |

## Tests

| Decision | Why | Not chosen |
|---|---|---|
| **A Pester suite, with Pester in `Dependencies\Pester`** (or else an installed Pester 6) | Tests run on 5.1 with the version they were written for | Windows' own Pester 3.4; waiting until after release |
| **Both shells by default** (`Invoke-Tests.ps1 -Shell both`) | Production is 5.1; PowerShell 7 is the planned move | 5.1 only |
| **Made-up configs (`Tests\Data`) and a stand-in AD and Exchange** | Same results on any copy; editing a real config never breaks a test | Copying the real configs |
| **Real-config checks sit in their own folder** (`Tests\Config`), left out with `-skipRealConfig` | A site's own configs stay guarded without breaking anyone else's run | Mixing them into the suite |
| **Every change gets a test, and the test must fail on the version before** | Proves the test checks the change | Tests written after the fact |

## Documentation

| Decision | Why | Not chosen |
|---|---|---|
| **Every script and function has full help**, and [Reference](Reference.md) is generated from it by `Tools\Build-Reference.ps1`. A test fails while the Reference is out of date | One source for parameter docs; `Get-Help` works in the console | A hand-written parameter list that drifts |
| **Long explanations go in `docs\`; code comments stay short and say why** | Comments were over a quarter of the old code | Essays in the code |
| **One docs set for everyone**: generic text, with organization detail in callout boxes. Split by reader need, one page per script | A page per script means a change to one script touches one page; the boxes can be stripped for a generic copy | One long how-to; a page per script only; wiki links GitHub doesn't render |
| **Docs change with the code**, in the same version | A version isn't done until its docs match | Docs updated later |

## Left for later

| Decision | Why |
|---|---|
| **Full command-line use** (`-quiet` on every script, no prompts at all) comes after public release | Keeps the release small |
| **A schema check of every config key** comes after release | Each script already checks the settings it reads |
| **Leading zeros in match keys** are a later item | No known environment needs them yet |
