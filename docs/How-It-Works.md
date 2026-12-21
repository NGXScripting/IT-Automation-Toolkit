# How It Works

How the toolkit is put together, and what every script does the same way. Read this before the script pages: they only cover what each script adds.

## The pieces

| Folder | Holds | Changes when |
|---|---|---|
| `Scripts\{System}\` | One script per task, the only files you run | A task's steps change |
| `Modules\` | Shared functions the scripts call | Logic two or more scripts need changes |
| `Configurations\` | JSON: what your organization looks like and how each task behaves | Your organization or a rule changes |
| `Dependencies\` | ImportExcel and Pester, saved from the PowerShell Gallery ([Getting Started](Getting-Started.md#requirements)) | Rarely |
| `Templates\` | Files the scripts build on (the Excel theme reports use) | Rarely |
| `Data\` | Input sheets and report output | Every run |
| `Logs\` | One JSON run record per run, a folder per script | Every run |
| `Tests\` | The Pester tests | Every code change |

The rule behind the split: **data in JSON, logic in code.** OUs, names, company codes, attribute maps and paths all live in `Configurations\`. A new site, column or report is config work, not code work.

## The modules

| Module | What goes in it | Example |
|---|---|---|
| `ITAT.Global.Core` | Anything with no AD and no organization knowledge | Console output, run records, config loading, path tokens, passwords, Excel output |
| `ITAT.ActiveDirectory.Core` | Anything that knows AD or your directory's layout, **and** has two or more callers | Connecting to a DC, the account index, managers, standard titles, placement, scopes, report rows |
| The script itself | Logic with one caller | Reading the update sheet (Update-ADEmployee), mailbox addresses (New-UserMailbox) |

- **Modules throw, scripts decide.** A module throws on a broken config or a failed AD call. Only the script sets the exit code and exits.
- **Shared prompts live in the module** (a username, a password, a duplicate manager), so every script asks them the same way.

## How a run goes

Every script that changes AD follows the same steps:

1. **Banner.** Name, toolkit version, purpose and contact. The version comes from the module manifest, the rest from the script's own header.
2. **Missing input.** A parameter left blank is asked for at the console. Run unattended (Task Scheduler), a missing required parameter stops the run instead of waiting for an answer.
3. **Config.** The JSON files the script needs are loaded and checked. A broken or missing setting stops the run here, before AD is read.
4. **Domain controller.** The first DC in `environment.json` that answers on port 9389 is used for every AD command in the run. Nothing answering stops the run.
5. **Run record started.** A JSON file in `Logs\` with the inputs, the DC and who ran it, written before the first change.
6. **Read, decide, change.** AD is read once. For each account the script works out what should change, makes each change through its own `-WhatIf` check, and adds the outcome to the record.
7. **Record saved at each point of no return.** After a change that can't be undone, the record is rewritten, so a closed window still leaves a true record.
8. **Summary.** Counts at the console. The record is written a last time, and its path shown.
9. **Exit code.** `0` when the run finished, `1` when it failed or the record couldn't be written.

**The console says nothing unless there's a problem.** A run that goes as planned shows its sections, the changes and the summary. Warnings and failures stand out in color.

## Safety

| Feature              | What it does                                                                                                                                                                                                                                     |
| -------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `-WhatIf`            | Every script that changes AD supports it. Nothing is changed; the run record is still written, with `(WhatIf)` in its name, and shows what would have happened                                                                                   |
| One check per change | Each change (a move, a group add, an attribute write) has its own `-WhatIf` check, so a WhatIf run walks the same path a real run does                                                                                                           |
| Run records          | Every run leaves a JSON record: inputs, every item and its outcome, warnings, and the error if it failed. See [Run records](#run-records)                                                                                                        |
| Failures             | In the Sync scripts, the first change that fails stops the run: a failed change to AD needs looking at straight away. Update-ADEmployee records a failed row and carries on, unless the DC stops answering. Either way the record names the item |
| Exclusions           | Service, admin, test and other accounts are never touched, by [search scope](#sites-and-search-scopes)                                                                                                                                           |
| Passwords            | Shown once at the console, checked against the domain policy, never logged                                                                                                                                                                       |

## Sites and search scopes

Most scripts work on one site at a time. Three settings in `environment.json` decide which accounts a run sees.

| Setting | What it is |
|---|---|
| `baseOU` | The top of everything the toolkit manages |
| `sites.{code}.usersOU` | Where a site's people live, under `baseOU` |
| `sites.{code}.searchOU` | The site's normal search, usually the same as `usersOU` (it can be a list) |

**Search scopes** are named sets of accounts: service accounts, admins, test accounts, terminated accounts, and so on. Each scope lists username patterns (`users`) and OU pieces (`ous`). A scope can be defined for every site, for one site, or both; the two are combined.

Scripts use scopes to **skip** accounts, and reports use them to **choose** accounts:

| Script | Searches | Skips the scopes named in |
|---|---|---|
| Export-ADReport | `searchOU` | The profile's `only`, `include` and `exclude` (`reports.json`) |
| Sync-ADGroups | `searchOU` | `rbacGroupings.json` `global.exclude` |
| Sync-ADPlacement | `usersOU` | `employeeStandardizations.json` `settings.placement.exclude` |
| Update-ADEmployee | All of `baseOU` | Nothing: it matches the sheet's rows by name or key, wherever the account is |

Because each script names its own list, a scope can be skipped by one script and used by another.

## From the HR sheet to access

Job titles and departments drive three things. This is the chain a single HR change runs through:

1. **Update-ADEmployee** reads the HR sheet. Each title and department is checked against the site's standard list (`employeeStandardizations.json`) and written in its standard form. An unknown title holds the row (by default) until the list or the sheet is fixed.
2. **Placement.** The standard department names an OU. New accounts are created there; updated accounts can be moved there (Update-ADEmployee), and Sync-ADPlacement moves anyone who isn't.
3. **Groups.** Sync-ADGroups puts each user in the department group and the role group (from their job title) that `rbacGroupings.json` names, and takes them out of the old ones.

Standardization is a switch (`employeeStandardizations` in `environment.json`). Off, titles and departments are written as sent, nothing is placed by department, and Sync-ADPlacement won't run.

## Run records

| Question | Answer |
|---|---|
| Where | `toolkit.json` `runRecords`: one path per script, with tokens such as `{Logs}`, `{date}`, `{site}` and `{username}` |
| When written | Before the first change, after each point of no return, and at the end |
| What's in it | Who ran it, where, the inputs, the counts, one item per account with its outcome, warnings, and the error detail on a failure. Each script's help lists its items |
| WhatIf runs | `(WhatIf)` is added to the file name |
| Cleanup | `toolkit.json` `recordRetentionDays`: records older than that are deleted when a script starts its own. Empty keeps them all |
| Console detail | `toolkit.json` `consoleErrorDetail`<br>`short`: the main message<br>`full`: everything<br>`-Verbose` always shows everything |

A record is the answer to "what did that run do?". Read one with any JSON viewer, or in PowerShell:

```powershell
Get-Content '.\Logs\ActiveDirectory\Sync-ADGroups\{record}.json' -Raw | ConvertFrom-Json
```

## Paths and tokens

Paths in the config use `{tokens}`, so a copy of the toolkit works from any folder or share.

| Token | Becomes |
|---|---|
| `{Logs}`, `{Data}`, `{Templates}`, `{Configs}` | The toolkit's own folders, worked out from where it runs |
| `{date}`, `{time}` | Now, in `toolkit.json` `tokenFormats`; `{date:MM-dd-yy}` gives its own format |
| `{site}`, `{username}`, `{profile}`, `{name}` | The run's site, the operator, the report profile, the converted account |

## Tests

`Tests\Invoke-Tests.ps1` runs the Pester tests in Windows PowerShell 5.1 and PowerShell 7. They run on a throwaway copy of the toolkit with made-up configs and a stand-in AD, so they need no domain and change nothing. `Tests\Config` is the exception: it is where you add checks of your own `Configurations`, so its tests fail when you change those files on purpose (`-skipRealConfig` leaves it out). It ships empty.

Run it from a console window, not the ISE:

```powershell
.\Tests\Invoke-Tests.ps1
```
