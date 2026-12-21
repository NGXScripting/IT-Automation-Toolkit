# Getting Started

From a fresh copy to a first safe run. Read [How It Works](How-It-Works.md) alongside this: it explains what every script does the same way.

## Requirements

| Need | Why |
|---|---|
| Windows 10 or 11, or Windows Server 2016 | Where the scripts run |
| Windows PowerShell 5.1 | The toolkit's target, built into those versions. The tests also run in PowerShell 7 |
| RSAT `ActiveDirectory` module | Every script reads or changes AD through it |
| A domain controller answering on port 9389 (AD Web Services) | The RSAT cmdlets talk to AD over it. Built for Windows Server 2016 domain controllers, with an upgrade to Windows Server 2025 in mind |
| An account with rights for what you run | See [Security and Operations](Security-and-Operations.md#rights-each-script-needs) |
| On-premises Exchange, through its remote PowerShell endpoint | New-UserMailbox, and Update-ADEmployee with `-createMailbox`. Exchange Online isn't supported |

ImportExcel (for `.xlsx` input and output) and Pester (for the tests) come from the PowerShell Gallery. Save them into `Dependencies\`, where the toolkit looks first, so every copy runs the versions it was tested with. From the toolkit folder:

| Module | Gallery page | Command |
|---|---|---|
| ImportExcel 7.8.10 | [ImportExcel 7.8.10](https://www.powershellgallery.com/packages/ImportExcel/7.8.10) | `Save-Module ImportExcel -RequiredVersion 7.8.10 -Path .\Dependencies` |
| Pester 6.2.0 | [Pester 6.2.0](https://www.powershellgallery.com/packages/Pester/6.2.0) | `Save-Module Pester -RequiredVersion 6.2.0 -Path .\Dependencies` |

Each lands in `Dependencies\{Name}\{version}\`. A module installed the usual way (`Install-Module`) works too; the copy in `Dependencies\` wins when both are there. No Office is needed: Excel files are read and written without Excel.

## 1. Get a copy

1. Copy the whole toolkit folder to where it will run. Keep the folders together: the scripts find `Modules\`, `Configurations\` and `Dependencies\` from their own location.
2. If the files came from a download, unblock them, or Windows refuses to run them:

    ```powershell
    Get-ChildItem -Path '{toolkit folder}' -Recurse | Unblock-File
    ```

3. The execution policy must allow local scripts (`RemoteSigned` or looser): `Get-ExecutionPolicy -List` shows it.
4. Set the folder's permissions before anyone uses it. Whoever can change a file the scripts load can run code as the operator: see [Security and Operations](Security-and-Operations.md#folder-permissions).

## 2. Configure

All settings are in `Configurations\`. Work through the files in this order; each is described key by key in [Configuration](Configuration.md).

| Order | File | Set at least |
|---|---|---|
| 1 | `ActiveDirectory\environment.json` | `baseOU`, `domainControllers`, your companies and sites, the search scopes for service, admin and test accounts |
| 2 | `Global\toolkit.json` | `runRecords` (where each script writes its record), `passwordProfiles` |
| 3 | `ActiveDirectory\attributes.json` | The attributes you update from HR sheets and show in reports |
| 4 | `ActiveDirectory\accounts.json` | The Updates folder, the match key, how new accounts are named |
| 5 | `ActiveDirectory\employeeStandardizations.json` | Your standard titles and departments, or turn standardization off (`employeeStandardizations` in `environment.json`) |
| 6 | `ActiveDirectory\rbacGroupings.json` | Department and role group rules, if you use Sync-ADGroups |
| 7 | `ActiveDirectory\reports.json` | Report profiles |
| 8 | `ActiveDirectory\exchange.json` | Mailbox settings per site, if you use New-UserMailbox |

A script checks the settings it needs when it starts and stops, before reading AD, if one is missing or wrong.

## 3. Check the configuration

```powershell
.\Tests\Invoke-Tests.ps1
```

Run it from a console window. The tests use a stand-in AD and change nothing. The exit code is the number of failed tests.

`Tests\Config` is for checks of your own configuration files. It ships empty: add `*.Tests.ps1` files there to pin the values your site relies on (`New-ToolkitSandbox -realConfig`, in `Tests\Helpers`, builds a throwaway copy on your real configs). The suite runs them with everything else; `-skipRealConfig` leaves them out.

## 4. First runs

Start with what only reads, then use `-WhatIf` for anything that changes AD.

1. **List the report profiles.** Touches nothing:

    ```powershell
    .\Scripts\ActiveDirectory\Export-ADReport.ps1 -listProfiles
    ```

2. **Run a report.** Reads AD and writes an Excel file. Check that the people, sites and columns look right:

    ```powershell
    .\Scripts\ActiveDirectory\Export-ADReport.ps1 -site {site} -p {profile}
    ```

3. **Try a change with `-WhatIf`.** Nothing changes; the console and the run record show what would have happened:

    ```powershell
    .\Scripts\ActiveDirectory\Sync-ADPlacement.ps1 -site {site} -WhatIf
    .\Scripts\ActiveDirectory\Sync-ADGroups.ps1 -site {site} -WhatIf
    ```

4. **Read the run record** under `Logs\`. It lists every account the run looked at and what it did or would do. See [How It Works: Run records](How-It-Works.md#run-records).

Run for real only when the `-WhatIf` run shows what you expect.

## Next

| To | Read |
|---|---|
| Learn one script | [Scripts](README.md#scripts) |
| Change a setting | [Configuration](Configuration.md) |
| Set permissions, schedule runs, keep records | [Security and Operations](Security-and-Operations.md) |
| Change the toolkit itself | [Conventions](Conventions.md), [Design Notes](Design-Notes.md) |

Every script's full help is in [Reference](Reference.md), and in the console: `Get-Help .\Scripts\ActiveDirectory\{script}.ps1 -Full`.
