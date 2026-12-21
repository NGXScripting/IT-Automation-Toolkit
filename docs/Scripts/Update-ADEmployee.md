# Update-ADEmployee

Updates users and contacts from an HR sheet (Excel or CSV), and can create accounts for people in the sheet who aren't in AD yet. Each row finds its account, the changed cells are written, and every change ends up in a summary and the run record.

## Before you run it

- The sheet is in the Updates folder (`accounts.json` `input.path`).
- Its columns match the headers or aliases in `attributes.json`. The match key's column (Employee by default) must be there.
- Standard titles and departments for the site are in `employeeStandardizations.json`, or standardization is off.
- Rights to change, create and move users and contacts. See [Security and Operations](../Security-and-Operations.md#rights-each-script-needs).
- **The sheet is an access-control input:** titles and departments decide groups and OUs. Run a sheet that changes them with `-WhatIf` first. See [Security and Operations](../Security-and-Operations.md#the-hr-sheet-is-an-access-control-input).

## Basic use

```powershell
.\Update-ADEmployee.ps1
# Lists the newest sheets in the Updates folder: pick one by number or name, or Enter for the newest
.\Update-ADEmployee.ps1 -sheet 'September Changes' -WhatIf
.\Update-ADEmployee.ps1 -sheet 'September Changes'
```

A workbook with more than one tab asks which tab to read. When the updates are done and the sheet has people with no account, the script asks whether to create them:

| Answer | Creates |
|---|---|
| `U` | Users |
| `U -mail` | Users, each with a mailbox (runs [New-UserMailbox](New-UserMailbox.md) afterwards) |
| `C` | Contacts |
| `S`, or anything else | Nothing |

## Options

| Parameter | What it does |
|---|---|
| `-sheet` | The sheet's name, without extension, in the Updates folder. Leave it out to pick from a list |
| `-worksheet` (`-tab`) | The workbook tab to read. Ignored for a CSV |
| `-grid` | Show the change summary in a grid window, whatever `changeSummary` says |
| `-noCreate` | Updates only: never asks to create accounts |
| `-includeAttributes` | Also write the attributes tagged `includeAttributes` in `attributes.json` (office, postal code, home drive ...). Without it, the columns that need it are listed and not written |
| `-createMailbox` (`-mail`) | Give every user this run creates a mailbox. The same as answering `U -mail` |
| `-ignoreStandards` | Standardization off for this run: titles and departments written as sent, nothing held, nothing placed by department. For service and test accounts |

Full help: [Reference](../Reference.md#update-ademployee), or `Get-Help .\Update-ADEmployee.ps1 -Full`.

## What it changes

| Change | When |
|---|---|
| Attributes | A cell's value differs from AD. A blank cell changes nothing; a cell holding the clear token (`<clear>`) clears the attribute |
| Job title and description | The title is checked against the site's standard list and written in its standard form; the description comes from the list, never the sheet |
| New users and contacts | Rows with no account, when you answer the creation prompt. Named by `accounts.json` |
| OU | New accounts go to their department's OU. Updated accounts are moved there when `placement.placeUpdatedAccounts` is on |
| Change note | Every account created or changed gets the stamp from `attributes.json` |

**How a row finds its account** (`accounts.json` `input.matchKey`): by display name (the Employee column, the default), by employee ID, or by object GUID (as the IT reports export it). Display name is the default so a directory with little structure works from the start; once AD holds employee IDs, match on them. The key's column is only written when an account is created.

## What the console shows

- **Held rows.** A row is held, and nothing is written for it, when its title isn't on the site's list (with `onUnknown` at `hold`), when its match key is on more than one row, or when its key matches no account but its name does. Each held row says why.
- **Blank rows** are dropped without a message. A row with data but no name is skipped and listed in the record.
- **Skipped cells.** An Excel error (`#N/A`) or a date in a column that isn't a date is skipped with a warning, never written.
- **Passwords.** A generated password is shown once, after its account is created. It is never logged, but a console transcript would capture it.
- **Placement.** Accounts in the scopes named in `placement.exclude` (service, admin, test ...) are never moved, even with a department set. Disabled accounts aren't either.
- **The change summary** at the end: a grid window, a table in the console, or nothing (`accounts.json` `changeSummary`).
- If the domain controller stops answering, the run stops at that row rather than failing every row after it.

## Run record

One item per sheet row: `updated` (with each change, old and new), `noChange`, `created` (with the username), `notFound` (no account, and none created), `skipped` or `failed` (with the reason).
