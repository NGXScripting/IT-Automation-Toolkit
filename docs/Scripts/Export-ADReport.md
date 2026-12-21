# Export-ADReport

Exports users and contacts to a formatted Excel report. Each report is a profile in `reports.json`: its columns, which accounts it shows, its file name and whether the file is read-only. It changes nothing in AD.

## Before you run it

- A profile for the report in `reports.json` ([Configuration: reports.json](../Configuration.md#reportsjson)).
- Read access to users and contacts, and write access to the report's destination.

## Basic use

```powershell
.\Export-ADReport.ps1
# Asks for site and profile on one line: 'ALL', 'HQ -p it', 'HQ -p diag-hr -m 4', or 'CA' to cancel
.\Export-ADReport.ps1 -site HQ -p hr
.\Export-ADReport.ps1 -listProfiles
```

`ALL` builds one workbook with a worksheet per site.

## Options

| Parameter | What it does |
|---|---|
| `-site` | A site code, or `ALL`. Leave it out to be asked for site and profile together |
| `-reportProfile` (`-p`) | The profile: its name, one of its aliases, or any prefix that matches only one profile. Leave it out for the default profile |
| `-managerLevels` (`-m`) | How many levels of managers to show: Manager, Upper Manager, then Manager 3, 4 ... They replace the profile's manager columns. At most `maxManagerLevels` |
| `-includeAttributes` | Extra columns, comma-separated in one quoted value: a column key from `attributes.json` or any LDAP attribute, each with an optional header in brackets (`'ipPhone(Extension)'`). Alone, a report of just those columns; with `-p`, added after the profile's columns, in a file ending ` - Custom` |
| `-outputPath` | Overrides the destination: a path ending `.xlsx` is the file, anything else a folder |
| `-quiet` | For scheduled tasks: no banner, no prompts, no closing countdown. Needs `-site` |
| `-listProfiles` | Lists the profiles and exits without touching AD |

Full help: [Reference](../Reference.md#export-adreport), or `Get-Help .\Export-ADReport.ps1 -Full`.

## Examples

```powershell
.\Export-ADReport.ps1 -site HQ -p hr -managerLevels 4
# The HR report with four levels of managers
.\Export-ADReport.ps1 -site HQ -includeAttributes 'employee, username, ipPhone(Extension), whenCreated(Created)'
# A report of just those four columns
.\Export-ADReport.ps1 -site ALL -p hr -outputPath '\\fileserver\HR\Directory' -quiet
# The scheduled form: writes to a share and never waits
```

## Which accounts it shows

A profile reads the site's normal search (`searchOU`) and, by default, leaves out every search scope (service, admin, test accounts ...). `only` shows just the scopes it names; `include` adds them to the normal search; `exclude` names the scopes to skip, and `[]` skips none. See [Configuration: Search scopes in a profile](../Configuration.md#search-scopes-in-a-profile).

## Run record

One item per site worksheet, with its account count: `exported`, or `empty` when the site had no accounts to show.
