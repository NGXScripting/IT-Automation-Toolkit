# Sync-ADPlacement

Moves each user and contact at a site into the OU of their department. Each standard department in `employeeStandardizations.json` names its OU. Meant to run on a schedule: Update-ADEmployee already places the accounts it creates.

## Before you run it

- Standardization on (`employeeStandardizations` in `environment.json`) and `employeeStandardizations.json` present. Otherwise the run stops before reading AD.
- An OU for each standard department ([Configuration: employeeStandardizations.json](../Configuration.md#employeestandardizationsjson)), and the OUs exist in AD.
- Rights to move users and contacts under the site's users OU. See [Security and Operations](../Security-and-Operations.md#rights-each-script-needs).

## Basic use

```powershell
.\Sync-ADPlacement.ps1 -site HQ -WhatIf
.\Sync-ADPlacement.ps1 -site HQ
```

## Options

| Parameter | What it does |
|---|---|
| `-site` | The site code, one at a time. Leave it out to be asked; required when run unattended |

Full help: [Reference](../Reference.md#sync-adplacement), or `Get-Help .\Sync-ADPlacement.ps1 -Full`.

## What it changes

Everyone under the site's users OU (`usersOU`) is checked, and anyone not in their department's OU is moved there. A department OU can include `{company}`, the person's company OU (from their AD company).

Contacts go to `placement.contactOU` when it is set.

**Left alone, and counted:**

- disabled users, and accounts in the search scopes named in `placement.exclude` (service, admin, test ...): never moved, even with a department set;
- a blank department, or one that isn't a standard department or alias;
- a department OU that needs a company the account doesn't have, or that doesn't exist in AD.

The first move that fails stops the run.

## What the console shows

Each move, and each person left in place with the reason. The warnings add up the reasons, so you can see what needs fixing.

## Run record

One item per move (`done`, or `failed` for the move it stopped on) and per person left in place (`leftInPlace`, with the reason). The record names who needs a department or an OU fixed.
