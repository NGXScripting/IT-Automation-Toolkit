# Sync-ADGroups

Puts each user at a site into the department group and the role group that match their AD department and job title, and takes them out of the ones that no longer match. The rules are in `rbacGroupings.json`.

## Before you run it

- Rules for the site in `rbacGroupings.json`, and the groups exist in AD ([Configuration: rbacGroupings.json](../Configuration.md#rbacgroupingsjson)).
- For roles, with standardization on: `employeeStandardizations.json`. The run stops without it.
- Rights to change the members of those groups. See [Security and Operations](../Security-and-Operations.md#rights-each-script-needs).

## Basic use

```powershell
.\Sync-ADGroups.ps1 -site HQ -WhatIf
.\Sync-ADGroups.ps1 -site HQ
.\Sync-ADGroups.ps1 -site HQ -scope roles
```

## Options

| Parameter | What it does |
|---|---|
| `-site` | The site code, one at a time. Leave it out to be asked; required when run unattended |
| `-scope` | `departments`, `roles`, or `all` (the default) |

Full help: [Reference](../Reference.md#sync-adgroups), or `Get-Help .\Sync-ADGroups.ps1 -Full`.

## What it changes

| Scope | Each user goes into | With no rule |
|---|---|---|
| `departments` | The group for their department (`departmentPrefix`) | The site's ungrouped department group |
| `roles` | The group for their job title (`rolePrefix`): one role per person | The site's ungrouped role group |

- **Who:** users in the site's normal search (`searchOU`), minus the search scopes named in `global.exclude` (service, admin, test ...). Contacts too when the site's `groupContacts` is on.
- **Left alone:** a blank job title, or one in `ignoreTitles` (`employeeStandardizations.json`), for roles. Role groups in `unmanagedRoleGroups` are never added to or removed from.
- **Add before remove.** A user joins the new group before leaving the old one, so a failure never leaves them in neither.
- **Rules first.** A missing or misspelled rule list stops the run before any change, with every problem listed. Without the check, everyone would go to the ungrouped group.
- **First failure stops the run.** A failed add or remove needs looking at straight away.
- **A group missing from AD** is a warning; its people are skipped.

## Run record

One item per change: `done`, or `failed` for the change it stopped on. The record is rewritten after every change, so a run that was killed still leaves one.

```powershell
Get-Content '.\Logs\ActiveDirectory\Sync-ADGroups\{record}.json' -Raw | ConvertFrom-Json | Select-Object -ExpandProperty items | Format-Table
```
