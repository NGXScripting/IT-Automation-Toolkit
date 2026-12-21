# Roadmap

What is planned for the toolkit. Nothing here has a date, and plans change as the toolkit is used: an item may be reworked or dropped. For how things work today, see [How It Works](How-It-Works.md); for the decisions already made, [Design Notes](Design-Notes.md). What each release changed is in the [changelog](../CHANGELOG.md).

## Next

| Item | What it adds |
|---|---|
| **`-quiet` on every script** | One meaning everywhere: no banner, no prompts, no waiting. A prompt it can't ask takes a parameter instead, or stops with a clear error. Every script becomes safe for scheduled runs and ready for a front end such as a GUI. |
| **`-matchKey` on Update-ADEmployee** | Overrides `input.matchKey` (`accounts.json`) for one run, so a sheet can match on another column without a config change. |

## Planned

| Item | What it adds |
|---|---|
| **Group creation script** | Creates AD groups in bulk from a sheet or config: names, descriptions, notes, OU and nesting, with `-WhatIf` and a run record. |

## Being designed

These need more thought before they're built; the details may change.

| Item | What it adds |
|---|---|
| **Account-type changes on update** | Today an account type (username template, flags, password rule) applies only when an account is created or converted: a new title that belongs to another type changes the title only. Planned: a setting per type for what a type change does (warn, apply the type's settings, or rename), and a message each environment sets to say what a type change means there. |
| **Inactive accounts become contacts** | A scheduled run that converts accounts with no logon for a set number of days, with exclusions, a cap per run, and a report-only mode first. AD's last-logon date replicates only every 9 to 14 days, so 90 days means roughly 76 to 90. |
| **Group nesting kept by Sync-ADGroups** | A setting naming the group each managed group sits in, which Sync-ADGroups keeps true. Until then, nesting is done by hand. |
| **One AD read for Update-ADEmployee** | One bulk read of every account's writable attributes at the start of a run, in place of one read per row. Faster on big sheets, but the values compared are from the start of the run. To be measured first. |

## Ideas

Noted, and may never be built.

| Item | What it adds |
|---|---|
| **The Email column creates the mailbox** | Update-ADEmployee creates the mailbox under the sheet's address. Until then, it doesn't write the Email column at all. |
| **A standards check** | Finds AD values outside the site's standards: titles, departments, company codes. |
| **Org-chart rules as a list** | The org-chart checks as attribute rules in `reports.json` (`equals`, `notEquals` ...), so a site adds its own without code. Today they're fixed true/false checks. |
| **Mailbox addresses as a list** | SMTP, X400, X500 ..., each with its own template and rules, in place of the `createX400` switch. |
| **A config check for any site** | A test that checks a site's configs are well formed (types, references that resolve, OUs under the base OU) without pinning their values. |
| **All AD standards in one config** | Group name prefixes and suffixes, departments, job titles, computer locations ...; `employeeStandardizations.json` covers titles and departments today. |
| **Employee IDs that lost their leading zeros** | Matches a sheet where Excel turned the IDs into numbers (`00123` as `123`) to the value in AD. |
