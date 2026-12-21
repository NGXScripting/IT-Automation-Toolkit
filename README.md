# ITAT — IT Automation Toolkit

A PowerShell toolkit for Active Directory administration: Excel reports, updates from HR sheets, mailboxes, user and contact conversion, and keeping group membership and OU placement in line with each person's job title and department.

Everything is driven by JSON configuration rather than hard-coded values, so adding a site, a column or a report is config work, not code work.

---

## Status

**Test before production.** The toolkit is still under active development, and no script is perfect: know what a script changes before you run it.

- Read [Getting Started](docs/Getting-Started.md), then the script's page and the [Reference](docs/Reference.md) for its options.
- Run a script with `-WhatIf` first where it supports it, and check its run record.
- Try it in your own environment before you rely on it in production.

---

## What it does

| Script | What it does |
|---|---|
| [Export-ADReport](docs/Scripts/Export-ADReport.md) | Excel reports of users and contacts, one profile per report |
| [Update-ADEmployee](docs/Scripts/Update-ADEmployee.md) | Updates users and contacts from an HR sheet; creates the ones not found |
| [New-UserMailbox](docs/Scripts/New-UserMailbox.md) | Gives existing users a mailbox with their standard addresses |
| [Convert-ADAccount](docs/Scripts/Convert-ADAccount.md) | Converts a user to a contact, or a contact to a user |
| [Sync-ADGroups](docs/Scripts/Sync-ADGroups.md) | Keeps department and role group membership in line with AD department and job title |
| [Sync-ADPlacement](docs/Scripts/Sync-ADPlacement.md) | Moves users and contacts into the OU of their department |

Every script that changes AD supports `-WhatIf` and leaves a JSON run record of what it did.

## Requirements

- Windows PowerShell 5.1 (PowerShell 7 also runs the tests)
- The RSAT `ActiveDirectory` module, and a domain controller whose AD Web Services port (9389) answers
- Exchange, reached through a remote session, for New-UserMailbox only
- ImportExcel and Pester, saved into `Dependencies\` from the PowerShell Gallery ([Getting Started](docs/Getting-Started.md#requirements))

## Get started

1. [Getting Started](docs/Getting-Started.md): copy, configure, check, and first safe runs.
2. [How It Works](docs/How-It-Works.md): what every script does the same way.
3. [All the docs](docs/README.md): a page per script, every setting, security, design notes, conventions and the full reference.

## Who

Developed and maintained by **NGX**, solo.

## License

Licensed under the MIT License. See [LICENSE](LICENSE).
