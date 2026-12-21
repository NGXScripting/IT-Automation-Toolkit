# Documentation

| Page                                                  | Read it for                                                                                     |
| ----------------------------------------------------- | ----------------------------------------------------------------------------------------------- |
| [Getting Started](Getting-Started.md)                 | Install, configure, first safe runs                                                             |
| [How It Works](How-It-Works.md)                       | How the toolkit is put together, and what every script does the same way                        |
| [Scripts](#scripts)                                   | One page per script: what it does, its options, what it changes                                 |
| [Configuration](Configuration.md)                     | Every setting, file by file                                                                     |
| [Security and Operations](Security-and-Operations.md) | Rights, folder permissions, the HR sheet as an access input, passwords, records, scheduled runs |
| [Design Notes](Design-Notes.md)                       | Why things are built the way they are, and what was turned down                                 |
| [Conventions](Conventions.md)                         | Naming, layout, files, versions, tests and docs, for anyone changing the toolkit                |
| [Reference](Reference.md)                             | Every script and function, with its parameters, generated from the help in the code             |
| [Roadmap](Roadmap.md)                                 | What is planned                                                                                 |
| [Changelog](../CHANGELOG.md)                          | What each release changed                                                                       |

## Scripts

Read [How It Works](How-It-Works.md) first: the script pages only cover what each script adds.

| Script                                            | What it does                                                                        |
| ------------------------------------------------- | ----------------------------------------------------------------------------------- |
| [Export-ADReport](Scripts/Export-ADReport.md)     | Excel reports of users and contacts, one profile per report                         |
| [Update-ADEmployee](Scripts/Update-ADEmployee.md) | Updates users and contacts from an HR sheet; creates the ones not found             |
| [New-UserMailbox](Scripts/New-UserMailbox.md)     | Gives existing users a mailbox with their standard addresses                        |
| [Convert-ADAccount](Scripts/Convert-ADAccount.md) | Converts a user to a contact, or a contact to a user                                |
| [Sync-ADGroups](Scripts/Sync-ADGroups.md)         | Keeps department and role group membership in line with AD department and job title |
| [Sync-ADPlacement](Scripts/Sync-ADPlacement.md)   | Moves users and contacts into the OU of their department                            |

The help for every script and function is in [Reference](Reference.md), and in the console: `Get-Help .\Scripts\ActiveDirectory\{script}.ps1 -Full`.
