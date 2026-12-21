# Convert-ADAccount

Converts a user into a contact, or a contact into a user: for someone leaving who should stay in the address book, or a contact who joins as an employee. AD can't change an object's type, so the script replaces the object and carries its details over.

## Before you run it

- The attributes to carry over are tagged `convert` in `attributes.json`; the parking suffix (`.OLD`) is `accounts.json` `conversion.renameSuffix`.
- Rights to create, rename and delete users and contacts, and to change the manager of the account's direct reports. See [Security and Operations](../Security-and-Operations.md#rights-each-script-needs).

## Basic use

```powershell
.\Convert-ADAccount.ps1
# Asks for a username or display name, converts, and asks again. CA exits
.\Convert-ADAccount.ps1 -identity jdoe1 -WhatIf
.\Convert-ADAccount.ps1 -identity jdoe1
```

The search takes an exact username, a full display name, or part of one. Several matches are listed (type, username, job title, company, manager, OU) to pick from. Objects parked by an unfinished conversion are never offered. A user becomes a contact; a contact becomes a user. Every question comes before a final confirmation: type `YES` to go ahead.

## Options

| Parameter | What it does |
|---|---|
| `-identity` | A username, or a display name or part of one. Does one conversion and exits |
| `-convertTo` | `User` or `Contact`: searches only for objects that convert to that type. Does one conversion and exits |

Full help: [Reference](../Reference.md#convert-adaccount), or `Get-Help .\Convert-ADAccount.ps1 -Full`.

## What it changes

In this order:

1. The run record is written.
2. The source is renamed with the parking suffix (`{name}.OLD`), freeing its name.
3. The replacement is created in the same OU, with the carried-over attributes and the change note.
4. The source's direct reports are pointed to the replacement as their manager.
5. The parked source is deleted.

**Renaming first is the safety net.** If creating the replacement fails, the source gets its name back and is otherwise untouched. If a direct report can't be repointed, the parked source is kept (deleting it would clear their manager), the run exits with `1`, and the record lists those reports.

Converting a user disconnects its mailbox, which belongs to the user object. The confirmation warns when the user has mail addresses.

## What the console shows

The plan, the confirmation, and each step only if it fails. A run that goes as planned shows the plan and the result.

## Run record

One item per conversion, with the steps completed and its result: `success`, `completed - parked source not deleted`, `rolled back` (the source restored), or `failed - source left parked` (fix by hand: the record says what's left).
