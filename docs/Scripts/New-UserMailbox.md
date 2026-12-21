# New-UserMailbox

Gives existing users an Exchange mailbox with their standard addresses: SMTP, plus X400 when `createX400` is on. It makes new mailboxes; it doesn't change existing ones, apart from adding a missing X400.

## Before you run it

- A block for the user's site in `exchange.json`: server, database, mail domain and address templates ([Configuration: exchange.json](../Configuration.md#exchangejson)). A site with no block has no Exchange server, and the script won't guess one.
- Exchange rights to create mailboxes and change their addresses. See [Security and Operations](../Security-and-Operations.md#rights-each-script-needs).

## Basic use

```powershell
.\New-UserMailbox.ps1
# Connects to Exchange, then asks for usernames. EXIT or CA finishes
.\New-UserMailbox.ps1 -username doe3, mann4, smith5 -WhatIf
.\New-UserMailbox.ps1 -username doe3, mann4, smith5
```

It connects to Exchange first, so a server or rights problem shows before any names are typed. Names can be separated by commas, semicolons or spaces, so a list pasted from a ticket works. There's no confirmation step.

## Options

| Parameter | What it does |
|---|---|
| `-username` | One or more usernames. The script does them and exits instead of asking for more |
| `-site` | Use this site's `exchange.json` block instead of the one the user's company gives. Only needed when the company is missing or unknown |
| `-domainController` | Use this domain controller instead of finding one |
| `-quiet` | No banner, no summary header, no closing key press: for a run started by another script in the same window |

Full help: [Reference](../Reference.md#new-usermailbox), or `Get-Help .\New-UserMailbox.ps1 -Full`.

## What it changes

| The user has | Result |
|---|---|
| No mailbox | A mailbox with exactly its standard addresses; the address policy is switched off for it first |
| A mailbox, no X400, and `createX400` on | The X400 address is added |
| A mailbox otherwise, or another kind of recipient | Skipped |

- **The site** comes from the user's company (`environment.json`), unless `-site` is given.
- **Addresses** are checked free before anything changes. A taken SMTP address gets a number (`j.doe2`); when every numbered address is taken, the script asks for one. A taken X400 puts the number on the surname (`S=Doe2`).
- **A failed step after the mailbox exists** disables the new mailbox again.

[Update-ADEmployee](Update-ADEmployee.md) runs this script for the users it creates when asked to (`-createMailbox`, or `U -mail` at its creation prompt).

## Run record

One item per username asked about: `created`, `x400Added`, `skipped` or `notFound` (with the reason), or `failed` (with the error).
