# Conventions

How the code, configs, tests and docs are written. Follow these when changing the toolkit or adding a script. Why the bigger choices were made is in [Design Notes](Design-Notes.md).

## Repository layout

```text
Scripts\{System}\    Entry-point scripts, one per task, one folder per system
Modules\             Shared modules, each with a .psd1 manifest (version and export list)
Configurations\      JSON config: Global\ for settings every script shares, one folder per system
Dependencies\        External modules (ImportExcel, Pester), saved from the PowerShell Gallery
Templates\           Files the scripts build on (the Excel theme reports inherit)
Data\                Input sheets and report output
Logs\                JSON run records, one folder per script
Tests\               Pester tests; Invoke-Tests.ps1 runs them
Tools\               Maintainer tools (Build-Reference.ps1)
docs\                These docs
```

## Naming

| Thing | Convention | Example |
|---|---|---|
| Scripts and functions | Verb-Noun with an approved PowerShell verb | `Sync-ADPlacement`, `Resolve-ManagerDN` |
| Modules | `ITAT.{Domain}.{Area}` | `ITAT.Global.Core`, `ITAT.ActiveDirectory.Core` |
| Variables | camelCase, descriptive | `$targetGroup`, `$recordPath` |
| Parameters | camelCase | `-site`, `-includeAttributes`, `-skipRealConfig` |
| Config keys | camelCase | `matchNearestManager`, `placeNewAccounts` |
| Folders | No spaces | `ActiveDirectory` |
| On/off settings | `true` / `false`, named so the value reads plainly | `createX400: false` |

- **Never shadow an automatic variable.** `$profile`, `$error` and `$matches` break things far away: the code uses `-reportProfile`, `-errorDetail` and `$nameMatches`.
- **A renamed parameter gets no alias** unless one is asked for.

## Where code goes

| Code that ... | Goes in |
|---|---|
| Knows nothing about AD or your organization | `ITAT.Global.Core` |
| Knows AD or your directory's layout, **and** has two or more callers | `ITAT.ActiveDirectory.Core` |
| Has one caller | The script itself |

- **No organization data in code.** OUs, names, UPN suffixes, attribute maps, addresses and paths live in `Configurations\`. Regular expressions in config are fine; expressions that run are not.
- **Modules throw, scripts decide.** Only the entry script sets the exit code and exits.
- **No Excel COM.** Excel goes through ImportExcel and EPPlus.
- **Keep the function count low.** Logic that belongs together stays in one function; a new function needs a second caller or a clear job of its own.

## Writing PowerShell

- **Windows PowerShell 5.1 first.** No PowerShell 7-only syntax (`??`, `?.`, `&&`, `||`); a static test fails on it. Everything also runs on 7.
- **Layout:** `} else {`, `} elseif (...) {`, `} catch {` and `} finally {` stay on one line. A simple value pick goes on one line when it fits in about 115 characters:

    ```powershell
    $label = if ($whatIf) { 'Would move' } else { 'Moved' }
    ```

- **Regions:** scripts use `[MODULES]`, `[FUNCTIONS]` and `[MAIN]`; modules group functions by topic.
- **Comments say why**, not what. Long explanations go in `docs\`.
- **No work markers in code** (FIXTHIS, TODO, BUG, FIXME): open work is tracked outside the code, and a `Tests\Static` check fails on any of them in a comment.
- **Every script and function has full help**: synopsis, a description where useful, every parameter, an example. After changing any help, run `.\Tools\Build-Reference.ps1`: a test fails while [Reference](Reference.md) is out of date.
- **Script header:** each script carries `.AUTHOR` and `.CONTACT` in its `<#PSScriptInfo` block, and its purpose in `.SYNOPSIS`. The banner reads them. No `.VERSION` (the version is the toolkit's) and no `.GUID` (nothing uses it; one is generated if a script is ever published on its own).
- **Console output only through `Write-Console`.** No `Write-Host` or `Write-Warning`: a static test fails on them. Say nothing unless there's a problem.
- **Every change to AD or Exchange has its own `ShouldProcess` check.** Writes that must happen even in a `-WhatIf` run (the run record) carry `-WhatIf:$false`.
- **Status and errors:** a module throws with a message that names what to fix; the script catches, records and decides.

## Files

| File | Encoding | Line endings |
|---|---|---|
| `.ps1`, `.psm1`, `.psd1` | UTF-8 **with** BOM (Windows PowerShell 5.1 reads a file without one as ANSI) | CRLF |
| `.json`, `.md` | UTF-8 without BOM | CRLF |

**JSON:** expanded, 4-space indent, one key per line. Keys starting with `_` are comments and nothing reads them; a `_comment` is one line of 150 characters or less, with the detail in [Configuration](Configuration.md). No `//` comments (5.1 can't read them), and no dates shaped like `2026-11-02T00:00:00` (7 turns them into date objects).

## Versions

- **One toolkit version** for every script and module, kept only in the module manifests: both carry the same number, and a static test checks it. Scripts carry no `.VERSION`; the banner, the run record and the Reference read the version from `ITAT.Global.Core.psd1`.
- **MINOR** for a feature or a fix; **PATCH** for words only (help, comments, docs). MAJOR is for a break with how the toolkit was used before.

## Tests

- **Every change gets a test** in `Tests\`, and the test must fail on the version before.
- Tests run on the made-up configs in `Tests\Data` and the stand-in AD and Exchange in `Tests\Stubs`. A check of your real configs goes in `Tests\Config`.
- Run the whole suite from a console window: `.\Tests\Invoke-Tests.ps1`.

| Folder | Holds |
|---|---|
| `Tests\Unit\` | One file per function |
| `Tests\Scripts\` | One file per script, run end to end against the stand-ins |
| `Tests\Static\` | Checks that read the code without running it, and the Reference check |
| `Tests\Config\` | Checks of the repo's own `Configurations\` |

## Docs

- **Docs change with the code**, in the same version: script help and the Reference, the README, config `_comment` keys, and these pages.
- **Placeholders use curly braces** (`{site}`, `{name}`), never angle brackets: a bare `<name>` is read as an HTML tag and breaks the Markdown below it. A literal such as the `<clear>` token goes in backticks.
- **Plain sentences, tables, standard relative links.** A table cell explaining several values of a key puts each on its own line, joined with `<br>`.
- **Examples use made-up names** (`jdoe3`, `Doe, John`), never real usernames.
- **Organization-specific notes** go in a callout, so a generic copy can be made by removing them:

    ```markdown
    > [!NOTE]
    > **CompanyXYZ:** how CompanyXYZ does it.
    ```

## Code that looks wrong and isn't

Patterns in the code that a tidy-up would "fix" and break. **Kind:** *Best practice* is good PowerShell anywhere; *Workaround* gets round a PowerShell, AD or Exchange quirk; *House rule* is this toolkit's choice.

| Pattern                                                                                                             | Why                                                                                                                      | Kind          |
| ------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------ | ------------- |
| Records and item lists are plain arrays grown with `+=`                                                             | A generic `List` stored in a property reads back as "Argument types do not match"                                        | Workaround    |
| A record is one flat `[PSCustomObject]` with every slot declared up front                                           | A `[PSCustomObject]` can't gain a property later                                                                         | Workaround    |
| A result that may hold one item is wrapped: `@(...)`                                                                | One element unrolls to a scalar, and `+=` on a string concatenates                                                       | Best practice |
| A missing AD object is caught by the exception's type name                                                          | `-Identity` throws `ADIdentityNotFoundException` whatever `-ErrorAction` says; matching by name needs no AD types loaded | Workaround    |
| A DN is never split on `,`                                                                                          | DNs hold escaped commas (`Doe\, John`)                                                                                   | Best practice |
| Every kept `Get-ADUser` / `Get-ADObject` is piped to `Select-Object -Property *`, and AD is handed the `ObjectGUID` | Plain objects read normally and hold their values after the query; a GUID never changes                                  | House rule    |
| `Get-ADObject` gets only LDAP attribute names; person searches add `objectCategory=person`                          | `enabled` throws there; computers are `objectClass=user` too                                                             | Workaround    |
| `-managerLevels` is a `[string]`, checked as digits                                                                 | An `[int]` parameter rounds `3.2` before the script can refuse it                                                        | Workaround    |
| `ConvertTo-Json -InputObject`, and only four characters un-escaped                                                  | The pipeline takes another code path; 5.1 escapes `'` `<` `>` `&`, and any other escape keeps the file valid JSON        | Workaround    |
| Configs are read with `-Encoding UTF8`                                                                              | 5.1 reads a BOM-less file as ANSI                                                                                        | Workaround    |
| Every change behind its own `ShouldProcess`                                                                         | Module functions and Exchange's proxy commands don't see the script's `-WhatIf`                                          | Best practice |
| `-WhatIf:$false` on record writes and session clean-up                                                              | A session-wide `-WhatIf` would skip the record                                                                           | Best practice |
| `Disable-Mailbox`, never `Remove-Mailbox`, to undo a mailbox                                                        | `Remove-Mailbox` deletes the AD user too                                                                                 | Best practice |
| A user is added to the new group before leaving the old one                                                         | A failed add leaves them where they were                                                                                 | Best practice |
| New-UserMailbox runs as a child process when Update-ADEmployee calls it                                             | In-process, its module reloads would wipe the update's state                                                             | Workaround    |
| Conversion renames the source first, and keeps the search prompt outside the per-conversion `try`                   | The rename is the safety net; a prompt that can't be answered would otherwise fail one conversion after another forever  | Best practice |
| Carried values are never cast to text                                                                               | `[string]` on a photo's bytes destroys the photo                                                                         | Best practice |
| Passwords use `RandomNumberGenerator` with rejection sampling                                                       | `Get-Random` isn't cryptographic, and 5.1's .NET has no `GetInt32`                                                       | Best practice |
| `GetType().FullName` spots a `PSCustomObject`                                                                       | `-is [pscustomobject]` is true for almost anything                                                                       | Workaround    |
| `[string][char]` before joining characters                                                                          | Otherwise PowerShell adds character codes                                                                                | Workaround    |
| A report is written to a temporary file, then moved into place                                                      | An open report is never left half-written                                                                                | Best practice |
| The first statement of every script is the dot-source guard                                                         | A dot-sourced script's parameters leak into the caller's scope before its first line runs                                | Workaround    |
| One-line value picks; `} else {` joined                                                                             | Fewer lines that hold only a brace                                                                                       | House rule    |
| The console says nothing unless there's a problem                                                                   | A clean run is short, so a warning stands out                                                                            | House rule    |
