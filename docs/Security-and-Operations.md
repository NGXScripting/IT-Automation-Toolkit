# Security and Operations

Running the toolkit safely day to day: who may change what, the inputs that grant access, passwords, run records, and scheduled runs.

## Rights each script needs

Run each script as an account with the rights it needs, and no more.

| Script | Needs |
|---|---|
| Export-ADReport | Read users and contacts under `baseOU`; write to the report's destination folder |
| Update-ADEmployee | Change, create and move users and contacts under `baseOU`; set a new user's password. With `-createMailbox`: New-UserMailbox's Exchange roles too |
| Convert-ADAccount | Create, rename and delete users and contacts under `baseOU`; change the manager of the account's direct reports |
| New-UserMailbox | In Exchange: the Mail Recipient Creation role (Enable-Mailbox) and the Mail Recipients role (Get-Recipient, Get-Mailbox, Set-Mailbox). The Recipient Management role group holds both. Without them the run stops before any change and names the missing role |
| Sync-ADGroups | Change the members of the department and role groups |
| Sync-ADPlacement | Move users and contacts between OUs under the site's users OU |

Every script also writes to `Logs\`.

## Folder permissions

The scripts load code and settings from their own folder. **Whoever can change a file the scripts load runs code as the operator**, with the operator's AD rights. Treat write access to these folders as access to the operator's account.

| Folder | Who should write to it | Why |
|---|---|---|
| `Scripts\`, `Modules\`, `Dependencies\` | Only the toolkit's maintainers | Code: a change runs as whoever runs the script next |
| `Configurations\` | Only the people who decide OUs, groups and naming | Settings decide where accounts go and which groups they get |
| The Updates folder (`accounts.json` `input.path`) | Only the people who run Update-ADEmployee | Each sheet is an access-control input (next section) |
| `Logs\` | The operators, through the scripts | Records hold names and every change; keep reading rights as tight |
| `Data\` and report destinations | As each report's readers need | Reports can be saved read-only (`readOnly` in `reports.json`), which stops edits, not copies |

## The HR sheet is an access-control input

Job titles and departments in the update sheet decide group membership (Sync-ADGroups) and OU placement. A wrong title gives the wrong access, so:

- Run any sheet that changes titles or departments with `-WhatIf` first, and read the record before the real run.
- Keep the Updates folder writable only by the people who run the script.
- Leave `onUnknown` at `hold` (`employeeStandardizations.json`): a title that isn't on the site's list holds the row instead of being written.
- Refuse clears of attributes that drive access (`clearRefused` in `accounts.json`).

See [How It Works: From the HR sheet to access](How-It-Works.md#from-the-hr-sheet-to-access) for the chain one change runs through.

## Passwords

- A generated password is shown once at the console, after its account exists, for the operator to pass on. It is never written to the run record or the event log.
- A console transcript (`Start-Transcript`, or a terminal that keeps its scrollback in a file) captures it. Don't keep one while creating accounts.
- Every password, generated or typed, is checked against the domain policy before anything is written.
- Generated passwords follow a profile in `toolkit.json` (`passwordProfiles`); `accounts.json` picks the profile.

## Run records

Every run writes a JSON record under `Logs\`: who ran it, the inputs, every account and its outcome, and the error if it failed. See [How It Works: Run records](How-It-Works.md#run-records).

- **Who can read them:** records name people and every change made to them. Give `Logs\` the same care as the AD data itself.
- **Retention:** `recordRetentionDays` in `toolkit.json`. A script deletes records older than that when it starts its own; only `.json` files under `Logs\` are touched, and a `-WhatIf` run deletes nothing. Empty keeps every record.
- **Copy before you limit.** If the records must be kept longer than the limit, copy `Logs\` to safe storage before setting one.

## Scheduled runs

Three scripts are made to run without anyone at the console:

| Script | Unattended form | Notes |
|---|---|---|
| Export-ADReport | `-site {site} -p {profile} -quiet` | `-quiet`: no banner, no prompts, no closing countdown. `-site` is required |
| Sync-ADGroups | `-site {site}` | Without `-site`, an unattended run stops instead of asking |
| Sync-ADPlacement | `-site {site}` | Without `-site`, an unattended run stops instead of asking |

- **Exit code:** `0` when the run finished, `1` when it failed or its record couldn't be written. Have the scheduler alert on anything but `0`.
- **The record says why.** A failed scheduled run leaves its record in `Logs\`, with the error detail.
- **Run the scheduled form with `-WhatIf` once by hand** before scheduling it, as the account the schedule will use.
- Update-ADEmployee, Convert-ADAccount and New-UserMailbox ask questions as they go (which sheet, which account, a confirmation), so they are run by a person.

## Domain controllers

Each run uses the first domain controller in `environment.json` `domainControllers` that answers on port 9389, for every AD command in the run. An empty list lets Windows pick one. When none answers, the run stops before reading AD.
