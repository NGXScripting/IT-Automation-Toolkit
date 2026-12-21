# Configuration

Every setting the toolkit reads, file by file. The `_comment` keys in the JSON give a one-line reminder; the detail is here.

## The files

| File | Holds | Why it's a file of its own |
|---|---|---|
| [`Global\toolkit.json`](#toolkitjson) | Run records, token formats, password profiles, console detail | Shared by every system, not just AD |
| [`ActiveDirectory\environment.json`](#environmentjson) | Base OU, domain controllers, companies, sites, search scopes, org-chart rules | The directory's shape; changes rarely |
| [`ActiveDirectory\attributes.json`](#attributesjson) | Every attribute the toolkit updates, carries, stamps or reports | One definition per attribute, used by every script |
| [`ActiveDirectory\accounts.json`](#accountsjson) | Update sheets, naming, new-account defaults, conversions | How accounts are made |
| [`ActiveDirectory\employeeStandardizations.json`](#employeestandardizationsjson) | Standard job titles and departments per site, and placement | HR data that changes often; data cleanup, not access |
| [`ActiveDirectory\rbacGroupings.json`](#rbacgroupingsjson) | Department and role group rules | Access design, owned by IT |
| [`ActiveDirectory\reports.json`](#reportsjson) | Report profiles | Report layout only |
| [`ActiveDirectory\exchange.json`](#exchangejson) | Mailbox settings per site | Exchange only |

**Editing rules**

- Each script checks the settings it needs when it starts, and stops before reading AD if one is missing or wrong.
- Keys starting with `_` are comments. Nothing reads them.
- Strings are trimmed when loaded, so a stray space doesn't break a match.
- Run the script with `-WhatIf` after any change, and `.\Tests\Invoke-Tests.ps1`: `Tests\Config` checks your real configs.

## toolkit.json

| Key | What it does | Values |
|---|---|---|
| `runRecords.{script}` | Where each script writes its run record. A script with no path stops before it changes anything | A path with tokens (below) |
| `recordRetentionDays` | Run records older than this are deleted when a script starts its own. Only `.json` records under `Logs\` are touched; a `-WhatIf` run deletes nothing | Days; empty keeps every record |
| `recordPathDisplay` | How the console shows where the record went | `relative` (`Logs\...`), `full`, `none` |
| `consoleErrorDetail` | How much of a failure the console shows. The record always holds everything | `short`: the main message<br>`full`: inner error, line, stack too<br>`-Verbose`, or a failure before the record exists, always shows full |
| `tokenFormats.date`, `.time` | The format `{date}` and `{time}` use when the token doesn't give its own (`{date:MM-dd-yy}`) | .NET date formats. Keep seconds in `time`, so two runs in one minute never share a file name |
| `passwordProfiles.{name}` | Rules for generated passwords. Named per system; `accounts.json` picks one | See below |

**Run record tokens**

| Token | Becomes | Used by |
|---|---|---|
| `{Logs}` | The toolkit's Logs folder | All scripts |
| `{date}`, `{time}` | Now, in `tokenFormats`; `{date:MM-dd-yy}` gives its own format | All scripts |
| `{username}` | Who ran it, so every record shows which operator made the changes | All scripts |
| `{site}` | The run's site; `ALL` for an all-sites report | Export-ADReport, Sync-ADGroups, Sync-ADPlacement |
| `{profile}` | The report profile | Export-ADReport |
| `{name}` | The converted account | Convert-ADAccount |

A `-WhatIf` run adds `(WhatIf)` to the name.

**Password profile keys**

| Key | What it does |
|---|---|
| `length` | Total characters |
| `characterSets` | Any number of named sets, each a string of allowed characters |
| `minimumFromEach` | How many characters every set must give; the rest come from all sets together |
| `firstCharacterFrom` | Optional: the sets the first character comes from. Starting with a letter means a pasted password never begins with `=`, `+`, `-` or `@`, which Excel reads as a formula |

Leave out characters people misread (`I l 1 0 O o`), ones that are hard to hand-write (`&`), and ones that break command lines (quotes, spaces, backslashes).

## environment.json

### Directory

| Key | What it does |
|---|---|
| `baseOU` | The top of everything the toolkit manages |
| `domainControllers` | DCs to try, in order. The first whose AD Web Services port (9389) answers within `dcTimeoutSeconds` is used for every AD command in the run, and for Exchange in New-UserMailbox, so use full names (`dc1.example.com`). Empty: the one Windows picks. None answering stops the run before anything is read |
| `dcTimeoutSeconds` | How long to wait for each DC. Default 5 |
| `employeeStandardizations` | `true`: titles and departments are checked against `employeeStandardizations.json` and placed by it, and a run stops if that file is missing<br>`false` or missing: the file isn't read; nothing is standardized or placed, and Sync-ADPlacement stops<br>`Update-ADEmployee -ignoreStandards` turns it off for one run |
| `matchNearestManager` | Two managers with the same name: `true` picks the one sharing the most OU levels with the employee, silently (a tie still asks). `false` always asks. Turn it on only where same-name managers are a known problem: the pick is a guess from OU placement |

### Companies and sites

`companies` maps each company code to its name, OU and site:

```json
"HQ01": { "name": "Example Fiber LLC", "ou": "OU=HQ01", "site": "HQ" }
```

The code is what an HR sheet sends; the name is what AD's `company` attribute holds; the OU is where that company's accounts sit under the site. A code's site is always its own `site` key, never guessed.

`sites` holds one block per site code:

| Key | What it does |
|---|---|
| `name` | The site's name |
| `ou` | The site's OU under `baseOU` |
| `usersOU` | Where the site's people live. Sync-ADPlacement searches here |
| `searchOU` | The normal search for reports and Sync-ADGroups. Usually the same as `usersOU`; a list searches several |
| `searchScopes` | Scopes for this site only, combined with the ones for every site (below) |
| `properties` | Address and location values new accounts get. Each key names an `attributes.json` entry (`city`, `postalCode`, `officeLocation`); a key with no entry isn't written |
| `companyOverrides.{code}` | Property values that differ for one company at the site (another street) |

### Search scopes

Named sets of accounts that scripts skip and reports choose. See [How It Works: Sites and search scopes](How-It-Works.md#sites-and-search-scopes) for which script uses which.

| Key                          | What it does                                                                             |
| ---------------------------- | ---------------------------------------------------------------------------------------- |
| `searchScopes.{scope}.users` | Regular expressions matched against the **whole** username: `doe3` never matches `jdoe3` |
| `searchScopes.{scope}.ous`   | DN pieces under `baseOU`, matched anywhere in an account's DN                            |

A scope at the top level applies to every site; under `sites.{code}.searchScopes`, to that site only. Both are combined.

| Scope | Meant for |
|---|---|
| `service` | Service accounts, shared mailboxes, rooms |
| `admin` | Admin accounts |
| `test` | Test accounts |
| `ras` | Vendor remote access |
| `terminated` | Terminated and inactive accounts |
| `contractors` | Permanent contractors |
| `sharedContacts` | Contacts that aren't people |

Scope names are yours to choose; the ones above are what the shipped configs use.

### Org chart and managers

| Key | What it does |
|---|---|
| `reportRules.topLevelManager` | The top of the org chart. Anyone reporting to them counts, though they have no manager of their own. Everyone between a person and the top must be enabled and visible in Exchange, or that person isn't in the org chart |
| `reportRules.assumeOutsideManagersEnabled` | A manager the report can't see (outside `baseOU` or another domain, with no override): `true` counts them as in the org chart and ends the chain there; `false` takes everyone below them out |
| `managerOverrides.{displayName}` | `manager` and `upperManager` to use for a person whose real manager is outside this domain |

## attributes.json

Every attribute the toolkit touches, defined once. An entry's key (`employee`, `jobTitle`) is the name report profiles, `sortBy`, `boldColumns` and `-includeAttributes` use. Every entry can be a report column.

```json
"jobTitle": {
    "attribute": "title",
    "header": "Job Title",
    "update": { "when": "always", "lookup": "jobTitle" },
    "convert": { "carry": true }
}
```

### Entry keys

| Key | What it does |
|---|---|
| `attribute` | The AD attribute (LDAP name). Leave it out for a report-only column worked out by `report.calc` |
| `header` | The column name in sheets and reports |
| `summary` | `false` leaves the attribute out of Update-ADEmployee's change summary. The run record keeps it either way. Default `true` |

### `update`: writing from HR sheets

| Key          | What it does                                                                                                                                                                                                                                                                               |
| ------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `when`       | `always`: every update and new account<br>`create`: only when an account is created<br>`includeAttributes`: only when Update-ADEmployee runs with `-includeAttributes`<br>`match`: never written, only read to find the account when it's the match key (`accounts.json` `input.matchKey`) |
| `required`   | The column every sheet must have; rows are matched on it unless another match key is set                                                                                                                                                                                                   |
| `normalize`  | `noPeriods`, `upper`, `lower`, `date`, `boolean` (true or false only)                                                                                                                                                                                                                      |
| `dateFormat` | With `normalize: date`: how the date is written to AD                                                                                                                                                                                                                                      |
| `lookup`     | `managerDN`: a manager's name becomes their DN<br>`companyName`: a company code becomes its name<br>`jobTitle`: checked against the site's standard titles and written as the standard title, with its description<br>`department`: likewise; its OU places the account                    |
| `aliases`    | Other names a sheet uses for the column                                                                                                                                                                                                                                                    |

### `convert`: Convert-ADAccount

| Key | What it does |
|---|---|
| `carry` | `true`: the value is kept on the new object |
| `afterCreate` | Set once the new object exists, not at creation |

### `stamp`: the change note

One entry may stamp every scripted change into its attribute. `template` is the text; `{action}` becomes the word under `actions` for each action (`create`, `update`, `toUser`, `toContact`). Leave an action out and it writes no stamp.

```json
"stamp": {
    "template": "Scripted Modification - {action} by {username} on {date:MM/dd/yyyy}",
    "actions": { "create": "Creation", "update": "Update" }
}
```

### `report`: how the column looks

| Key | What it does |
|---|---|
| `calc` | A calculation shown instead of the raw value (`manager`, `upperManager`, `companyCode`, `username`, `enabled`, `exchHidden`, `objectType`, `ouPath`, `inOrgChart`) |
| `header` | A header for reports only |
| `number` | `true`: a plain whole number (no leading zero, up to 15 digits) is written as a real number, so Excel shows no "number stored as text" warning. Anything else stays text. Not with `dateFormat` |
| `dateFormat` | An Excel number format; the value is shown as a date |
| `align`, `width` | Column alignment and width |
| `replace` | `pattern` and `with`: a regular expression replace on the shown value |
| `conditionalFormat` | A list of rules, or the name of one in `conditionalFormats` at the end of the file |

## accounts.json

Drives Update-ADEmployee and Convert-ADAccount.

### `input`: the update sheet

| Key                   | What it does                                                                                                                                                                                                           |
| --------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `path`                | The Updates folder                                                                                                                                                                                                     |
| `extensions`          | File types offered (`.xlsx`, `.xlsm`, `.csv`)                                                                                                                                                                          |
| `recentCount`         | How many recent files the prompt lists, newest first. There's no age cut-off, so last week's sheet still shows                                                                                                         |
| `matchKey`            | How a row finds its account<br>`displayName` (default): the Employee column, for a directory with little structure yet<br>`employeeID` (recommended): the Employee ID column, once AD holds the IDs<br>`objectGUID`: the Object GUID column, as the `diagnostic-it` and `itaccounts` reports export it |
| `matchAttributeNames` | `true`: a column named after an entry's AD attribute (`ipPhone`) is read as that entry, besides its header and aliases                                                                                                 |
| `clearToken`          | A cell holding this text (any case) clears that attribute in AD. A blank cell changes nothing. Empty turns clearing off                                                                                                |
| `clearRefused`        | Entry keys a clear is refused for; the row is held                                                                                                                                                                     |

**Match keys in detail.** The key's column must be in the sheet. It's never written on an update, only when an account is created. With `employeeID` or `objectGUID`:

- a row with no key is skipped;
- a row whose key no account has, but whose name one has, is held, not created;
- `objectGUID` never creates: a key that finds nothing is an error;
- a different name in the sheet is a warning, never a rename;
- keys compare exactly, leading zeros included; case is ignored.

**Clears in detail.** A clear counts as a change: it's stamped, recorded and shown in the summary. On a new account there's nothing to clear, so the cell reads as blank. The match column can never be cleared.

### `name` and `username`: naming new accounts

| Key | What it does |
|---|---|
| `name.splitOn`, `name.order` | How the display name splits into surname and given name (`Doe, John` with `,` and `["sn", "givenName"]`). AD's `sn` gets the **full** surname: `Doe Sr.` stays `Doe Sr.` |
| `name.suffixes` | Dropped when working out `{sn}` for a username or email. Only letters count: periods are ignored (`Sr.` = `Sr`), and a word with no letters (`1`) is dropped too. `{sn}` is then the last word left: `Allen Doe`, `Doe Sr.` and `Doe 1` all give `doe` |
| `username.default` | The username template when no account type matches |

**Templates:** `{sn}` and `{givenName}` are lower-cased, with accents and anything AD rejects removed. `{sn:7}` takes the first 7 characters. `{n}` becomes the first free number from 1. Literal text passes through. A username from the sheet wins outright if it's free and valid. The operator always sees the result and can type another.

### `newAccount` and `accountTypes`

| Key | What it does |
|---|---|
| `newAccount.upnSuffix` | The UPN suffix for new users |
| `newAccount.enabled`, `changePasswordAtLogon`, `passwordNeverExpires`, `cannotChangePassword` | AD flags for every new user |
| `newAccount.passwordPrompt` | `generate`: one per account from the password profile, printed once after the username is agreed; one that fails the domain policy is made again<br>`perUser`: asked for each<br>`batch`: asked once, reused for every account created in the run (a conversion asks, since it makes one account)<br>Every password is checked against the domain policy before anything is written |
| `newAccount.passwordProfile` | The `toolkit.json` password profile `generate` uses |
| `accountTypes[]` | Special kinds of account, chosen by job title |
| `changeSummary` | How Update-ADEmployee shows its changes at the end<br>`grid`: Out-GridView<br>`table`: in the console, one block per person<br>`none`: not shown; the run record still has every change<br>`-grid` always opens the grid |

Each account type has a `name`, a `whenJobTitle` regular expression, a `usernameTemplate`, an optional `passwordPrompt`, and `options` that override the `newAccount` flags. One title match drives both the username and the flags, so there is no second pattern to keep in step. Typing a name that already starts with the template's prefix doesn't get the prefix twice.

### `conversion`

AD can't change an object's class, so Convert-ADAccount replaces the object:

1. The source is renamed aside, with `renameSuffix` added to its CN and display name.
2. The new object is created in the source's own OU. A conversion never moves anybody.
3. Only then is the source deleted.

**Why rename first:** the new object needs the source's CN, which must be unique in the OU. Renaming rather than deleting is the safety net: if parking or creation fails, the source is still there with every attribute and group, and the script puts back what it changed. If that fails too, the record says `failed - source left parked` and what to fix. The suffix on the display name means a run that dies halfway leaves an object the other scripts read as an aborted conversion, not a duplicate person. AD caps a CN at 64 characters, so a long name is trimmed to fit the suffix.

What a conversion keeps is set per attribute in `attributes.json` (`convert`).

## employeeStandardizations.json

Read only while `employeeStandardizations` is `true` in `environment.json`.

### `settings`

| Key | What it does |
|---|---|
| `onUnknown` | A title not in the site's list<br>`hold`: nothing is written for that person until the list or the sheet is fixed<br>`write`: written as sent, the description left alone, and flagged<br>Does nothing while standardizations are off |
| `ignoreTitles` | Regular expressions (case ignored). A matching title isn't checked and gets no description, unless the site lists it |
| `protectedDescriptions` | Regular expressions (case ignored). An account whose current description matches keeps it: termination notes, admin and service accounts |
| `placement.placeNewAccounts` | `true`: new accounts go in their department's OU<br>`false`: the company OU |
| `placement.placeUpdatedAccounts` | `true`: Update-ADEmployee also moves an account it updates (or finds unchanged) into its department's OU, for rows that send a department or company code<br>`false`: updates never move anyone |
| `placement.contactOU` | Empty keeps contacts with the users; otherwise a path under the site's OU (`OU=contacts`; `{company}` allowed) |
| `placement.exclude` | The search scopes Sync-ADPlacement and Update-ADEmployee's placement leave alone. Disabled accounts are never moved |

### `sites.{code}`

| Key | What it does |
|---|---|
| `titles.{title}` | `description` (written to AD with the title) and `aliases` (other spellings, written as the standard title) |
| `departments.{department}` | `aliases`, and `ou`: a path under the site's users OU, `{company}` standing for the person's company OU |

Matching ignores case and repeated spaces. A site with no titles or departments isn't checked.

## rbacGroupings.json

Drives Sync-ADGroups: which groups each user belongs in.

| Key | What it does |
|---|---|
| `global.exclude` | The search scopes Sync-ADGroups skips. Without this key every scope is skipped |
| `sites.{code}.departmentPrefix` | Prefix of the site's department group names |
| `sites.{code}.departments[]` | `departmentName` → `targetGroup`. Several departments can share a group |
| `sites.{code}.ungroupedTargetGroup` | The group for a department with no rule |
| `sites.{code}.rolePrefix` | Prefix of the role group names |
| `sites.{code}.roles[]` | `title` (one, or a list) → `targetGroup`. One role per person |
| `sites.{code}.ungroupedRoleGroup` | The group for a title with no rule. A blank title, or one in `ignoreTitles`, is left alone |
| `sites.{code}.unmanagedRoleGroups` | Groups that start with the role prefix but are never added to or removed from |
| `sites.{code}.groupContacts` | `true`: contacts are grouped too<br>`false`: users only, since a group does nothing for a contact |

A user is added to the new group before leaving the old one, so a failure never leaves them with no access.

## reports.json

`defaults` apply to every profile; a profile overrides any key it names. Excel options merge, so a profile's `excel` block only needs the keys it changes.

### `defaults`

| Key | What it does |
|---|---|
| `defaultProfile` | Used when a run names none |
| `customProfile` | The profile `-includeAttributes` builds on when no profile is given. With another profile, the extra columns follow its own, and ` - Custom` is added to the file name |
| `objectTypes` | `user`, `contact`, or both |
| `sortBy`, `sortDescending` | A column key (or its header); a list sorts by each in turn |
| `dateTimeFormat` | Excel format for a date and time from a file-time attribute (`pwdLastSet`) named in `-includeAttributes` |
| `maxManagerLevels` | The most manager levels a report may show, whatever `-managerLevels` or a profile asks. Level 1 is Manager, 2 Upper Manager, then Manager 3, 4 ... A chain that leaves the domain ends (blank) unless `managerOverrides` fills it |
| `managerChainEnd` | What Manager 3 and up show once a chain has ended (at the top-level manager, at someone shown before, or where it leaves the managed branch)<br>`blank`: an empty cell<br>`repeat`: the last manager again<br>Any other text (`<--`): that text<br>Manager and Upper Manager are never filled |
| `readOnly` | Save the file read-only, so readers can save a copy without changing the live one |
| `outputPath` | Where the file goes |
| `excel.template` | A workbook the report is built on, for its theme (table colors, fonts). `""` for none; delete the key to stop using templates entirely |
| `excel.headerBold`, `headerFontSize`, `headerCenter`, `autoSize`, `freezeTopRow` | Header and layout |
| `excel.fontSize`, `excel.boldColumns` | Data cells' font size, and columns whose cells are bold |

### Search scopes in a profile

| Key | Reads |
|---|---|
| `only` | Just those scopes' accounts |
| `include` | The site's normal search plus those scopes |
| `exclude` | Scopes to skip. Without it, every scope is skipped; `[]` skips nothing |

A scope named in `only` or `include` always wins over `exclude`. A profile sets `only` or `include`, not both. A raw OU (its full path with the site) works too, for that site only.

### `profiles.{name}`

| Key | What it does |
|---|---|
| `columns` | Entry keys from `attributes.json`, in order |
| `fileName` | With `{site}` |
| `description` | Shown by `-listProfiles` |
| `aliases` | Short names (`diag-hr`) |
| `managerLevels` | Manager levels to show. Without it, the profile shows its manager columns as listed |
| `enabledOnly` | Enabled accounts only |
| `requireAny` | Keep a row only if one of these columns has a value |

Any `defaults` key can be set per profile too.

## exchange.json

Drives New-UserMailbox. `defaults` apply everywhere; a site block overrides any key it names. A site with no block has no Exchange server, and the script won't guess one.

| Key | What it does |
|---|---|
| `createX400` | `true`: each new mailbox also gets an X400 address, and a mailbox missing one gets it added<br>`false`: SMTP only, `x400Template` isn't needed, and an existing mailbox is skipped<br>One setting for the whole toolkit |
| `authentication` | How the remote session signs in |
| `smtpTemplate` | The address before the `@`, as a name template: `{givenName:1}.{sn}` gives `m.obrien` for `O'Brien, Mary-Jane` |
| `collisionAttempts` | Numbered tries when the address is taken: `j.doe`, then `j.doe2` up to this many. Then the operator is asked |
| `emailAddressPolicyEnabled` | `false`: the address policy is turned off on the mailbox **before** the addresses are written, so Exchange can't add to or change them |
| `sites.{code}.connectionUri` | The Exchange PowerShell URL |
| `sites.{code}.mailboxDatabase` | The database new mailboxes go in |
| `sites.{code}.smtpDomain` | The domain after the `@` |
| `sites.{code}.x400Template` | The X400 address, per site |

**X400 detail.** The template keeps the name's capitals (`S=Doe;G=John`). Accents are dropped (`S=Munoz`), characters outside X.400's set removed, and G cut to 16 and S to 40 characters, since Exchange refuses longer. On a collision the number goes on the surname (`S=Doe2`), counted separately from the SMTP number. Both addresses are checked free before the mailbox is created.
