<#PSScriptInfo
.AUTHOR NGX Scripting
.CONTACT https://github.com/NGXScripting
#>

<#
.SYNOPSIS
    Updates Active Directory users and contacts from a spreadsheet, and optionally creates
    accounts for anyone in the sheet who is not yet in AD.

.DESCRIPTION
    Which sheet columns are read, how they're normalised and which attributes they write come from
    attributes.json (update blocks); target OUs and username schemes from accounts.json; site and
    company facts from environment.json. Job titles are checked against their site's standard titles
    in employeeStandardizations.json (when employeeStandardizations is on in environment.json; on with no file, the run
    stops before anything changes): an alias becomes the standard title, the description comes from there (never
    the sheet), and an unknown title, or no title on a new account, holds the row (settings.onUnknown).
    With employee standardizations off (employeeStandardizations in environment.json, or -ignoreStandards) titles and departments
    are written as sent, with no description from there and no placement by department.
    Changes are written row by row, then summarised in a grid (accounts.json changeSummary) and in
    a JSON run record under Logs\ActiveDirectory\Update-ADEmployee. Periods are removed from names, so 'Doe Sr., John'
    is written and matched as 'Doe Sr, John'.
    A row finds its user or contact by accounts.json input.matchKey: displayName (the default: the
    Employee column), employeeID (the Employee ID column) or objectGUID (the Object GUID column, as the IT
    reports export it). The key's column is never written on an update, only when an account is created. With
    employeeID or objectGUID the Employee column is optional: a matched row is labelled with AD's name, and a
    different name in the sheet is warned about, never written. A row with no key is skipped; a row whose key
    no account has is held, not created, when an account has its name (that account's key is empty or
    different) or when it has no name (a new account needs one); objectGUID never creates. Every account created or changed gets the
    provenance stamp from attributes.json. A cell holding accounts.json input.clearToken ('<clear>')
    clears that attribute on an update; a blank cell never changes anything. A cell holding an Excel
    error (#N/A, #VALUE! ...) or a date in a column that isn't a date is skipped with a warning. A
    match key on more than one row is held on every one of them and reported as an error, since the sheet
    can't say which row is right. If the domain controller stops answering, the run stops at that row
    instead of failing every row after it.

.PARAMETER sheet
    Sheet name (no extension) in the configured Updates folder. Omit to be prompted.

.PARAMETER worksheet
    The workbook tab to read (alias -tab). Omit, and a workbook with more than one tab asks which;
    one with a single tab reads it. Ignored for a CSV.

.PARAMETER grid
    Show the change summary in the Out-GridView window even when accounts.json's changeSummary
    says otherwise.

.PARAMETER noCreate
    Skip the account-creation prompt entirely. Updates only.

.PARAMETER includeAttributes
    Also write the attributes.json entries tagged update.when 'includeAttributes' (Office, Postal Code,
    Home Drive, Email Hidden? ...), for updates and new accounts alike. Every sheet column no update
    entry reads is listed. Without it, the columns that need it are listed and not written.
    Email is never written, with or without it (with it, the Email column is listed as having no
    update entry).

.PARAMETER createMailbox
    Give every user this run creates a mailbox, by running New-UserMailbox.ps1 for them in this
    window once the creation pass is done (alias -mail). The same as answering 'U -mail' at the
    creation prompt. Contacts get none. A failed mailbox is a warning and never undoes the update or
    the creation; the mailbox run writes its own record, and this run's record keeps its exit code
    and record path. Under -WhatIf the users who would get one are listed.

.PARAMETER ignoreStandards
    Employee standardizations off for this whole run, whatever environment.json says: titles and departments
    are written as sent (no alias swap, nothing held for an unknown or missing title), no description
    comes from there, and new accounts go to their company OU without moving anyone else. For loading
    service and test accounts. The run record's inputs say standardizations were off by the switch.

.EXAMPLE
    .\Update-ADEmployee.ps1

.EXAMPLE
    .\Update-ADEmployee.ps1 -sheet 'September Changes' -grid

.EXAMPLE
    .\Update-ADEmployee.ps1 -sheet 'September Changes' -WhatIf
    Reads everything and shows what would be updated or created, without changing AD or asking for
    passwords. The run record is written with whatIf true and '(WhatIf)' in its name.

.EXAMPLE
    .\Update-ADEmployee.ps1 -sheet 'Office Moves' -includeAttributes -WhatIf
    Shows what the sheet's Office, Postal Code or other includeAttributes columns would change.

.EXAMPLE
    .\Update-ADEmployee.ps1 -sheet 'New Hires' -mail
    Creates the new users (answer U at the prompt), then gives each one a mailbox.

.EXAMPLE
    .\Update-ADEmployee.ps1 -sheet 'Service Accounts' -ignoreStandards
    Loads accounts whose titles and departments aren't standard ones, without holding them or placing them.
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$sheet,
    [Alias('tab')][string]$worksheet,
    [switch]$grid,
    [switch]$noCreate,
    [switch]$includeAttributes,
    [Alias('mail')][switch]$createMailbox,
    [switch]$ignoreStandards
)

# Dot-sourced (VS Code's or the ISE's F5, '. .\Script.ps1'): run again in a scope of its own, then erase the
# parameter variables the dot-source left in the console, so every run starts clean. Read from
# the param block, so only this script's own parameters go (not -Verbose, -WhatIf ...), and no type is named
# that ConstrainedLanguage would refuse.
# -WhatIf:$false, or a -WhatIf run would skip the clean-up too
if ($MyInvocation.InvocationName -eq '.') {
    & $MyInvocation.MyCommand.Path @PSBoundParameters
    Remove-Variable -Name @($MyInvocation.MyCommand.ScriptBlock.Ast.ParamBlock.Parameters.Name.VariablePath.UserPath) -ErrorAction Ignore -WhatIf:$false
    return
}

#region [MODULES]

# ConstrainedLanguage (an AppLocker or WDAC policy that doesn't trust this script) blocks the .NET calls
# the modules make, so it's caught here, before they fail with a wall of errors. Silent when all is well.
# Write-Error, like a failed module import below: Write-Console lives in the modules
if ($ExecutionContext.SessionState.LanguageMode -ne 'FullLanguage') {
    Write-Error "This PowerShell session runs in $($ExecutionContext.SessionState.LanguageMode) mode (an AppLocker or WDAC policy). The toolkit needs FullLanguage: run it from a location the policy trusts, or sign the scripts. Nothing was read or changed."
    exit 1
}

# Load this toolkit copy's own modules by path, so two copies on one machine never mix.
# -Force reloads them on every run, so an edited module is never served stale from the session.
$modulesRoot = Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'Modules'
try {
    Import-Module (Join-Path $modulesRoot 'ITAT.Global.Core') -Force -ErrorAction Stop
    Import-Module (Join-Path $modulesRoot 'ITAT.ActiveDirectory.Core') -Force -ErrorAction Stop
} catch {
    Write-Error "Required module failed to load: $_"
    exit 1
}

#endregion [MODULES]

#region [FUNCTIONS]

<#
.SYNOPSIS
    Lists the newest sheets in the Updates folder and lets the operator pick one.
.DESCRIPTION
    Takes a number from the list, a name (wildcards and partial names work, across the whole
    folder), or Enter for the newest file. No age cut-off, so last week's sheet stays visible.
.PARAMETER folder
    The Updates folder.
.PARAMETER extensions
    File extensions to list, such as '.xlsx' and '.csv'.
.PARAMETER recentCount
    How many of the newest files to list.
.PARAMETER tryCount
    How many unusable answers are allowed.
.EXAMPLE
    $filePath = Select-UpdateSheet -folder $updatesFolder -extensions '.xlsx', '.csv' -recentCount 5
#>
function Select-UpdateSheet {
    param(
        [Parameter(Mandatory)][string]$folder,
        [Parameter(Mandatory)][string[]]$extensions,
        [int]$recentCount = 3,
        [int]$tryCount = 3
    )

    if (-not (Test-Path -LiteralPath $folder)) { throw "The updates folder does not exist: $folder" }

    $findSheets = {
        Get-ChildItem -LiteralPath $folder -File |
        Where-Object { $extensions -contains $_.Extension } |
        Sort-Object LastWriteTime -Descending
    }
    $allSheets = @(& $findSheets)

    # An empty folder waits for a sheet instead of ending the run
    while ($allSheets.Count -eq 0) {
        Write-Console "`nNo $($extensions -join '/') files in $folder." -kind warning
        Write-Console "Put the sheet there and type R to refresh, or press Enter to stop:" -kind prompt
        if ((Read-Host).Trim() -ne 'r') { throw "No sheet in '$folder', so there is nothing to update." }
        $allSheets = @(& $findSheets)
    }

    $recent = @($allSheets | Select-Object -First $recentCount)

    for ($attempt = 1; $attempt -le $tryCount; $attempt++) {

        Write-Console "`nSheets in $folder"
        Write-Console ''
        for ($i = 0; $i -lt $recent.Count; $i++) {
            Write-Console ("  {0}  {1,-42} {2:yyyy-MM-dd HH:mm}  {3,7:N0} KB" -f
                ($i + 1), $recent[$i].Name, $recent[$i].LastWriteTime, ($recent[$i].Length / 1KB))
        }
        if ($allSheets.Count -gt $recent.Count) {
            Write-Console "     ... and $($allSheets.Count - $recent.Count) older file(s) - type a name to reach them" -kind detail
        }

        Write-Console "`nEnter a number, a name (wildcards ok), or press Enter for #1:" -kind prompt
        $typed = (Read-Host).Trim()

        if (-not $typed) { return $recent[0].FullName }

        $picked = $typed -as [int]
        if ($null -ne $picked) {
            if ($picked -ge 1 -and $picked -le $recent.Count) { return $recent[$picked - 1].FullName }
            Write-Console "Pick a number between 1 and $($recent.Count), or type a name." -kind warning
            continue
        }

        # Anything else is a wildcard match over the whole folder, so older files are reachable. Text
        # without * or ? is matched as typed, so a name holding [ or ] finds itself
        $pattern = if ($typed -match '[\*\?]') { $typed } else { "*$([WildcardPattern]::Escape($typed))*" }

        # Not $matches: that's PowerShell's automatic variable
        $nameMatches = @($allSheets | Where-Object { $_.Name -like $pattern -or $_.BaseName -like $pattern })

        if ($nameMatches.Count -eq 1) { return $nameMatches[0].FullName }
        if ($nameMatches.Count -eq 0) {
            Write-Console "Nothing matched '$typed'." -kind warning
            continue
        }

        Write-Console "`n'$typed' matched $($nameMatches.Count) files:"
        $recent = @($nameMatches | Select-Object -First 20)
    }

    throw "No sheet selected after $tryCount attempts."
}

<#
.SYNOPSIS
    Works out which tab of a workbook to read, asking when there's more than one.
.DESCRIPTION
    A tab named on the command line must exist (any case). Otherwise a single tab is read, and with
    several the tabs are listed and the operator picks one by number or name: a workbook with a tab
    per month would otherwise be read from its first, oldest tab. There's no default, so
    Enter alone doesn't pick one.
.PARAMETER path
    The workbook's full path.
.PARAMETER worksheet
    The tab named on the command line, if any.
.PARAMETER tryCount
    How many unusable answers are allowed.
.EXAMPLE
    $worksheetName = Select-SheetTab -path $filePath -worksheet $worksheet
#>
function Select-SheetTab {
    param(
        [Parameter(Mandatory)][string]$path,
        [string]$worksheet,
        [int]$tryCount = 3
    )

    # Opened as ImportExcel's Get-ExcelSheetInfo opens it, but by literal path: ImportExcel reads '[' and ']'
    # in a file name as a wildcard and finds nothing. FileShare ReadWrite reads a sheet open in Excel
    $stream = $package = $null
    try {
        $stream = New-Object -TypeName System.IO.FileStream -ArgumentList $path, 'Open', 'Read', 'ReadWrite'
        $package = New-Object -TypeName OfficeOpenXml.ExcelPackage -ArgumentList $stream
        $tabNames = @($package.Workbook.Worksheets | ForEach-Object { [string]$_.Name })
    } catch {
        $reason = if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.Exception.Message }
        throw "Couldn't open the sheet '$(Split-Path -Leaf $path)': $reason"
    } finally {
        if ($package) { $package.Dispose() }
        if ($stream) { $stream.Dispose() }
    }

    if ($worksheet) {
        # -eq ignores case, and the workbook's own spelling is what Import-Excel is given
        $named = @($tabNames | Where-Object { $_ -eq $worksheet.Trim() })[0]
        if (-not $named) { throw "The workbook has no tab named '$worksheet'. Its tabs: $($tabNames -join ', ')" }
        return $named
    }
    if ($tabNames.Count -le 1) { return $tabNames[0] }

    Write-Console "`nThe workbook has $($tabNames.Count) tabs:"
    for ($i = 0; $i -lt $tabNames.Count; $i++) {
        Write-Console ("  {0}  {1}" -f ($i + 1), $tabNames[$i])
    }

    for ($attempt = 1; $attempt -le $tryCount; $attempt++) {
        Write-Console "`nEnter the number or name of the tab to read:" -kind prompt
        $typed = (Read-Host).Trim()

        $picked = $typed -as [int]
        if ($typed -and $null -ne $picked -and $picked -ge 1 -and $picked -le $tabNames.Count) { return $tabNames[$picked - 1] }

        $named = @($tabNames | Where-Object { $typed -and $_ -eq $typed })[0]
        if ($named) { return $named }

        Write-Console "'$typed' isn't one of the tabs. Pick a number from 1 to $($tabNames.Count), or type a tab's name." -kind warning
    }

    throw "No tab chosen after $tryCount attempts."
}

<#
.SYNOPSIS
    Loads the update sheet (Excel or CSV) and normalises every header and value.
.DESCRIPTION
    Trims everything, renames a column named by an entry's update.aliases in attributes.json to that
    entry's header ('Division' read as 'Company'), and applies each entry's update.normalize: date
    columns are parsed and written in the entry's dateFormat (Excel often stores dates as serial
    numbers), upper and lower change the case, noPeriods (the names) removes periods, and boolean
    takes true or false only. Two columns for one entry stop the import, before any change.
    A CSV is read as UTF-8 when its bytes are valid UTF-8, and as Windows-1252 (Excel's plain "CSV")
    otherwise, the same on Windows PowerShell 5.1 and PowerShell 7; every text value is put in one
    Unicode form (NFC), as the AD index's names are.
    A cell holding the clear token (any case) is left blank on the row and its column is listed in
    the row's _clear note, so every check reads it as 'no change' and only the write clears it.
    In a column the map reads, an Excel error (#N/A from a lookup) and a date-formatted cell in a
    column that isn't a date (Excel turning '1-2' into a date) are skipped with a warning, never
    written. The workbook is read through its own EPPlus package for that, opened by literal
    path so a name holding [ or ] reads; the file is never changed.
.PARAMETER path
    The sheet's full path.
.PARAMETER worksheet
    The workbook tab to read (from Select-SheetTab). Empty: the first. Not used for a CSV.
.PARAMETER attributeMap
    The map from Get-AttributeMap.
.PARAMETER matchAttributeNames
    Also read a column named after an entry's AD attribute as that entry ('ipPhone' read as
    'Extension'). accounts.json input.matchAttributeNames.
.PARAMETER clearToken
    The cell text that clears an attribute (accounts.json input.clearToken). Empty: none.
.PARAMETER matchColumn
    The header rows are matched on (accounts.json input.matchKey); the sheet must have it. Empty: the
    update.required entry's (Employee). Warnings name a row by its Employee cell when the sheet has one.
.EXAMPLE
    $fileData = Import-EmployeeSheet -path $filePath -attributeMap $attributeMap -clearToken '<clear>'
#>
function Import-EmployeeSheet {
    param(
        [Parameter(Mandatory)][string]$path,
        [Parameter(Mandatory)]$attributeMap,
        [string]$worksheet,
        [switch]$matchAttributeNames,
        [string]$clearToken,
        [string]$matchColumn
    )

    $updateEntries = @($attributeMap.entries.Values | Where-Object { $_.update })

    # A name a sheet may use -> the entry's header: the header itself, its aliases, and with
    # matchAttributeNames the attribute's own name. Hashtable keys ignore case, so 'division' matches
    # 'Division'. Each entry's update rules are found by its header
    $sheetNameToHeader = @{}
    $updateRulesFor = @{}
    foreach ($entry in $updateEntries) {
        $sheetNames = @($entry.header) + $entry.update.aliases
        if ($matchAttributeNames) { $sheetNames += $entry.attribute }
        foreach ($sheetName in $sheetNames) { $sheetNameToHeader[$sheetName] = $entry.header }
        $updateRulesFor[$entry.header] = $entry.update
    }
    # The column rows are matched on must be there; Employee names a row in warnings when it is
    $nameHeader = @($updateEntries | Where-Object { $_.update.required })[0].header
    $requiredColumn = if ($matchColumn) { $matchColumn } else { $nameHeader }

    $rows = if ([System.IO.Path]::GetExtension($path) -eq '.csv') {
        # Excel's plain "CSV" saves in the Windows code page, its "CSV UTF-8" in UTF-8, and Import-Csv guesses
        # differently on 5.1 and 7 ('Muñoz' became 'Mu?oz' on 7). The bytes decide instead: valid UTF-8 is
        # UTF-8, anything else is Windows-1252. The file itself is never changed
        $csvBytes = [System.IO.File]::ReadAllBytes($path)
        $csvText = try {
            (New-Object System.Text.UTF8Encoding($false, $true)).GetString($csvBytes)
        } catch {
            [System.Text.Encoding]::GetEncoding(1252).GetString($csvBytes)
        }
        $csvText.TrimStart([char]0xFEFF) | ConvertFrom-Csv
    } else {
        # By literal path, as Select-SheetTab opens it; never saved, so the file is never changed
        $stream = $package = $null
        try {
            $stream = New-Object -TypeName System.IO.FileStream -ArgumentList $path, 'Open', 'Read', 'ReadWrite'
            $package = New-Object -TypeName OfficeOpenXml.ExcelPackage -ArgumentList $stream
        } catch {
            if ($stream) { $stream.Dispose() }
            $reason = if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.Exception.Message }
            throw "Couldn't open the sheet '$(Split-Path -Leaf $path)': $reason"
        }
        try {
            $sheetData = if ($worksheet) { $package.Workbook.Worksheets[$worksheet] } else { @($package.Workbook.Worksheets)[0] }
            if (-not $sheetData) { throw "The workbook has no tab named '$worksheet': $path" }

            # A date cell arrives as Excel's serial number (46024), and only its format says it's a date. In a
            # column that isn't a date (Excel turning '1-2' typed into Office into a date) it's emptied here, in
            # memory, with a warning, so it's never written. The file itself isn't touched
            if ($sheetData.Dimension) {
                $lastRow = $sheetData.Dimension.End.Row
                $headerCells = @(1..$sheetData.Dimension.End.Column | ForEach-Object { $sheetData.Cells[1, $_] })
                $nameColumnNumber = @(foreach ($labelHeader in $nameHeader, $requiredColumn) { $headerCells | Where-Object { $sheetNameToHeader[([string]$_.Value).Trim()] -eq $labelHeader } | ForEach-Object { $_.Start.Column } })[0]

                foreach ($headerCell in $headerCells) {
                    $columnName = $sheetNameToHeader[([string]$headerCell.Value).Trim()]
                    if (-not $columnName -or $updateRulesFor[$columnName].normalize -contains 'date') { continue }

                    for ($rowNumber = 2; $rowNumber -le $lastRow; $rowNumber++) {
                        $cell = $sheetData.Cells[$rowNumber, $headerCell.Start.Column]
                        if ($cell.Value -isnot [ValueType] -or $cell.Value -is [bool]) { continue }

                        # Excel's built-in date and time formats, or a custom one with d, m, y or h outside quotes and brackets
                        $formatId = $cell.Style.Numberformat.NumFmtID
                        $bareFormat = [string]$cell.Style.Numberformat.Format -replace '"[^"]*"', '' -replace '\[[^\]]*\]', '' -replace '\\.', ''
                        if (($formatId -ge 14 -and $formatId -le 22) -or ($formatId -ge 45 -and $formatId -le 47) -or $bareFormat -match '[dmyh]') {
                            $rowName = if ($nameColumnNumber) { [string]$sheetData.Cells[$rowNumber, $nameColumnNumber].Value } else { "row $rowNumber" }
                            Write-Console "'$columnName' holds a date ($($cell.Text)) for '$rowName', and isn't a date column: Excel likely changed what was typed. That one field is skipped." -kind warning -hold
                            $cell.Value = $null
                        }
                    }
                }
            }

            Import-Excel -ExcelPackage $package -WorksheetName $sheetData.Name
        } finally {
            $package.Dispose()
            $stream.Dispose()
        }
    }

    if (-not $rows) { throw "The file is empty: $path" }

    # Each of the sheet's headers -> the name used from here on, worked out once
    $sheetHeaders = @($rows[0].PSObject.Properties.Name)
    $headerMap = @{}

    foreach ($originalColumn in $sheetHeaders) {
        $columnName = $originalColumn.Trim()

        if ($sheetNameToHeader.ContainsKey($columnName)) {
            $expectedName = $sheetNameToHeader[$columnName]
            # A header differing only in case is just renamed; anything else is worth a line
            if ($columnName -ne $expectedName) { Write-Console "Column '$columnName' read as '$expectedName'." -kind detail -hold }
            $columnName = $expectedName
        }

        $headerMap[$originalColumn] = $columnName
    }

    # Two columns for one entry ('Company' and 'Division'): there's no safe way to pick, so nothing runs
    $doubled = @($sheetHeaders | ForEach-Object { $headerMap[$_] } | Group-Object | Where-Object { $_.Count -gt 1 })
    if ($doubled) {
        $culprits = foreach ($group in $doubled) {
            "'$($group.Name)' ('$(@($sheetHeaders | Where-Object { $headerMap[$_] -eq $group.Name }) -join "', '")')"
        }
        throw "The sheet has more than one column for $($culprits -join ', '). Remove all but one and run again; nothing was changed."
    }

    if (@($headerMap.Values) -notcontains $requiredColumn) {
        throw "'$requiredColumn' column is missing (and no column named by its aliases in attributes.json stands for it): $path"
    }
    # The sheet's own name for the Employee column (it may be an alias), else the match column's, so a
    # warning can name the row's employee
    $requiredSource = @(foreach ($labelHeader in $nameHeader, $requiredColumn) { $headerMap.Keys | Where-Object { $headerMap[$_] -eq $labelHeader } })[0]

    $normalized = New-Object System.Collections.Generic.List[object]

    foreach ($sourceRow in $rows) {

        $normalizedRow = [ordered]@{}
        $clearedColumns = @()

        foreach ($originalColumn in $sourceRow.PSObject.Properties.Name) {

            $columnName = $headerMap[$originalColumn]
            if (-not $columnName) { continue }
            $rawValue = $sourceRow.$originalColumn

            if ($null -eq $rawValue -or [string]::IsNullOrWhiteSpace([string]$rawValue)) {
                $normalizedRow[$columnName] = $null
                continue
            }

            # The clear token: blank on the row, so lookups, titles and placement read 'no change'; listed for the write
            if ($clearToken -and ([string]$rawValue).Trim() -eq $clearToken) {
                $normalizedRow[$columnName] = $null
                $clearedColumns += $columnName
                continue
            }

            $rules = $updateRulesFor[$columnName]

            # An Excel error from a lookup or formula would be written to AD as that text
            if ($rules -and ([string]$rawValue).Trim() -match '^#(N/A|VALUE!|REF!|DIV/0!|NUM!|NAME\?|NULL!|SPILL!|CALC!|GETTING_DATA)$') {
                Write-Console "'$columnName' holds the Excel error $(([string]$rawValue).Trim()) for '$($sourceRow.$requiredSource)'. That one field is skipped." -kind warning -hold
                $normalizedRow[$columnName] = $null
                continue
            }

            if ($rules -and $rules.normalize -contains 'boolean') {
                # AD wants a real true or false; anything else would be refused, so it's skipped with a warning
                $normalizedRow[$columnName] = switch (([string]$rawValue).Trim()) {
                    'true' { $true }
                    'false' { $false }
                    default {
                        Write-Console "'$columnName' takes true or false, not '$rawValue', for '$($sourceRow.$requiredSource)'. That one field is skipped." -kind warning -hold
                        $null
                    }
                }
            } elseif ($rules -and $rules.normalize -contains 'date') {

                $parsedDate = $null

                if ($rawValue -is [datetime]) {
                    $parsedDate = $rawValue
                } elseif ($rawValue -is [double] -or $rawValue -is [int]) {
                    $parsedDate = [datetime]::FromOADate($rawValue)
                } else {
                    $attempt = [datetime]::MinValue
                    if ([datetime]::TryParse([string]$rawValue, [ref]$attempt)) { $parsedDate = $attempt }
                }

                if ($parsedDate) {
                    # Escaped, '/' and ':' stay as typed rather than becoming the culture's separators
                    $normalizedRow[$columnName] = $parsedDate.ToString(($rules.dateFormat -replace '([/:])', '\$1'))
                } else {
                    Write-Console "Unparseable '$columnName' value ('$rawValue') for '$($sourceRow.$requiredSource)'. That one field is skipped." -kind warning -hold
                    $normalizedRow[$columnName] = $null
                }
            } else {
                # One Unicode form (é as one character, not e plus an accent mark), as the AD index's keys are
                $text = ([string]$rawValue).Trim().Normalize([System.Text.NormalizationForm]::FormC)
                # In the order listed. noPeriods: no periods in names, that's the standard, whatever the sheet sends
                foreach ($rule in @($rules.normalize)) {
                    switch ($rule) {
                        'upper' { $text = $text.ToUpper() }
                        'lower' { $text = $text.ToLower() }
                        'noPeriods' { $text = ($text -replace '\.', '').Trim() }
                    }
                }
                $normalizedRow[$columnName] = $text
            }
        }

        # A row with nothing in it is a blank line in the sheet, not an employee: dropped here, quietly,
        # so it never reaches the row count or the record
        if (-not @($normalizedRow.Values | Where-Object { $null -ne $_ }).Count -and -not $clearedColumns.Count) {
            continue
        }
        if ($clearedColumns.Count) { $normalizedRow['_clear'] = $clearedColumns }

        $normalized.Add([PSCustomObject]$normalizedRow)
    }

    return $normalized
}

<#
.SYNOPSIS
    Builds the AD attributes to write for one sheet row.
.DESCRIPTION
    Writes every attributes.json entry whose update.when is 'always' (and 'includeAttributes' with
    that switch), from its column. A lookup turns the sheet's value into what AD stores: managerDN
    resolves a display name to a DN, companyName a company code to its name, and jobTitle adds the
    standard title's description (employeeStandardizations.json, checked before the pass). Blank cells are
    skipped, never written; true and false stay booleans. A column in the row's _clear note (the
    clear token) gives its attribute a $null value, meaning clear it; a cleared job title clears
    the description with it. Get-NewAccountAttributes drops those, so creation ignores them.
    The match key's attribute (-matchAttribute) is left out: an update never changes it.
.PARAMETER employee
    One normalised sheet row.
.PARAMETER attributeMap
    The map from Get-AttributeMap.
.PARAMETER companies
    The lookups from Get-CompanyLookup.
.PARAMETER includeAttributes
    Also write the entries tagged 'includeAttributes'.
.PARAMETER userIndex
    The run's user index (Get-ADAccountIndex), where a manager's name is looked up first.
.PARAMETER userOU
    The DN of the OU the account is in, or will be created in; picks between managers with the
    same name (Resolve-ManagerDN).
.PARAMETER matchAttribute
    The attribute rows are matched on (accounts.json input.matchKey); never written. Left empty when
    an account is created, so a new account gets its key.
.EXAMPLE
    $updateProperties = Get-UpdateProperties -employee $employee -attributeMap $attributeMap -companies $companies
#>
function Get-UpdateProperties {
    param(
        [Parameter(Mandatory)]$employee,
        [Parameter(Mandatory)]$attributeMap,
        [Parameter(Mandatory)][hashtable]$companies,
        [switch]$includeAttributes,
        [hashtable]$userIndex,
        [string]$userOU,
        [string]$matchAttribute
    )

    $updateProperties = @{}
    $updateEntries = @($attributeMap.entries.Values | Where-Object { $_.update })
    $nameColumn = @($updateEntries | Where-Object { $_.update.required })[0].header
    # Who the row is in a warning: the run's label (AD's name when the sheet has none), else the sheet's name
    $rowLabel = if ($employee._label) { $employee._label } else { [string]$employee.$nameColumn }

    foreach ($entry in $updateEntries) {

        if ($entry.update.when -ne 'always' -and -not ($includeAttributes -and $entry.update.when -eq 'includeAttributes')) { continue }
        # How employees are told apart: changing it on a match would lose them on the next run
        if ($matchAttribute -and $entry.attribute -eq $matchAttribute) { continue }

        # $null means clear it; the description belongs to the title, so it goes with it
        if (@($employee._clear) -contains $entry.header) {
            $updateProperties[$entry.attribute] = $null
            if ($entry.update.lookup -eq 'jobTitle') { $updateProperties['description'] = $null }
            continue
        }

        $value = $employee.($entry.header)
        if ($null -eq $value -or [string]::IsNullOrWhiteSpace([string]$value)) { continue }

        # Lookups warn and carry on, so one typo doesn't cost the rest of the row
        switch ($entry.update.lookup) {
            'managerDN' {
                $managerDN = Resolve-ManagerDN -managerName ([string]$value) -userOU $userOU -userIndex $userIndex
                if ($managerDN) {
                    $updateProperties[$entry.attribute] = $managerDN
                } else {
                    Write-Console "$($entry.header) '$value' could not be resolved for '$rowLabel'. $($entry.header) left unchanged." -kind warning -hold
                }
            }
            'jobTitle' {
                # Already checked against employeeStandardizations.json: the value is the standard title (an alias was
                # replaced), and a listed title brings its site's description
                $updateProperties[$entry.attribute] = [string]$value
                if ($employee._hr -and $employee._hr.title -and $employee._hr.title.detail) { $updateProperties['description'] = $employee._hr.title.detail }
            }
            'companyName' {
                $companyName = $companies.codeToName[[string]$value]
                if ($companyName) {
                    $updateProperties[$entry.attribute] = $companyName
                } else {
                    Write-Console "Unknown company code '$value' for '$rowLabel'. $($entry.header) left unchanged." -kind warning -hold
                }
            }
            default { $updateProperties[$entry.attribute] = if ($value -is [bool]) { $value } else { [string]$value } }
        }
    }

    return $updateProperties
}

<#
.SYNOPSIS
    Builds the full attribute set for a new user or contact.
.DESCRIPTION
    The row's attributes (Get-UpdateProperties), plus the name parts, the site's address
    attributes (a value from the sheet wins) and the creation stamp from attributes.json. Empty
    values are dropped.
.PARAMETER employee
    One normalised sheet row.
.PARAMETER nameParts
    @{ sn; givenName } split from the display name.
.PARAMETER siteDetails
    The address properties from Get-SiteDetails, or $null. Each is written to the attribute of the attributes.json
    entry with the same key (city -> l); a property with no such entry is not written.
.PARAMETER attributeMap
    The map from Get-AttributeMap.
.PARAMETER companies
    The lookups from Get-CompanyLookup.
.PARAMETER includeAttributes
    Also write the entries tagged 'includeAttributes'.
.PARAMETER userIndex
    The run's user index, handed to Get-UpdateProperties for the manager lookup.
.PARAMETER userOU
    The OU the account will be created in, handed to Get-UpdateProperties for the manager lookup.
.EXAMPLE
    $accountParams = Get-NewAccountAttributes -employee $row -nameParts $nameParts -siteDetails $siteDetails -attributeMap $attributeMap -companies $companies
#>
function Get-NewAccountAttributes {
    param(
        [Parameter(Mandatory)]$employee,
        [Parameter(Mandatory)][hashtable]$nameParts,
        $siteDetails,
        [Parameter(Mandatory)]$attributeMap,
        [Parameter(Mandatory)][hashtable]$companies,
        [switch]$includeAttributes,
        [hashtable]$userIndex,
        [string]$userOU
    )

    $nameColumn = @($attributeMap.entries.Values | Where-Object { $_.update -and $_.update.required })[0].header
    $displayName = [string]$employee.$nameColumn

    $attributes = Get-UpdateProperties -employee $employee -attributeMap $attributeMap -companies $companies -includeAttributes:$includeAttributes -userIndex $userIndex -userOU $userOU

    $attributes['sn'] = $nameParts.sn
    $attributes['givenName'] = $nameParts.givenName
    $attributes['displayName'] = $displayName

    if ($siteDetails) {
        # A site property names its attributes.json entry (city -> l), so the attribute is defined once
        foreach ($siteProperty in $siteDetails.PSObject.Properties) {
            $siteEntry = $attributeMap.entries[$siteProperty.Name]
            if (-not $siteEntry -or -not $siteEntry.attribute) { continue }
            # A value from the sheet (an -includeAttributes column) is more specific than the site's
            if ($siteProperty.Value -and -not $attributes.ContainsKey($siteEntry.attribute)) { $attributes[$siteEntry.attribute] = $siteProperty.Value }
        }
    }

    if ($attributeMap.stamps['create']) {
        foreach ($stamp in $attributeMap.stamps['create'].GetEnumerator()) { $attributes[$stamp.Key] = $stamp.Value }
    }

    foreach ($key in @($attributes.Keys)) {
        if ([string]::IsNullOrWhiteSpace([string]$attributes[$key])) { $attributes.Remove($key) }
    }

    return @{
        Name            = $displayName
        OtherAttributes = $attributes
    }
}

<#
.SYNOPSIS
    Lists the attributes that differ between what AD holds and what is about to be written.
.DESCRIPTION
    Case counts: 'lube tech' in AD and 'Lube Tech' in the sheet is a change, so a corrected capital
    letter is written.
.PARAMETER oldProperties
    Current values from AD.
.PARAMETER newProperties
    Values about to be written.
.PARAMETER employeeName
    Added to each change, for the console table.
.EXAMPLE
    $changes = @(Compare-Properties -oldProperties $currentValues -newProperties $updateProperties -employeeName 'Doe, John')
#>
function Compare-Properties {
    param(
        [hashtable]$oldProperties,
        [hashtable]$newProperties,
        [string]$employeeName
    )

    $changes = New-Object System.Collections.Generic.List[object]

    foreach ($propertyName in $newProperties.Keys) {

        $oldValue = [string]$oldProperties[$propertyName]
        $newValue = [string]$newProperties[$propertyName]

        # -cne: a capital letter corrected ('lube tech' to 'Lube Tech') is a change too. Manager DNs
        # come from AD on both sides and true/false read the same, so neither turns up as a false change
        if ($oldValue -cne $newValue) {
            $changes.Add([PSCustomObject]@{
                    Employee = $employeeName
                    Property = $propertyName
                    OldValue = $oldValue
                    NewValue = $newValue
                })
        }
    }

    return $changes
}

<#
.SYNOPSIS
    Builds one employee entry for the run record. Every sheet row gets exactly one.
.PARAMETER employee
    The display name, or empty for a blank row.
.PARAMETER outcome
    updated, noChange, created, notFound, failed or skipped. A fixed list, so a typo fails here
    instead of becoming a new category in the record.
.PARAMETER type
    'user', 'contact' or empty.
.PARAMETER detail
    Why, for skipped, failed and notFound rows.
.PARAMETER username
    The new account's logon name, for created users.
.PARAMETER changes
    The attribute changes. Pass a plain array, not a List (a stored List breaks with
    'Argument types do not match').
.EXAMPLE
    $employeeRecord += New-EmployeeRecord -employee 'Doe, John' -outcome 'noChange' -type 'user'
#>
function New-EmployeeRecord {
    param(
        [Parameter(Mandatory)][AllowEmptyString()][string]$employee,

        [Parameter(Mandatory)]
        [ValidateSet('updated', 'noChange', 'created', 'notFound', 'failed', 'skipped')]
        [string]$outcome,

        [ValidateSet('', 'user', 'contact')]
        [string]$type = '',

        [string]$detail = '',

        [string]$username = '',

        $changes = @()
    )

    return [PSCustomObject]@{
        employee = $employee
        type     = $type
        outcome  = $outcome
        username = $username
        detail   = $detail
        changes  = @($changes)
    }
}

<#
.SYNOPSIS
    Shows what the run changed, one row per person: in an Out-GridView window, as a list in this window, or not at all.
.DESCRIPTION
    For the operator's eyes only, built from the run record's items; the record keeps every change as it
    was written. One column per attribute that changed for anyone, named by its attributes.json header
    and in that file's order; entries with "summary": false are left out. An update reads 'old → new', a
    new account shows its values, a manager shows as a name rather than a DN. OU is where a new account
    was created, or an updated account's move. Rows with nothing to show (no change, held, skipped) are
    left out.
.PARAMETER items
    The run record's employee entries (New-EmployeeRecord), with their changes, placement and OU.
.PARAMETER attributeMap
    From Get-AttributeMap.
.PARAMETER view
    grid, table or none (accounts.json changeSummary). table prints one block per person, filled cells only.
.EXAMPLE
    Show-ChangeSummary -items $employeeRecord -attributeMap $attributeMap -view 'grid'
#>
function Show-ChangeSummary {
    param(
        [array]$items,
        [Parameter(Mandatory)]$attributeMap,
        [ValidateSet('grid', 'table', 'none')]
        [string]$view = 'grid'
    )

    if ($view -eq 'none') { return }

    # Attribute -> its entry, and each header's place in attributes.json. Two entries can share an
    # attribute (company, telephoneNumber); the one that updates it names the column
    $entryFor = @{}
    foreach ($entry in $attributeMap.entries.Values) {
        if ($entry.attribute -and (-not $entryFor.ContainsKey($entry.attribute) -or $entry.update)) { $entryFor[$entry.attribute] = $entry }
    }
    $positionOf = @{}
    foreach ($entry in $attributeMap.entries.Values) {
        if ($entry.attribute -and $entryFor[$entry.attribute] -eq $entry) { $positionOf[$entry.header] = $positionOf.Count }
    }
    $managerAttribute = @($attributeMap.entries.Values | Where-Object { $_.update -and $_.update.lookup -eq 'managerDN' } | ForEach-Object { $_.attribute })[0]

    $rows = @()
    $usedHeaders = @{}
    foreach ($item in @($items | Sort-Object employee)) {
        $placement = if ($item.PSObject.Properties['placement']) { $item.placement } else { $null }
        $isMove = $placement -and $placement.outcome -in @('done', 'failed')
        if ($item.outcome -notin @('created', 'updated') -and -not $isMove) { continue }

        $action = if ($item.outcome -eq 'created') {
            if ($item.type -eq 'contact') { 'created contact' } else { "created user $($item.username)" }
        } elseif ($item.outcome -eq 'updated') { 'updated' } else { 'moved' }

        $cells = @{}
        foreach ($change in @($item.changes)) {
            $entry = $entryFor[[string]$change.attribute]
            if ($entry -and -not $entry.summary) { continue }
            # An attribute attributes.json doesn't know keeps its AD name, after the known ones
            $header = if ($entry) { $entry.header } else { [string]$change.attribute }
            if (-not $positionOf.ContainsKey($header)) { $positionOf[$header] = 1000 + $positionOf.Count }

            $oldValue = [string]$change.old
            $newValue = [string]$change.new
            if ($change.attribute -eq $managerAttribute) {
                $oldValue = [string](Get-NameFromDN $oldValue)
                $newValue = [string](Get-NameFromDN $newValue)
            }
            $cells[$header] = if ($item.outcome -eq 'created') { $newValue } elseif ($change.PSObject.Properties['cleared']) { "$oldValue → (cleared)" } elseif ($oldValue) { "$oldValue → $newValue" } else { "(blank) → $newValue" }
            $usedHeaders[$header] = $true
        }

        if ($item.outcome -eq 'created' -and $item.PSObject.Properties['ou'] -and $item.ou) {
            $cells['OU'] = Get-OUPath $item.ou
        } elseif ($isMove) {
            $cells['OU'] = "$(Get-OUPath $placement.from) → $(Get-OUPath $placement.to)$(if ($placement.outcome -eq 'failed') { '  (move failed)' })"
        }

        $rows += [PSCustomObject]@{ employee = [string]$item.employee; action = $action; cells = $cells }
    }

    if ($rows.Count -eq 0) {
        Write-Console "No attribute changes were made."
        return
    }

    # Every row gets every column (the grid needs one shape); OU goes last
    $headers = @($usedHeaders.Keys | Sort-Object { $positionOf[$_] })
    if (@($rows | Where-Object { $_.cells.ContainsKey('OU') }).Count) { $headers += 'OU' }
    $summaryRows = @(foreach ($row in $rows) {
            $shown = [ordered]@{ Employee = $row.employee; Action = $row.action }
            foreach ($header in $headers) { $shown[$header] = [string]$row.cells[$header] }
            [PSCustomObject]$shown
        })

    if ($view -eq 'table') {
        # A wide table would be cut at the window's edge, so each person is a block of their filled cells
        @(foreach ($summaryRow in $summaryRows) {
                $filled = [ordered]@{}
                foreach ($cell in $summaryRow.PSObject.Properties) { if ($cell.Value) { $filled[$cell.Name] = $cell.Value } }
                [PSCustomObject]$filled
            }) | Format-List | Out-Host
        return
    }

    # Out-GridView needs a desktop session; without one the record still holds every change
    try {
        $summaryRows | Out-GridView -Title "Change Summary"
    } catch {
        Write-Console "The change grid could not open ($($_.Exception.Message)). Every change is in the run record." -kind warning
    }
}

#endregion [FUNCTIONS]

#region [MAIN]

$exitCode = 0

# -Verbose on this script doesn't reach module functions, so it's forwarded to Write-ErrorReport.
$verboseRequested = ($VerbosePreference -ne 'SilentlyContinue')

# Set before the try, so catch and finally can tell whether a record exists yet
$runRecord = $null
$recordPath = $null
$recordWarned = $false

# Brings the run record up to date and writes it: at the start, after each pass, and in finally.
# Dot-sourced ('. $saveRecord'), so it reads and sets this script's own variables. A failed write is
# not fatal (AD may already have changed) but exits 1, so an unattended run shows it; warned once.
$saveRecord = {
    if (-not $runRecord) { return }

    $runRecord.inputs.createMode = $createMode
    $runRecord.inputs.createMailbox = $mailboxRequested
    $runRecord.inputs.mailboxRun = $mailboxRun
    $runRecord.counts.updated = $updatedCount
    $runRecord.counts.noChange = $noChangeCount
    $runRecord.counts.created = ($usersCreated + $contactsCreated)
    $runRecord.counts.moved = $movedCount
    $runRecord.counts.notFound = $missingEmployees.Count
    $runRecord.counts.failed = $errorRows.Count
    $runRecord.counts.skipped = $skippedCount
    $runRecord.items = $employeeRecord
    $runRecord.warnings = $runWarnings

    try {
        Export-JsonRecord -record $runRecord -path $recordPath | Out-Null
    } catch {
        $exitCode = 1
        if (-not $recordWarned) {
            Write-Console "Could not write the run record to '$recordPath': $($_.Exception.Message)" -kind warning
            $recordWarned = $true
        }
    }
}

try {
    Show-ScriptBanner -scriptPath $PSCommandPath
    # -WhatIf: every change is checked with ShouldProcess and skipped; the record says what would have happened
    if ($WhatIfPreference) { Write-Console "WhatIf: nothing will be changed. The run record shows what would have happened." -kind warning }

    # --- Configuration ---------------------------------------------------------
    $config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'accounts', 'attributes' -optional 'employeeStandardizations'
    if ($sheet) { $sheet = $sheet.Trim() }
    $accountsConfig = $config['accounts']

    # Which sheet column does what comes from attributes.json: checked now, before anything is read
    $attributeMap = Get-AttributeMap -config $config
    $updateEntries = @($attributeMap.entries.Values | Where-Object { $_.update })
    $nameColumn = @($updateEntries | Where-Object { $_.update.required })[0].header
    # The key a row finds its account by; missing means displayName, the Employee column
    $matchKey = if ($accountsConfig.input.matchKey) { [string]$accountsConfig.input.matchKey } else { 'displayName' }
    $matchKey = @('displayName', 'employeeID', 'objectGUID' | Where-Object { $_ -eq $matchKey })[0]
    if (-not $matchKey) { throw "accounts.json input.matchKey is '$($accountsConfig.input.matchKey)'; use displayName, employeeID or objectGUID." }
    $matchEntry = @($updateEntries | Where-Object { $_.attribute -eq $matchKey })[0]
    if (-not $matchEntry) { throw "accounts.json input.matchKey is '$matchKey', but no attributes.json entry with an update block reads '$matchKey'." }
    $matchColumn = $matchEntry.header
    $byName = $matchKey -eq 'displayName'
    # A username column is only read when an account is created; it overrides the generated name
    $usernameColumn = @($updateEntries | Where-Object { $_.update.when -eq 'create' -and $_.attribute -eq 'sAMAccountName' } | ForEach-Object { $_.header })[0]
    $managerEntry = @($updateEntries | Where-Object { $_.update.lookup -eq 'managerDN' })[0]
    # Knowing the company column tells an unknown code apart from a sheet with no company column
    $companyEntry = @($updateEntries | Where-Object { $_.update.lookup -eq 'companyName' })[0]
    $companyColumn = if ($companyEntry) { $companyEntry.header } else { $null }

    # The job title drives username schemes: the sheet column written to 'title'
    $jobTitleColumn = @($updateEntries | Where-Object { $_.attribute -eq 'title' } | ForEach-Object { $_.header })[0]
    if (-not $jobTitleColumn) {
        Write-Console "No update entry in attributes.json writes 'title', so job-title username schemes cannot match." -kind warning -hold
    }
    # Standard job titles and their descriptions (employeeStandardizations.json), read by the jobTitle lookup
    $standards = Get-Standardizations -config $config -ignoreStandards:$ignoreStandards
    $standardizations = if ($standards.enabled) { 'on' } elseif ($ignoreStandards) { 'off (-ignoreStandards)' } else { 'off (environment.json)' }
    $titleCheckColumn = @($updateEntries | Where-Object { $_.update.lookup -eq 'jobTitle' } | ForEach-Object { $_.header })[0]
    $departmentCheckColumn = @($updateEntries | Where-Object { $_.update.lookup -eq 'department' } | ForEach-Object { $_.header })[0]

    # Checked now, not after a successful run, which is the wrong moment to find it missing
    $runRecordPath = [string](Get-ToolkitConfig -system 'Global' -configs 'toolkit')['toolkit'].runRecords.'Update-ADEmployee'
    if (-not $runRecordPath) { throw "toolkit.json's runRecords has no path for Update-ADEmployee." }

    # How the changes are shown at the end, checked now rather than after every write.
    # -grid forces the grid; otherwise accounts.json decides (grid when it doesn't say)
    $summaryView = if ($accountsConfig.changeSummary) { [string]$accountsConfig.changeSummary } else { 'grid' }
    if ($grid) { $summaryView = 'grid' }
    if ($summaryView -notin @('grid', 'table', 'none')) {
        throw "accounts.json changeSummary is '$summaryView'; use grid, table or none."
    }

    # How new users get their password, checked now too. generate makes one per account from a
    # toolkit.json password profile and prints it; perUser and batch ask
    $passwordMode = if ($accountsConfig.newAccount.passwordPrompt) { [string]$accountsConfig.newAccount.passwordPrompt } else { 'perUser' }
    if ($passwordMode -notin @('generate', 'perUser', 'batch')) {
        throw "accounts.json newAccount.passwordPrompt is '$passwordMode'; use generate, perUser or batch."
    }
    # An account type may set its own mode (LTO: batch, one typed password for every LTO this run)
    foreach ($typeRule in @($accountsConfig.accountTypes)) {
        if ($typeRule.passwordPrompt -and [string]$typeRule.passwordPrompt -notin @('generate', 'perUser', 'batch')) { throw "accounts.json accountTypes '$($typeRule.name)' passwordPrompt is '$($typeRule.passwordPrompt)'; use generate, perUser or batch." }
    }
    $passwordProfileName = if ($accountsConfig.newAccount.passwordProfile) { [string]$accountsConfig.newAccount.passwordProfile } else { 'activeDirectory' }

    # The clear token and the entries it's refused for, checked now: a typo in a key would otherwise let a clear through
    $clearToken = [string]$accountsConfig.input.clearToken
    $clearRefusedHeaders = @(foreach ($refusedKey in @($accountsConfig.input.clearRefused | Where-Object { $_ })) {
            $refusedEntry = $attributeMap.entries[[string]$refusedKey]
            if (-not $refusedEntry -or -not $refusedEntry.update) { throw "accounts.json input.clearRefused names '$refusedKey', which isn't an attributes.json entry with an update block." }
            $refusedEntry.header
        })

    # --- Resolve and import the sheet ------------------------------------------
    # Asked before modules load, so the operator isn't kept waiting first
    $updatesFolder = Expand-PathToken -text ([string]$accountsConfig.input.path)
    $extensions = @($accountsConfig.input.extensions)

    if ($sheet) {
        $filePath = $null
        foreach ($extension in $extensions) {
            $candidate = Join-Path $updatesFolder "$sheet$extension"
            if (Test-Path -LiteralPath $candidate) {
                $filePath = $candidate
                break
            }
        }
        if (-not $filePath) {
            throw "No file named '$sheet' with extension $($extensions -join ', ') was found in '$updatesFolder'."
        }
    } else {
        $recentCount = if ($accountsConfig.input.recentCount) { [int]$accountsConfig.input.recentCount } else { 5 }

        $filePath = Select-UpdateSheet -folder $updatesFolder -extensions $extensions -recentCount $recentCount
    }

    Write-Console 'Loading' -kind section
    Write-Console "Using: $(Split-Path -Leaf $filePath)"

    Initialize-ExternalModules -modules 'ImportExcel', 'ActiveDirectory'

    # One domain controller that answers, used by every AD command in the run
    $domainController = Connect-DomainController -config $config
    Write-Console "Domain controller: $domainController" -kind detail

    # A workbook's tab: named, the only one, or picked at a prompt. A CSV has none
    $worksheetName = ''
    if ([System.IO.Path]::GetExtension($filePath) -eq '.csv') {
        if ($worksheet) { Write-Console "-worksheet is ignored: a CSV has no tabs." -kind warning }
    } else {
        $worksheetName = Select-SheetTab -path $filePath -worksheet $worksheet
        Write-Console "Tab: $worksheetName"
    }

    $fileData = Import-EmployeeSheet -path $filePath -worksheet $worksheetName -attributeMap $attributeMap -matchAttributeNames:([bool]$accountsConfig.input.matchAttributeNames) -clearToken $clearToken -matchColumn $matchColumn
    Write-Console "Imported $(@($fileData).Count) rows."
    # Every row's key, in the form AD's is indexed in, and its label: the sheet's name, else its key until
    # it matches (then AD's name). By key the Employee column is optional
    foreach ($row in $fileData) {
        $rowKey = ConvertTo-MatchKey -matchKey $matchKey -value $row.$matchColumn
        $row | Add-Member -Force -NotePropertyName '_key' -NotePropertyValue $rowKey
        $rowLabel = if ([string]$row.$nameColumn) { [string]$row.$nameColumn } elseif ($rowKey) { "$matchColumn '$rowKey'" } else { '' }
        $row | Add-Member -Force -NotePropertyName '_label' -NotePropertyValue $rowLabel
    }

    # Nothing in the sheet is ignored silently: without -includeAttributes, the columns that need it;
    # with it, every column no update entry reads
    $columnWarnings = @()
    if (@($fileData).Count) {
        # _clear, _key and _label are the run's own notes, not sheet columns
        $sheetColumns = @($fileData[0].PSObject.Properties.Name | Where-Object { $_ -notin '_clear', '_key', '_label' })
        $unwritten = if ($includeAttributes) {
            @($sheetColumns | Where-Object { @($updateEntries.header) -notcontains $_ })
        } else {
            @($sheetColumns | Where-Object { @($updateEntries | Where-Object { $_.update.when -eq 'includeAttributes' } | ForEach-Object { $_.header }) -contains $_ })
        }
        if ($unwritten) {
            $reason = if ($includeAttributes) { 'no update entry in attributes.json' } else { 'needs -includeAttributes' }
            Write-Console "Not written ($reason): $($unwritten -join ', ')." -kind warning -hold
            $columnWarnings += [PSCustomObject]@{ item = ''; category = 'column'; message = "$reason, so not written: $($unwritten -join ', ')" }
        }
    }

    # --- Lookups, built once ---------------------------------------------------
    $companies = Get-CompanyLookup -config $config
    # Department and company too: an updated account's OU is checked against them
    $accountIndex = Get-ADAccountIndex -config $config -properties 'Department', 'Company' -matchKey $matchKey

    # Read with ['key'] once, and checked: dotted access on a collection silently enumerates it
    if ($accountIndex -isnot [hashtable]) {
        throw "Get-ADAccountIndex returned a $($accountIndex.GetType().FullName) instead of a hashtable - it emitted more than one object. Check for a stray uncaptured value in that function."
    }

    # Not '[hashtable]$userIndex = ...': casting $null to [hashtable] gives $null without complaint
    $userIndex = $accountIndex['users']
    $contactIndex = $accountIndex['contacts']
    # By the match key: the name indexes themselves when matching by name
    $keyUsers = $accountIndex['keyUsers']
    $keyContacts = $accountIndex['keyContacts']

    foreach ($indexCheck in @(
            @{ name = 'users'; value = $userIndex }
            @{ name = 'contacts'; value = $contactIndex }
            @{ name = 'keyUsers'; value = $keyUsers }
            @{ name = 'keyContacts'; value = $keyContacts }
        )) {
        if ($null -eq $indexCheck.value) {
            throw "Get-ADAccountIndex returned no '$($indexCheck.name)' key. Keys present: $((@($accountIndex.Keys) | Sort-Object) -join ', ')"
        }
        if ($indexCheck.value -isnot [System.Collections.IDictionary]) {
            throw "Get-ADAccountIndex's '$($indexCheck.name)' is a $($indexCheck.value.GetType().FullName), not a dictionary."
        }
    }

    Write-Console "AD index: $($userIndex.Count) users, $($contactIndex.Count) contacts." -kind detail

    $updatedCount = 0
    $noChangeCount = 0
    $skippedCount = 0
    $usersCreated = 0
    $contactsCreated = 0
    # Mailboxes: asked for by -createMailbox or 'U -mail' at the creation prompt
    $mailboxRequested = [bool]$createMailbox
    $createdUsernames = @()
    $mailboxRun = $null
    $missingEmployees = New-Object System.Collections.Generic.List[object]
    $errorRows = New-Object System.Collections.Generic.List[string]

    # Interactive answers are recorded as values, so a future -quiet run can supply them as parameters
    $createMode = 'notPrompted'

    # Plain arrays, not List[object]: a stored List breaks with 'Argument types do not match'
    $employeeRecord = @()
    $runWarnings = @($columnWarnings)

    # One key on several rows: the sheet can't say which row is right, so none is applied: all are
    # held, shown as an error. Group-Object ignores case, as AD does
    $sheetDuplicates = @{}
    foreach ($keyGroup in @($fileData | Where-Object { $_._key } | Group-Object { $_._key } | Where-Object { $_.Count -gt 1 })) {
        $sheetDuplicates[$keyGroup.Name] = $keyGroup.Count
        $keyLabel = if ($byName) { $keyGroup.Name } else { "$matchColumn '$($keyGroup.Name)'" }
        $errorRows.Add("${keyLabel}: on $($keyGroup.Count) rows of the sheet, so none was applied. Keep one row and run again")
        $exitCode = 1
    }

    # --- Job titles and departments (employeeStandardizations.json), checked before any write --
    # A row's site is its company code's, or for an existing account the site its OU sits in. An alias
    # becomes the standard name here, so everything after (descriptions, account types, OUs) reads that
    # Off: nothing is checked, so every value goes to AD as sent
    if ($standards.enabled -and ($titleCheckColumn -or $departmentCheckColumn)) {
        $environment = $config['environment']
        $siteOUs = @($environment.sites.PSObject.Properties | Where-Object { $_.Name -notlike '_*' } | ForEach-Object {
                @{ code = $_.Name; dn = "$($_.Value.ou),$($environment.baseOU)" }
            })
        $unknownValues = [ordered]@{}
        $aliasesShown = @{}
        $checks = @(
            @{ kind = 'title'; column = $titleCheckColumn; label = 'Job title' }
            @{ kind = 'department'; column = $departmentCheckColumn; label = 'Department' }
        ) | Where-Object { $_.column }

        foreach ($employee in $fileData) {
            $site = if ($companyColumn -and $employee.$companyColumn) { [string]$environment.companies.([string]$employee.$companyColumn).site } else { '' }
            if (-not $site -and $employee._key) {
                $existing = @(@($keyUsers[$employee._key]) + @($keyContacts[$employee._key]) | Where-Object { $_ })
                if ($existing.Count -eq 1) {
                    $site = @($siteOUs | Where-Object { $existing[0].DistinguishedName -like "*,$($_.dn)" } | ForEach-Object { $_.code })[0]
                }
            }

            # Read by Get-UpdateProperties (a title's description), both passes (a held row) and creation
            # (the department's OU). held: reasons nothing is written; heldIfNew: reasons a new account isn't made
            $rowCheck = [PSCustomObject]@{ site = $site; title = $null; department = $null; held = @(); heldIfNew = @() }

            foreach ($check in $checks) {
                $sent = [string]$employee.($check.column)

                # A blank title is "no change" for an existing account, but a new account in a checked site
                # needs one: held like an unknown title, or created and flagged with onUnknown write
                if (-not $sent) {
                    $siteList = if ($site -and $standards.sites[$site]) { $standards.sites[$site][$check.kind] } else { $null }
                    if ($check.kind -eq 'title' -and $siteList -and $standards.onUnknown -eq 'hold') { $rowCheck.heldIfNew += 'new account with no job title' }
                    if ($check.kind -eq 'title' -and $siteList) { $rowCheck.title = [PSCustomObject]@{ status = 'blank'; sent = ''; detail = $null } }
                    continue
                }

                $result = Resolve-Standardization -standards $standards -kind $check.kind -site $site -value $sent
                if ($result.status -eq 'alias' -and -not $aliasesShown.ContainsKey("$($check.kind)|$sent")) {
                    Write-Console "$($check.label) '$sent' read as '$($result.value)'." -kind detail -hold
                    $aliasesShown["$($check.kind)|$sent"] = $true
                }
                if ($result.status -eq 'unknown') {
                    $unknownKey = "$($check.label.ToLower()) $site '$sent'"
                    $unknownValues[$unknownKey] = 1 + [int]$unknownValues[$unknownKey]
                    if ($standards.onUnknown -eq 'hold') {
                        $rowCheck.held += "$($check.label.ToLower()) '$sent' isn't in employeeStandardizations.json"
                    }
                }

                $employee.($check.column) = $result.value
                $rowCheck.($check.kind) = [PSCustomObject]@{ status = $result.status; sent = $sent; detail = $result.detail }
            }

            $employee | Add-Member -Force -NotePropertyName '_hr' -NotePropertyValue $rowCheck
        }

        if ($unknownValues.Count) {
            $action = if ($standards.onUnknown -eq 'hold') { 'Held: nothing is written for those rows' } else { 'Written as sent (a title without a description)' }
            $valueList = @($unknownValues.GetEnumerator() | ForEach-Object { "$($_.Key) ($($_.Value) row$(if ($_.Value -ne 1) { 's' }))" }) -join ', '
            Write-Console "Not in employeeStandardizations.json: $valueList. $action until the value or an alias is added there, or the sheet is corrected." -kind warning -hold
            $runWarnings += [PSCustomObject]@{
                item     = ''
                category = 'employeeStandardizations'
                message  = "not in employeeStandardizations.json (onUnknown $($standards.onUnknown)): $valueList"
            }
        }
    }

    # --- Run record ------------------------------------------------------------
    # Written now and after each pass, so a run that dies part-way still leaves one. To read it:
    #   Get-Content <record> | ConvertFrom-Json | Select -Expand items | Format-Table
    # Sites are the ones the sheet's company codes belong to
    $sheetSites = @()
    if ($companyColumn) {
        $sheetSites = @($fileData | ForEach-Object { [string]$_.$companyColumn } | Where-Object { $_ } | Select-Object -Unique |
            ForEach-Object { [string]$config['environment'].companies.$_.site } | Where-Object { $_ } | Select-Object -Unique)
    }

    $recordPath = Expand-PathToken -text $runRecordPath
    if ($WhatIfPreference) { $recordPath = $recordPath -replace '\.json$', ' (WhatIf).json' }

    $runRecord = New-RunRecord -scriptPath $PSCommandPath -domainController $domainController -sites $sheetSites -isWhatIf:$WhatIfPreference -inputs ([PSCustomObject]@{
            sheet             = $filePath
            sheetName         = (Split-Path -Leaf $filePath)
            worksheet         = $worksheetName
            createMode        = $createMode
            noCreate          = [bool]$noCreate
            includeAttributes = [bool]$includeAttributes
            changeSummary     = $summaryView
            passwordPrompt    = $passwordMode
            createMailbox     = $mailboxRequested
            standardizations  = $standardizations
            matchKey          = $matchKey
            mailboxRun        = $null
        }) -counts ([PSCustomObject]@{
            rows     = @($fileData).Count
            updated  = 0
            noChange = 0
            created  = 0
            moved    = 0
            notFound = 0
            failed   = 0
            skipped  = 0
        })

    # Before any change, and stops the run if it can't be written: no change to AD without a record
    Export-JsonRecord -record $runRecord -path $recordPath | Out-Null

    # --- Placement of updated accounts ----------------------------------
    # With settings.placement.placeUpdatedAccounts, an account this run updates (or finds unchanged) is
    # checked the way Sync-ADPlacement checks it, and moved when it isn't in its department's OU. Only for
    # rows that send a department or a company code: without either, the sheet says nothing about where
    # the person belongs. Dot-sourced, so the counts and the record land in this scope
    $movedCount = 0
    $placementSkipRules = @{}
    $placeUpdated = {
        param($account, $row, $rowRecord)

        if (-not $standards.placement.placeUpdatedAccounts) { return }
        $sentDepartment = if ($departmentCheckColumn) { [string]$row.$departmentCheckColumn } else { '' }
        $sentCompany = if ($companyColumn) { [string]$row.$companyColumn } else { '' }
        $placeSite = if ($row._hr) { [string]$row._hr.site } else { '' }
        if (-not ($sentDepartment -or $sentCompany) -or -not $placeSite) { return }

        if (-not $placementSkipRules.ContainsKey($placeSite)) {
            $placementSkipRules[$placeSite] = Get-ScopeRules -config $config -site $placeSite -names $standards.placement.exclude
        }
        $placement = Resolve-AccountPlacement -account $account -standards $standards -environment $config['environment'] -site $placeSite `
            -skipRules $placementSkipRules[$placeSite] -nameToCode $companies.nameToCode -department $sentDepartment -companyCode $sentCompany
        if ($placement.status -notin 'move', 'leftInPlace') { return }

        $placeRecord = [PSCustomObject]@{ from = $placement.from; to = $placement.to; outcome = $null; reason = $placement.reason }
        $rowRecord | Add-Member -Force -NotePropertyName 'placement' -NotePropertyValue $placeRecord
        if ($placement.status -eq 'leftInPlace') {
            $placeRecord.outcome = 'leftInPlace'
            # Under the row's own line, so the name isn't repeated
            Write-Console 'left' -verb ' ' -reason $placement.reason -kind warning
            $runWarnings += [PSCustomObject]@{ item = $displayName; category = 'placement'; message = "left in place: $($placement.reason)" }
            return
        }

        # A failed move leaves the update in place: it's its own error, not a failed row
        try {
            if ($PSCmdlet.ShouldProcess($displayName, "Move to $($placement.to)")) {
                Move-ADObject -Identity $account.DistinguishedName -TargetPath $placement.to -ErrorAction Stop
            }
            $placeRecord.outcome = 'done'
            $movedCount++
            Write-Console 'moved' -verb ' ' -reason (Get-OUPath $placement.to) -kind success
        } catch {
            $exitCode = 1
            $placeRecord.outcome = 'failed'
            $placeRecord.reason = $_.Exception.Message
            Write-Console 'move failed' -verb ' ' -reason $_.Exception.Message -kind error
            $errorRows.Add("${displayName}: move failed: $($_.Exception.Message)")
        }
    }

    # A domain controller that has gone away fails every remaining row the same way, one timeout at a time.
    # Called after the failed row is recorded, so the record ends at that row with result 'failed'
    $stopIfServerDown = {
        param($failure)
        $failedTypes = @($failure.Exception, $failure.Exception.InnerException | Where-Object { $_ } | ForEach-Object { $_.GetType().Name })
        # Either way it shows: 'server down', or AD Web Services' 2-minute timeout
        if ($failedTypes -contains 'ADServerDownException' -or $failedTypes -contains 'TimeoutException') {
            throw "The domain controller stopped answering at '$displayName', so the run stopped there. Rows after it were not processed; run the sheet again once AD is back. ($($failure.Exception.Message))"
        }
    }

    # --- Update pass -----------------------------------------------------------
    # Deferred: printed with the first line under it, so a sheet of only new people shows no empty section
    Write-Console 'Updating Accounts' -kind section -deferred

    foreach ($employee in $fileData) {

        # By key the sheet's name is only a label, and may be missing
        $sheetName = [string]$employee.$nameColumn
        $displayName = $employee._label
        if ($byName -and [string]::IsNullOrWhiteSpace($sheetName)) {
            # Recorded rather than dropped: the row has data, just no name (fully blank rows are gone already)
            $skippedCount++
            $employeeRecord += New-EmployeeRecord -employee '' -outcome 'skipped' -detail "blank '$nameColumn' cell"
            continue
        }

        # On several rows of the sheet: not updated, and not offered for creation
        if ($employee._key -and $sheetDuplicates.ContainsKey($employee._key)) {
            $duplicateReason = "$(if (-not $byName) { "$matchColumn '$($employee._key)' " })on $($sheetDuplicates[$employee._key]) rows of the sheet"
            Write-Console $displayName -verb 'held' -reason $duplicateReason -kind error
            $skippedCount++
            $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'skipped' -detail "held: $duplicateReason"
            continue
        }

        # An unknown job title or department with onUnknown 'hold': not updated, and not offered for creation
        if ($employee._hr -and $employee._hr.held.Count) {
            Write-Console $displayName -verb 'held' -reason ($employee._hr.held -join '; ') -kind warning
            $skippedCount++
            $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'skipped' -detail "held: $($employee._hr.held -join '; ')"
            continue
        }

        # A clear the environment refuses (accounts.json input.clearRefused) holds the row the same way
        $refusedClears = @(@($employee._clear) | Where-Object { $_ -and $clearRefusedHeaders -contains $_ })
        if ($refusedClears.Count) {
            $refusedReason = "$clearToken isn't allowed for $($refusedClears -join ', ') (accounts.json input.clearRefused)"
            Write-Console $displayName -verb 'held' -reason $refusedReason -kind warning
            $skippedCount++
            $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'skipped' -detail "held: $refusedReason"
            $runWarnings += [PSCustomObject]@{ item = $displayName; category = 'clear'; message = "held: $refusedReason" }
            continue
        }

        # The key itself: never cleared, and a row without one can't be matched. By name, a blank
        # name was caught above
        if (-not $byName -and @($employee._clear) -contains $matchColumn) {
            $keyReason = "$clearToken isn't allowed in '$matchColumn', which rows are matched on"
            Write-Console $displayName -verb 'held' -reason $keyReason -kind warning
            $skippedCount++
            $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'skipped' -detail "held: $keyReason"
            $runWarnings += [PSCustomObject]@{ item = $displayName; category = 'matchKey'; message = "held: $keyReason" }
            continue
        }
        if (-not $employee._key) {
            Write-Console $displayName -verb 'skipped' -reason "no $matchColumn" -kind warning
            $skippedCount++
            $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'skipped' -detail "blank '$matchColumn' cell"
            $runWarnings += [PSCustomObject]@{ item = $displayName; category = 'matchKey'; message = "no $matchColumn, so not matched" }
            continue
        }

        $matchedUsers = @($keyUsers[$employee._key] | Where-Object { $_ })
        $matchedContacts = @($keyContacts[$employee._key] | Where-Object { $_ })
        $keyDescription = if ($byName) { 'display name' } else { $matchColumn }

        # Several accounts share the key: the sheet can't say which one, so skip for a human
        foreach ($duplicateSet in @(
                @{ type = 'user'; matches = $matchedUsers }
                @{ type = 'contact'; matches = $matchedContacts }
            )) {

            if ($duplicateSet.matches.Count -gt 1) {
                Write-Console $displayName -verb 'skipped' -reason "duplicate $($duplicateSet.type) entries$(if (-not $byName) { " with $matchColumn '$($employee._key)'" }) - consult HR to tell them apart" -kind warning
                foreach ($match in $duplicateSet.matches) {
                    Write-Console "            $(Get-OUPath $match.DistinguishedName)  $($match.SamAccountName)" -kind detail
                }

                $duplicateDNs = @($duplicateSet.matches | ForEach-Object { [string]$_.DistinguishedName })

                $runWarnings += [PSCustomObject]@{
                    item     = $displayName
                    category = $(if ($byName) { 'duplicateName' } else { 'duplicateKey' })
                    message  = "$($duplicateSet.matches.Count) $($duplicateSet.type) objects share this ${keyDescription}: $($duplicateDNs -join ' | ')"
                }
            }
        }
        if ($matchedUsers.Count -gt 1 -or $matchedContacts.Count -gt 1) {
            $skippedCount++
            $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'skipped' -detail "duplicate $keyDescription in AD"
            continue
        }

        $userInAD = $matchedUsers[0]
        $contactInAD = $matchedContacts[0]

        if (-not ($userInAD -or $contactInAD) -and -not $byName) {
            # No account has the key. One with the row's name means its key is empty or different: making
            # another would give that person a twin, so the row is held. A GUID is never new
            $nameMatches = @(if ($sheetName) { @($userIndex[$sheetName]) + @($contactIndex[$sheetName]) | Where-Object { $_ } })
            $keyMissReason = if ($nameMatches.Count -and $matchKey -eq 'objectGUID') {
                "no account has $matchColumn '$($employee._key)' ($(@($nameMatches | ForEach-Object { "$(Get-OUPath $_.DistinguishedName) $($_.SamAccountName)".Trim() }) -join ' | ') has this name)"
            } elseif ($nameMatches.Count) {
                "no account has $matchColumn '$($employee._key)', but $(@($nameMatches | ForEach-Object { "$(Get-OUPath $_.DistinguishedName) $($_.SamAccountName)".Trim() }) -join ' | ') has this name: its $matchColumn is empty or different"
            } elseif ($matchKey -eq 'objectGUID') {
                "no account has $matchColumn '$($employee._key)'"
            } elseif (-not $sheetName) {
                # A new account takes its name from the sheet: cn, displayName, sn and givenName
                "no account has $matchColumn '$($employee._key)', and the row has no $nameColumn, so it can't be created"
            }
            if ($keyMissReason) {
                # A GUID that finds nothing is an error, a name match or not: the sheet's GUID is wrong
                $isError = $matchKey -eq 'objectGUID'
                Write-Console $displayName -verb $(if ($isError) { 'not found' } else { 'held' }) -reason $keyMissReason -kind $(if ($isError) { 'error' } else { 'warning' })
                $skippedCount++
                $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'skipped' -detail "held: $keyMissReason"
                if ($isError) {
                    $exitCode = 1
                    $errorRows.Add("${displayName}: $keyMissReason")
                } else {
                    $runWarnings += [PSCustomObject]@{ item = $displayName; category = 'matchKey'; message = "not created, held: $keyMissReason" }
                }
                continue
            }
        }

        if (-not ($userInAD -or $contactInAD)) {
            # A new account is made in its company's OU, so without a known company code it can't be made:
            # held here, with the job title's reasons, instead of being offered at the prompt and skipped there.
            # Without a company code the site is unknown too, so its job title couldn't be checked either
            $heldIfNew = @(if ($employee._hr) { $employee._hr.heldIfNew })
            $rowCompany = if ($companyColumn) { [string]$employee.$companyColumn } else { '' }
            if (-not $rowCompany) {
                $heldIfNew += 'no company code, so no site or OU'
            } elseif (-not $companies.codeToOU[$rowCompany]) {
                $heldIfNew += "company code '$rowCompany' has no OU in environment.json"
            }
            if ($heldIfNew.Count) {
                Write-Console $displayName -verb 'held' -reason ($heldIfNew -join '; ') -kind warning
                $skippedCount++
                $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'skipped' -detail "held: $($heldIfNew -join '; ')"
                $runWarnings += [PSCustomObject]@{ item = $displayName; category = 'newAccount'; message = "not created, held: $($heldIfNew -join '; ')" }
                continue
            }
            if ($employee._hr -and $employee._hr.title -and $employee._hr.title.status -eq 'blank') {
                $runWarnings += [PSCustomObject]@{ item = $displayName; category = 'jobTitle'; message = 'new account with no job title - offered for creation without one (onUnknown write)' }
            }

            # Not recorded yet: the creation pass decides what happens to this row
            $missingEmployees.Add($employee)
            continue
        }

        # A user match wins, matching the write order below
        $objectTypeLabel = if ($userInAD) { 'user' } else { 'contact' }

        # Matched by key, the sheet's name is only a label: a different one is reported, never written.
        # With no name in the sheet, AD's labels the row from here on
        $nameInAD = [string]$(if ($userInAD) { $userInAD.DisplayName } else { $contactInAD.DisplayName })
        if (-not $byName -and $sheetName -and (ConvertTo-MatchKey -matchKey 'displayName' -value $nameInAD) -ne $sheetName) {
            Write-Console "'$sheetName' is '$nameInAD' in AD (matched by $matchColumn); the name is left as it is." -kind warning -hold
            $runWarnings += [PSCustomObject]@{ item = $sheetName; category = 'name'; message = "matched by $matchColumn '$($employee._key)' to '$nameInAD' - not renamed" }
        }
        if (-not $sheetName -and $nameInAD) {
            $displayName = $nameInAD
            $employee._label = $nameInAD
        }

        # From here a failure is this row's: the manager lookup may reach AD too
        try {
            # The account's own OU (its DN less its CN; escaped commas kept) picks between same-name managers
            $accountOU = ([string]$(if ($userInAD) { $userInAD.DistinguishedName } else { $contactInAD.DistinguishedName })) -replace '^.*?(?<!\\),', ''
            $updateProperties = Get-UpdateProperties -employee $employee -attributeMap $attributeMap -companies $companies -includeAttributes:$includeAttributes -userIndex $userIndex -userOU $accountOU -matchAttribute $matchKey

            # Get-UpdateProperties leaves out a lookup's attribute only when the sheet's value couldn't be
            # resolved, so a filled cell with a missing key means exactly that
            if ($managerEntry -and $employee.($managerEntry.header) -and -not $updateProperties.ContainsKey($managerEntry.attribute)) {
                $runWarnings += [PSCustomObject]@{
                    item     = $displayName
                    category = 'manager'
                    message  = "manager '$($employee.($managerEntry.header))' could not be resolved - left unchanged"
                }
            }
            if ($companyColumn -and $employee.$companyColumn -and -not $updateProperties.ContainsKey($companyEntry.attribute)) {
                $runWarnings += [PSCustomObject]@{
                    item     = $displayName
                    category = 'company'
                    message  = "company code '$($employee.$companyColumn)' is not in environment.json - left unchanged"
                }
            }

            if ($updateProperties.Count -eq 0) {
                Write-Console $displayName -verb 'skipped' -reason 'nothing to update' -kind warning
                $skippedCount++
                $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'skipped' -type $objectTypeLabel -detail 'no mapped column carried a value'
                $runWarnings += [PSCustomObject]@{
                    item     = $displayName
                    category = 'noAttributes'
                    message  = 'the row carried no value for any mapped column'
                }
                continue
            }

            $propertyNames = @($updateProperties.Keys)

            # Read only the attributes about to be written, so the diff is exact
            $currentValues = @{}
            $currentObject = if ($userInAD) {
                Get-ADUser -Identity $userInAD.DistinguishedName -Properties $propertyNames | Select-Object -Property *
            } else {
                Get-ADObject -Identity $contactInAD.DistinguishedName -Properties $propertyNames | Select-Object -Property *
            }

            foreach ($propertyName in $propertyNames) {
                $currentValues[$propertyName] = $currentObject.$propertyName
            }

            # A status note in the description (a termination, a contact's role ...) is never overwritten
            if ($updateProperties.ContainsKey('description') -and @($standards.protectedDescriptions | Where-Object { [string]$currentValues['description'] -match $_ }).Count) {
                $updateProperties.Remove('description')
            }

            # @(): a single change would otherwise arrive as a bare object
            $changedProperties = @(Compare-Properties -oldProperties $currentValues -newProperties $updateProperties -employeeName $displayName)
            if ($changedProperties.Count -eq 0) {
                Write-Console $displayName -verb 'no change' -kind detail
                $noChangeCount++
                $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'noChange' -type $objectTypeLabel
                . $placeUpdated $(if ($userInAD) { $userInAD } else { $contactInAD }) $employee $employeeRecord[-1]
                continue
            }

            # The stamp is added after the diff, so it never counts as a change on its own
            if ($attributeMap.stamps['update']) {
                foreach ($stamp in $attributeMap.stamps['update'].GetEnumerator()) { $updateProperties[$stamp.Key] = $stamp.Value }
            }

            # -Replace sets only the named attributes; a $null value (the clear token) goes to -Clear instead.
            # -WhatIf: counted and recorded as if written
            $clearNames = @($updateProperties.Keys | Where-Object { $null -eq $updateProperties[$_] })
            $writeParams = @{ ErrorAction = 'Stop' }
            $replaceValues = @{}
            foreach ($propertyName in @($updateProperties.Keys)) { if ($null -ne $updateProperties[$propertyName]) { $replaceValues[$propertyName] = $updateProperties[$propertyName] } }
            if ($replaceValues.Count) { $writeParams['Replace'] = $replaceValues }
            if ($clearNames.Count) { $writeParams['Clear'] = $clearNames }
            $changedNames = ($changedProperties | ForEach-Object { $_.Property }) -join ', '
            if ($PSCmdlet.ShouldProcess($displayName, "Update $objectTypeLabel ($changedNames)")) {
                if ($userInAD) {
                    Set-ADUser -Identity $userInAD.DistinguishedName @writeParams
                } else {
                    Set-ADObject -Identity $contactInAD.DistinguishedName @writeParams
                }
            }

            $updatedCount++

            # A cleared attribute is marked, so the record says it was wiped, not set to an empty value
            $changeRecord = @($changedProperties | ForEach-Object {
                    $changeEntry = [PSCustomObject]@{
                        attribute = $_.Property
                        old       = $_.OldValue
                        new       = $_.NewValue
                    }
                    if ($clearNames -contains $_.Property) { $changeEntry | Add-Member -NotePropertyName 'cleared' -NotePropertyValue $true }
                    $changeEntry
                })

            $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'updated' -type $objectTypeLabel -changes $changeRecord

            Write-Console $displayName -verb 'updated' -reason "$($changedProperties.Count) attribute$(if ($changedProperties.Count -ne 1) { 's' })" -kind success
            . $placeUpdated $(if ($userInAD) { $userInAD } else { $contactInAD }) $employee $employeeRecord[-1]
        } catch {
            # A failed row fails the run, so an unattended run shows it
            $exitCode = 1

            $message = $_.Exception.Message
            if ($message -match 'insufficient access rights|access is denied') {
                Write-Console $displayName -verb 'denied' -reason 'run this with an account that can write to AD' -kind error
            } else {
                Write-Console $displayName -verb 'failed' -reason $message -kind error
            }
            $errorRows.Add("${displayName}: $message")

            # One line per row here; the detail goes in the record
            $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'failed' -type $objectTypeLabel -detail $message

            . $stopIfServerDown $_
        }
    }

    . $saveRecord

    # --- Creation pass ---------------------------------------------------------
    if ($missingEmployees.Count -gt 0 -and -not $noCreate) {

        Write-Console 'Further Actions' -kind section
        # One account per line, so each reads as its own person
        Write-Console "Not in AD ($($missingEmployees.Count)):"
        $missingEmployees | ForEach-Object { Write-Console "    $($_.$nameColumn)" }

        # U may be followed by -mail (-createMailbox), the same switch as the parameter. Contacts get no
        # mailbox, so 'C -mail' is asked again; S, or any other letter, skips whatever follows it
        $mailHint = if ($mailboxRequested) { '' } else { ', U -mail for mailboxes' }
        for ($createAttempt = 1; $createAttempt -le 3; $createAttempt++) {
            Write-Console "`nCreate (U)ser accounts, (C)ontacts, or (S)kip? [U/C/S$mailHint]:" -kind prompt
            $answerParts = @((Read-Host).Trim() -split '\s+' | Where-Object { $_ })
            $createChoice = if ($answerParts.Count) { $answerParts[0].ToUpper() } else { '' }
            $answerOptions = @($answerParts | Select-Object -Skip 1)
            $mailOption = @($answerOptions | Where-Object { $_ -match '^-(mail|createMailbox)$' }).Count -gt 0
            $otherOptions = @($answerOptions | Where-Object { $_ -notmatch '^-(mail|createMailbox)$' })

            if ($createChoice -notin @('U', 'C')) { break }
            if ($otherOptions.Count) {
                Write-Console "Unknown option '$($otherOptions -join ' ')'. The only one is -mail (or -createMailbox), after U." -kind warning
                continue
            }
            if ($createChoice -eq 'C' -and $mailOption) {
                Write-Console "Contacts get no mailbox. Type C on its own, or U -mail for users with mailboxes." -kind warning
                continue
            }
            break
        }
        # Three unusable answers skip creation, as any unknown answer always has
        if ($createAttempt -gt 3) { $createChoice = 'S' }
        if ($createChoice -eq 'U' -and $mailOption) { $mailboxRequested = $true }
        if ($createChoice -eq 'C' -and $mailboxRequested) { Write-Console '-createMailbox: contacts get no mailbox, so none will be made.' -kind detail }

        $createMode = switch ($createChoice) {
            'U' { 'user' }
            'C' { 'contact' }
            default { 'skip' }
        }

        if ($createChoice -in @('U', 'C')) {

            $splitOn = [string]$accountsConfig.name.splitOn
            $nameOrder = @($accountsConfig.name.order)

            # One policy read; every password is checked before anything is written, so each account is one call
            $passwordPolicy = $null
            if ($createChoice -eq 'U') {
                try {
                    $passwordPolicy = Get-ADDefaultDomainPasswordPolicy -ErrorAction Stop
                    # Only worth showing to someone about to type a password; a generated one is made to fit it
                    if ($passwordMode -ne 'generate') {
                        Write-Console "`nDomain password policy: minimum $($passwordPolicy.MinPasswordLength) characters, complexity $(if ($passwordPolicy.ComplexityEnabled) { 'required' } else { 'not required' })." -kind detail
                    }
                } catch {
                    Write-Console "Could not read the domain password policy, so passwords cannot be pre-validated: $($_.Exception.Message)" -kind warning
                }
            }

            # One password for the whole batch only when the config asks for it
            # -WhatIf creates nothing, so it asks for (or makes) no password
            $batchPassword = $null
            if ($createChoice -eq 'U' -and $passwordMode -eq 'batch' -and -not $WhatIfPreference) {
                $batchPassword = Read-ValidatedPassword `
                    -prompt "Enter the initial password to use for every account created in this run:" `
                    -policy $passwordPolicy
            }

            # One generated password per account, printed once its account is created.
            # A trial run checks the profile before the first account, so a bad profile stops nothing half-done
            if ($createChoice -eq 'U' -and $passwordMode -eq 'generate' -and -not $WhatIfPreference) {
                New-RandomPassword -profile $passwordProfileName | Out-Null
            }

            foreach ($missingEmployee in $missingEmployees) {

                $displayName = [string]$missingEmployee.$nameColumn
                $companyCode = if ($companyColumn) { [string]$missingEmployee.$companyColumn } else { '' }
                # A new account has nothing to clear, so the token was read as a blank cell
                # Filtered: a row without the note gives @($null), which counts as one
                $newAccountClears = @($missingEmployee._clear | Where-Object { $_ })
                if ($newAccountClears.Count) { Write-Console "$clearToken ignored for new account '$displayName' (nothing to clear yet): $($newAccountClears -join ', ')." -kind detail -hold }

                if (-not $companyCode) {
                    Write-Console $displayName -verb 'skipped' -reason 'no company code, so no target OU' -kind warning
                    $skippedCount++
                    $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'skipped' -detail 'no company code in the sheet, so no target OU'
                    $runWarnings += [PSCustomObject]@{
                        item     = $displayName
                        category = 'company'
                        message  = 'no company code in the sheet - could not be created'
                    }
                    continue
                }

                $targetOU = $companies.codeToOU[$companyCode]
                if (-not $targetOU) {
                    Write-Console $displayName -verb 'skipped' -reason "no target OU for company code '$companyCode' (environment.json)" -kind warning
                    $skippedCount++
                    $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'skipped' -detail "no target OU for company code '$companyCode'"
                    $runWarnings += [PSCustomObject]@{
                        item     = $displayName
                        category = 'company'
                        message  = "company code '$companyCode' has no target OU in environment.json - could not be created"
                    }
                    continue
                }

                # Department OUs (employeeStandardizations.json settings.placement): the new account goes straight to its
                # department's OU. No department, or no OU for it, keeps the company OU, with a warning
                $placementSite = [string]$config['environment'].companies.$companyCode.site
                if ($standards.placement.placeNewAccounts -and $standards.sites[$placementSite] -and $standards.sites[$placementSite]['department']) {
                    $newDepartment = if ($departmentCheckColumn) { [string]$missingEmployee.$departmentCheckColumn } else { '' }
                    $placement = if ($newDepartment) {
                        Resolve-PlacementOU -standards $standards -environment $config['environment'] -site $placementSite -department $newDepartment -companyCode $companyCode -contact:($createChoice -eq 'C')
                    } else {
                        [PSCustomObject]@{ dn = $null; reason = 'no department in the sheet' }
                    }
                    if ($placement.dn) {
                        $targetOU = $placement.dn
                    } else {
                        Write-Console "'$displayName' goes to the company OU: $($placement.reason)." -kind warning -hold
                        $runWarnings += [PSCustomObject]@{ item = $displayName; category = 'placement'; message = "created in the company OU: $($placement.reason)" }
                    }
                }

                # Split the display name in the configured order; @() because 'John Doe' would be a bare string
                $splitParts = @($displayName -split ([regex]::Escape($splitOn)) | ForEach-Object { $_.Trim() })
                $nameParts = @{ sn = ''; givenName = '' }
                for ($i = 0; $i -lt $nameOrder.Count; $i++) {
                    if ($i -lt $splitParts.Count) { $nameParts[[string]$nameOrder[$i]] = $splitParts[$i] }
                }

                $siteDetails = Get-SiteDetails -companyCode $companyCode -config $config

                try {
                    $accountParams = Get-NewAccountAttributes `
                        -employee $missingEmployee `
                        -nameParts $nameParts `
                        -siteDetails $siteDetails `
                        -attributeMap $attributeMap `
                        -companies $companies `
                        -includeAttributes:$includeAttributes `
                        -userIndex $userIndex `
                        -userOU $targetOU

                    $accountParams.Path = $targetOU

                    if ($createChoice -eq 'C') {
                        if ($PSCmdlet.ShouldProcess($displayName, "Create contact in $targetOU")) {
                            New-ADObject -Type Contact @accountParams -ErrorAction Stop
                        }
                        $contactsCreated++
                        Write-Console $displayName -verb 'created' -reason 'contact' -kind success
                    } else {
                        $sheetUsername = if ($usernameColumn) { [string]$missingEmployee.$usernameColumn } else { '' }
                        $jobTitle = if ($jobTitleColumn) { [string]$missingEmployee.$jobTitleColumn } else { '' }

                        # Shared with Convert-ADAccount: one job-title match drives username, password and flags
                        $plan = Resolve-NewUserPlan `
                            -accountsConfig $accountsConfig `
                            -displayName $displayName `
                            -jobTitle $jobTitle `
                            -surname $nameParts.sn `
                            -givenName $nameParts.givenName `
                            -sheetUsername $sheetUsername `
                            -passwordMode $passwordMode `
                            -passwordProfileName $passwordProfileName `
                            -passwordPolicy $passwordPolicy `
                            -batchPassword $batchPassword `
                            -skipPassword:$WhatIfPreference
                        $username = $plan.username
                        $password = $plan.password
                        $accountFlags = $plan.flags

                        if (-not $username) {
                            Write-Console $displayName -verb 'skipped' -reason 'no username agreed' -kind warning
                            $skippedCount++
                            $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'skipped' -detail 'no username agreed at the prompt'
                            $runWarnings += [PSCustomObject]@{
                                item     = $displayName
                                category = 'username'
                                message  = 'no username was agreed, so the account was not created'
                            }
                            continue
                        }


                        $accountParams.SamAccountName = $username
                        $accountParams.UserPrincipalName = "$username@$([string]$accountsConfig.newAccount.upnSuffix)"
                        $accountParams.AccountPassword = $password
                        $accountParams.Enabled = $accountFlags.enabled
                        $accountParams.ChangePasswordAtLogon = $accountFlags.changePasswordAtLogon
                        $accountParams.PasswordNeverExpires = $accountFlags.passwordNeverExpires
                        $accountParams.CannotChangePassword = $accountFlags.cannotChangePassword

                        if ($PSCmdlet.ShouldProcess($displayName, "Create user '$username' in $targetOU")) {
                            New-ADUser @accountParams -ErrorAction Stop
                        }
                        $usersCreated++
                        $createdUsernames += [string]$username

                        $flagNote = @(
                            if ($accountFlags.passwordNeverExpires) { 'no expiry' }
                            if ($accountFlags.cannotChangePassword) { 'no change' }
                            if ($accountFlags.changePasswordAtLogon) { 'change at logon' }
                        ) -join ', '

                        Write-Console $displayName -verb 'created' -reason "user $username$(if ($flagNote) { "  [$flagNote]" })" -kind success
                        # A generated password is shown only once its account exists, for the operator to copy
                        if ($password -and $plan.sharedPassword) {
                            Write-Console "            Password: $($plan.typeName) (as typed)" -kind detail
                        } elseif ($password -and $plan.typeMode -eq 'generate') {
                            # Only the label goes through Write-Console: a command's parameters reach the event log where module
                            # logging is on, so the password itself is written straight to the console
                            Write-Console "            Password for '$username': " -kind success -noNewline
                            $Host.UI.WriteLine([System.Net.NetworkCredential]::new('', $password).Password)
                        }
                    }

                    $createdChanges = @(Compare-Properties -oldProperties @{} -newProperties $accountParams.OtherAttributes -employeeName $displayName)

                    $changeRecord = @($createdChanges | ForEach-Object {
                            [PSCustomObject]@{
                                attribute = $_.Property
                                old       = $_.OldValue
                                new       = $_.NewValue
                            }
                        })

                    # $username is only set for users, so contacts must not read a stale one
                    $createdType = if ($createChoice -eq 'C') { 'contact' } else { 'user' }
                    $createdUsername = if ($createChoice -eq 'C') { '' } else { [string]$username }

                    $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'created' -type $createdType -username $createdUsername -changes $changeRecord
                    # Where it was created, for the record and the change summary's OU column
                    $employeeRecord[-1] | Add-Member -NotePropertyName 'ou' -NotePropertyValue $targetOU
                } catch {
                    $exitCode = 1

                    $message = $_.Exception.Message
                    if ($message -match 'access is denied|insufficient access rights') {
                        Write-Console $displayName -verb 'denied' -reason 'run this with an account that can create AD objects' -kind error
                    } else {
                        Write-Console $displayName -verb 'failed' -reason $message -kind error
                    }
                    $errorRows.Add("${displayName}: $message")

                    # 'creation failed' tells a failed create from a failed update in the record
                    $attemptedType = if ($createChoice -eq 'C') { 'contact' } else { 'user' }
                    $employeeRecord += New-EmployeeRecord -employee $displayName -outcome 'failed' -type $attemptedType -detail "creation failed: $message"

                    . $stopIfServerDown $_
                } finally {
                    # After every account, not just the pass: a window closed mid-creation still leaves a record of who
                    # exists. A handful of accounts, so the rewrite costs little
                    . $saveRecord
                }
            }

            # --- Mailboxes ---------------------------------------------------
            # New-UserMailbox runs as a child process in this window: its own Exchange session and record,
            # nothing left behind in this session. A failed mailbox never undoes an update or creation
            if ($mailboxRequested -and $createChoice -eq 'U') {
                Write-Console 'Creating Mailboxes' -kind section

                if ($createdUsernames.Count -eq 0) {
                    Write-Console 'No user was created, so there is no mailbox to make.'
                } elseif ($WhatIfPreference) {
                    # The users don't exist, so there is nothing for New-UserMailbox to look up
                    $mailboxRun = [PSCustomObject]@{ usernames = @($createdUsernames); exitCode = $null; record = $null }
                    Write-Console "WhatIf: mailboxes would be created for $($createdUsernames -join ', ')." -kind warning
                } else {
                    $mailboxRun = [PSCustomObject]@{ usernames = @($createdUsernames); exitCode = $null; record = $null }
                    try {
                        $mailboxScript = Join-Path $PSScriptRoot 'New-UserMailbox.ps1'
                        # The same PowerShell as this run (powershell.exe for 5.1); -File hands the list over as one value
                        $shellName = if ($PSVersionTable.PSEdition -ne 'Core') { 'powershell.exe' } elseif ($IsWindows) { 'pwsh.exe' } else { 'pwsh' }
                        $childShell = Join-Path $PSHOME $shellName
                        $launchedAt = Get-Date
                        & $childShell -NoProfile -ExecutionPolicy Bypass -File $mailboxScript -username ($createdUsernames -join ',') -domainController $domainController -quiet
                        $mailboxRun.exitCode = $LASTEXITCODE

                        # Its record: the newest in its folder written since it started (it rewrites it as it goes),
                        # and this operator's when the name carries {username}, so another operator's run isn't taken
                        $mailboxTemplate = [string](Get-ToolkitConfig -system 'Global' -configs 'toolkit')['toolkit'].runRecords.'New-UserMailbox'
                        $mailboxFolder = if ($mailboxTemplate) { Split-Path -Parent (Expand-PathToken -text $mailboxTemplate) } else { '' }
                        if ($mailboxFolder -and (Test-Path -LiteralPath $mailboxFolder)) {
                            $mailboxRun.record = @(Get-ChildItem -LiteralPath $mailboxFolder -Filter '*.json' -File |
                                Where-Object { $_.LastWriteTime -ge $launchedAt -and ($mailboxTemplate -notmatch '\{username\}' -or $_.Name -like "*$env:USERNAME*") } |
                                Sort-Object LastWriteTime -Descending | ForEach-Object { $_.FullName })[0]
                        }
                    } catch {
                        Write-Console "New-UserMailbox could not be run: $($_.Exception.Message)" -kind warning
                    }

                    if ($mailboxRun.exitCode -ne 0) {
                        $exitCode = 1
                        $mailboxProblem = if ($null -eq $mailboxRun.exitCode) { 'could not be run' } else { "finished with exit code $($mailboxRun.exitCode)" }
                        Write-Console "Mailbox creation $mailboxProblem. The accounts are created; see the mailbox run record." -kind warning
                        $runWarnings += [PSCustomObject]@{
                            item     = ($createdUsernames -join ', ')
                            category = 'mailbox'
                            message  = "mailbox creation $mailboxProblem$(if ($mailboxRun.record) { ": $($mailboxRun.record)" })"
                        }
                    }
                }
            }
        } else {
            Write-Console 'Skipping account creation.'

            # Still recorded: it answers why someone is missing from AD a week later
            foreach ($missingEmployee in $missingEmployees) {
                $employeeRecord += New-EmployeeRecord -employee ([string]$missingEmployee.$nameColumn) -outcome 'notFound' -detail 'creation declined at the prompt'
            }
        }
    } elseif ($missingEmployees.Count -gt 0) {
        Write-Console 'Further Actions' -kind section
        Write-Console "$($missingEmployees.Count) row(s) were not found in AD. -noCreate was set, so nothing was created." -kind warning
        $createMode = 'suppressed'

        foreach ($missingEmployee in $missingEmployees) {
            $employeeRecord += New-EmployeeRecord -employee ([string]$missingEmployee.$nameColumn) -outcome 'notFound' -detail '-noCreate was set'
        }
    }

    $runRecord.result = if ($errorRows.Count -gt 0) { 'completed with errors' } else { 'success' }
    . $saveRecord

    # --- Summary ---------------------------------------------------------------
    Write-Console 'Summary' -kind section

    # Every count on one line; a count of zero is left out, apart from rows and updated
    $summaryCounts = [ordered]@{
        'Rows'             = @($fileData).Count
        'Updated'          = $updatedCount
        'No change'        = $noChangeCount
        'Users created'    = $usersCreated
        'Contacts created' = $contactsCreated
        'Moved'            = $movedCount
        'Not in AD'        = $missingEmployees.Count
        'Skipped'          = $skippedCount
        'Warnings'         = $runWarnings.Count
        'Failed'           = $errorRows.Count
    }
    Write-Console ('  ' + (@($summaryCounts.GetEnumerator() | Where-Object { $_.Key -in 'Rows', 'Updated' -or $_.Value } | ForEach-Object { "$($_.Key) $($_.Value)" }) -join ' | '))
    if ($errorRows.Count) {
        Write-Console "`n  Errors" -kind error
        $errorRows | ForEach-Object { Write-Console "    $_" -kind error }
    }

    Write-Console ''

    Show-ChangeSummary -items $employeeRecord -attributeMap $attributeMap -view $summaryView
} catch {
    $exitCode = 1

    $failedContext = if ($filePath) { "Sheet $(Split-Path -Leaf $filePath)" } else { '' }

    Write-ErrorReport -errorRecord $_ -heading 'UPDATE FAILED' -context $failedContext -recordPath $recordPath -Verbose:$verboseRequested

    if ($runRecord) {
        $runRecord.result = 'failed'
        $runRecord.error = Get-ErrorDetail -errorRecord $_
    } else {
        Write-Console "No run record was written - the run failed before reaching it.`n" -kind detail
    }
} finally {
    # A run started inside the session (VS Code's Run dot-sources it) leaves no pinned DC behind
    if ($PSDefaultParameterValues) { $PSDefaultParameterValues.Remove('*-AD*:Server') }
    # The last write, whatever happened. Still 'incomplete' if the run was stopped part-way
    if ($runRecord) {
        . $saveRecord

        $shownRecordPath = ConvertTo-DisplayPath -path $recordPath
        if ($shownRecordPath -and -not $recordWarned) { Write-Console "  Run record: $shownRecordPath`n" -kind detail }
    }

    Wait-BeforeExit -pause
}

exit $exitCode

#endregion [MAIN]