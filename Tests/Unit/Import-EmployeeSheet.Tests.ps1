# Import-EmployeeSheet (Update-ADEmployee.ps1): an update sheet read into rows. CSV sheets, then an .xlsx with the bundled ImportExcel
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
    . (Get-ScriptFunction -path (Join-Path $sandbox 'Scripts/ActiveDirectory/Update-ADEmployee.ps1') -name 'Import-EmployeeSheet')

    # Reads CSV text as a sheet: the rows, the console notes, and the Warnings block on its own. Notes and warnings
    # are held until the next section header prints them, so one is printed at the end
    $importText = {
        param([string]$text, $attributeMap, [switch]$byAttribute)
        $sheet = Join-Path $TestDrive ('sheet-' + [guid]::NewGuid().ToString('N').Substring(0, 6) + '.csv')
        Set-Content -LiteralPath $sheet -Encoding UTF8 -Value $text
        $output = @(& { Import-EmployeeSheet -path $sheet -attributeMap $attributeMap -matchAttributeNames:$byAttribute; Write-Console 'End' -kind section } 3>&1 6>&1)
        $printed = @($output | Where-Object { $_ -is [System.Management.Automation.InformationRecord] } | ForEach-Object { [string]$_ })
        $warningsAt = @(for ($i = 0; $i -lt $printed.Count; $i++) { if ($printed[$i].Trim() -eq 'Warnings') { $i } })[0]
        [PSCustomObject]@{
            rows     = @($output | Where-Object { $_ -isnot [System.Management.Automation.InformationRecord] -and $_ -isnot [System.Management.Automation.WarningRecord] })
            notes    = $printed -join ' | '
            warnings = if ($null -ne $warningsAt) { $printed[$warningsAt..($printed.Count - 1)] -join ' | ' } else { '' }
        }
    }
    $importError = { param([string]$text, $attributeMap, [switch]$byAttribute) try { & $importText $text $attributeMap -byAttribute:$byAttribute | Out-Null; '' } catch { $_.Exception.Message } }
}

Describe 'Import-EmployeeSheet' {
    BeforeEach {
        # A fresh map per test: some change it
        $attributeMap = Get-AttributeMap -config (Get-ToolkitConfig -system 'ActiveDirectory' -configs 'attributes')
    }

    It 'an alias is read as its header, ignoring case and padding, and the console says so' {
        $sheet = & $importText "Employee,Division,Department`n`"Doe, John`",HQ01,IT" $attributeMap
        $sheet.rows[0].Company | Should -Be 'HQ01'
        $sheet.rows[0].PSObject.Properties.Name | Should -Not -Contain 'Division'
        $sheet.notes | Should -Match "Column 'Division' read as 'Company'"
        (& $importText "Employee, division ,Department`n`"Doe, John`",HQ01,IT" $attributeMap).rows[0].Company | Should -Be 'HQ01'
    }

    It 'the shipped aliases land on their headers; a header differing only in case is matched' {
        $sheet = & $importText "Employee Name,Assoc. ID,DEPT,Immediate Supervisor,Crew,HIRED,Job Title`n`"Doe, John`",123,IT,`"Roe, Ann`",a,2026-01-05,Tech" $attributeMap
        $row = $sheet.rows[0]
        $row.Employee | Should -Be 'Doe, John'
        $row.'Employee ID' | Should -Be '123'
        $row.Department | Should -Be 'IT'
        $row.Manager | Should -Be 'Roe, Ann'
        $row.'Shift Grade' | Should -Be 'A'
        $row.PSObject.Properties.Name | Should -Contain 'HIRED'
        $row.'Job Title' | Should -Be 'Tech'
    }

    It 'a header and its alias both in the sheet, or two aliases for one header, stop the import naming both' {
        $bothError = & $importError "Employee,Division,Company`n`"Doe, John`",WRONG,HQ01" $attributeMap
        $bothError | Should -Match "more than one column for 'Company' \('Division', 'Company'\)"
        $bothError | Should -Match 'nothing was changed'
        $attributeMap.entries['employee'].update.aliases = @('Name', 'Full Name')
        & $importError "Name,Full Name`n`"Doe, John`",`"Other, Person`"" $attributeMap | Should -Match "'Employee' \('Name', 'Full Name'\)"
    }

    It 'an alias can stand for the required column; without it the import stops, pointing at the aliases' {
        $attributeMap.entries['employee'].update.aliases = @('Name', 'Full Name')
        (& $importText "Full Name,Department`n`"Doe, John`",IT" $attributeMap).rows[0].Employee | Should -Be 'Doe, John'
        $missing = & $importError "Department`nIT" $attributeMap
        $missing | Should -Match "'Employee' column is missing"
        $missing | Should -Match 'aliases in attributes.json'
    }

    It 'with a match column the sheet needs that column, not Employee; warnings name the row by Employee when it is there, else by the key' {
        $byId = Join-Path $TestDrive 'byid.csv'
        Set-Content -LiteralPath $byId -Encoding UTF8 -Value "Employee ID,Hired`n00777,not a date"
        $output = @(& { Import-EmployeeSheet -path $byId -attributeMap $attributeMap -matchColumn 'Employee ID'; Write-Console 'End' -kind section } 6>&1)
        @($output | Where-Object { $_ -isnot [System.Management.Automation.InformationRecord] })[0].'Employee ID' | Should -Be '00777'
        (@($output | Where-Object { $_ -is [System.Management.Automation.InformationRecord] }) -join ' ') | Should -Match "for '00777'"
        Set-Content -LiteralPath $byId -Encoding UTF8 -Value "Employee,Employee ID,Hired`n`"Doe, John`",00777,not a date"
        $named = @(& { Import-EmployeeSheet -path $byId -attributeMap $attributeMap -matchColumn 'Employee ID'; Write-Console 'End' -kind section } 6>&1)
        (@($named | Where-Object { $_ -is [System.Management.Automation.InformationRecord] }) -join ' ') | Should -Match "for 'Doe, John'"
        Set-Content -LiteralPath $byId -Encoding UTF8 -Value "Employee,Hired`n`"Doe, John`",2026-01-02"
        { Import-EmployeeSheet -path $byId -attributeMap $attributeMap -matchColumn 'Employee ID' 6>$null } | Should -Throw "*'Employee ID' column is missing*"
    }

    It 'an unparseable date is skipped with a warning naming the employee, even when the name column is an alias' {
        $attributeMap.entries['employee'].update.aliases = @('Full Name')
        $sheet = & $importText "Full Name,Hired`n`"Doe, John`",not a date" $attributeMap
        $sheet.warnings | Should -Match "for 'Doe, John'"
        $sheet.rows[0].Hired | Should -BeNullOrEmpty
    }

    It 'Email Hidden? becomes a real true or false in any case; anything else is skipped with a warning' {
        $sheet = & $importText "Employee,Email Hidden?`n`"A, One`",TRUE`n`"B, Two`",false`n`"C, Three`",maybe" $attributeMap
        $sheet.rows[0].'Email Hidden?' | Should -BeOfType [bool]
        $sheet.rows[0].'Email Hidden?' | Should -BeTrue
        $sheet.rows[1].'Email Hidden?' | Should -BeOfType [bool]
        $sheet.rows[1].'Email Hidden?' | Should -BeFalse
        $sheet.rows[2].'Email Hidden?' | Should -BeNullOrEmpty
        $sheet.warnings | Should -Match "takes true or false, not 'maybe', for 'C, Three'"
    }

    It 'matchAttributeNames off leaves ipPhone as its own column; on, attribute names are read as their headers' {
        $plain = & $importText "Employee,ipPhone`n`"Doe, John`",4321" $attributeMap
        $plain.rows[0].ipPhone | Should -Be '4321'
        $plain.rows[0].PSObject.Properties.Name | Should -Not -Contain 'Extension'
        $byName = & $importText "Employee,ipPhone,postalCode`n`"Doe, John`",4321,00001" $attributeMap -byAttribute
        $byName.rows[0].Extension | Should -Be '4321'
        $byName.rows[0].'Postal Code' | Should -Be '00001'
        $byName.notes | Should -Match "Column 'ipPhone' read as 'Extension'"
    }

    It 'with matchAttributeNames, a header and the attribute name for one entry stop the import' {
        & $importError "Employee,Extension,ipPhone`n`"Doe, John`",1,2" $attributeMap -byAttribute | Should -Match "'Extension' \('Extension', 'ipPhone'\)"
    }

    It "'#N/A', '#VALUE!' and ' #DIV/0! ' in a mapped column are skipped with a warning; other columns are left alone" {
        $sheet = & $importText "Employee,Job Title,Mobile,Random`n`"Doe, John`",#N/A,#VALUE!,#REF!`n`"Roe, Ann`", #DIV/0! ,555-1234,x" $attributeMap
        $sheet.rows[0].'Job Title' | Should -BeNullOrEmpty
        $sheet.rows[0].Mobile | Should -BeNullOrEmpty
        $sheet.rows[1].'Job Title' | Should -BeNullOrEmpty
        $sheet.rows[1].Mobile | Should -Be '555-1234'
        $sheet.warnings | Should -Match "'Job Title' holds the Excel error #N/A for 'Doe, John'"
        $sheet.warnings | Should -Match "'Mobile' holds the Excel error #VALUE!"
        $sheet.warnings | Should -Not -Match 'Random'
    }

    It 'names lose their periods at import; other columns keep theirs' {
        $row = (& $importText "Employee,Manager,Description`n`"Doe Sr., John`",`"Roe Jr., Ann`",Sr. Engineer" $attributeMap).rows[0]
        $row.Employee | Should -Be 'Doe Sr, John'
        $row.Manager | Should -Be 'Roe Jr, Ann'
        $row.Description | Should -Be 'Sr. Engineer'
    }

    It 'blank rows are dropped quietly; a row with data but no name stays' {
        $sheet = & $importText "Employee,Department,Hired`n`"Doe, John`",IT,2026-01-05`n,,`n , ,`n`"Roe, Jane`",HR,`n,Sales," $attributeMap
        $sheet.rows | Should -HaveCount 3
        $sheet.rows[2].Department | Should -Be 'Sales'
        $sheet.notes | Should -Not -Match 'blank'
    }

    It '<clear>: any case and padding; the cell is blank on the row and listed in _clear; date and boolean columns raise no warning; a row of only clears is kept; no token set means it is ordinary text' {
        $sheet = Join-Path $TestDrive 'clear.csv'
        Set-Content -LiteralPath $sheet -Encoding UTF8 -Value "Employee,Hired,Email Hidden?,Mobile`n`"Doe, John`",<CLEAR>, <clear> ,555`n`"Only, Clears`",<clear>,,"
        $output = @(& { Import-EmployeeSheet -path $sheet -attributeMap $attributeMap -clearToken '<clear>'; Write-Console 'End' -kind section } 6>&1)
        $rows = @($output | Where-Object { $_ -isnot [System.Management.Automation.InformationRecord] })
        $rows | Should -HaveCount 2
        $rows[0]._clear -join ',' | Should -Be 'Hired,Email Hidden?'
        $rows[0].Hired | Should -BeNullOrEmpty
        $rows[0].'Email Hidden?' | Should -BeNullOrEmpty
        $rows[0].Mobile | Should -Be '555'
        $rows[1]._clear -join ',' | Should -Be 'Hired'
        (@($output | Where-Object { $_ -is [System.Management.Automation.InformationRecord] } | ForEach-Object { [string]$_ }) -join ' | ') | Should -Not -Match 'Unparseable|takes true or false'
        $noToken = @(Import-EmployeeSheet -path $sheet -attributeMap $attributeMap 6>$null)
        $noToken[0].PSObject.Properties['_clear'] | Should -BeNullOrEmpty
        $noToken[0].Mobile | Should -Be '555'
    }

    It "Windows-1252, UTF-8, UTF-8 with a BOM and a decomposed 'ñ' all read as 'Muñoz, Ana', and the BOM never reaches the header" {
        $text = "Employee,Job Title`r`n`"Muñoz, Ana`",Shift Leader`r`n"
        $forms = [ordered]@{
            windows1252 = [Text.Encoding]::GetEncoding(1252).GetBytes($text)
            utf8        = [Text.UTF8Encoding]::new($false).GetBytes($text)
            utf8Bom     = [byte[]](0xEF, 0xBB, 0xBF) + [Text.UTF8Encoding]::new($false).GetBytes($text)
            decomposed  = [Text.UTF8Encoding]::new($false).GetBytes($text.Replace('ñ', "n$([char]0x0303)"))
        }
        foreach ($form in $forms.Keys) {
            $path = Join-Path $TestDrive "encoding-$form.csv"
            [IO.File]::WriteAllBytes($path, $forms[$form])
            $row = @(Import-EmployeeSheet -path $path -attributeMap $attributeMap 6>$null)[0]
            [string]$row.Employee | Should -BeExactly 'Muñoz, Ana' -Because $form
            @($row.PSObject.Properties.Name)[0] | Should -BeExactly 'Employee' -Because $form
        }
    }
}

Describe 'Import-EmployeeSheet with an .xlsx (the bundled ImportExcel)' {
    BeforeAll {
        # The real module from the repo, not the stub, and never a TestDrive copy: a loaded EPPlus.dll stays locked.
        # The function itself is the one dot-sourced above
        Remove-Module ImportExcel -ErrorAction SilentlyContinue
        . (Join-Path $PSScriptRoot '../Helpers/Find-TestModule.ps1')
        Import-Module (Find-TestModule -name 'ImportExcel' -root (Join-Path $PSScriptRoot '../..')).FullName -Force 3>$null
        $attributeMap = Get-AttributeMap -config (Get-ToolkitConfig -system 'ActiveDirectory' -configs 'attributes')

        # Two tabs: 2025 (the old one) and 2026, whose row holds an error from a lookup, '1-2' turned into a date in a
        # text column, a real hire date and a plain number
        $tabsPath = Join-Path $TestDrive 'tabs.xlsx'
        [PSCustomObject]@{ Employee = 'Old, Tab'; Mobile = '111' } | Export-Excel -Path $tabsPath -WorksheetName '2025' -WarningAction SilentlyContinue
        $package = [PSCustomObject]@{ Employee = 'New, Tab'; Mobile = 'x'; Office = 'x'; Hired = 'x'; Extension = 'x' } | Export-Excel -Path $tabsPath -WorksheetName '2026' -PassThru -WarningAction SilentlyContinue
        $tab = $package.Workbook.Worksheets['2026']
        # ExcelErrorValue has no public constructor
        $tab.Cells['B2'].Value = [OfficeOpenXml.ExcelErrorValue].GetMethod('Create', [Reflection.BindingFlags]'Static,Public,NonPublic').Invoke($null, @([OfficeOpenXml.eErrorType]::NA))
        $tab.Cells['C2'].Value = [datetime]'2026-01-02'; $tab.Cells['C2'].Style.Numberformat.Format = 'd-mmm'
        $tab.Cells['D2'].Value = [datetime]'2026-03-04'; $tab.Cells['D2'].Style.Numberformat.Format = 'm/d/yyyy'
        $tab.Cells['E2'].Value = 1234
        Close-ExcelPackage $package

        $output = @(& { Import-EmployeeSheet -path $tabsPath -worksheet '2026' -attributeMap $attributeMap; Write-Console 'End' -kind section } 6>&1)
        $rows = @($output | Where-Object { $_ -isnot [System.Management.Automation.InformationRecord] })
        $printed = @($output | Where-Object { $_ -is [System.Management.Automation.InformationRecord] } | ForEach-Object { [string]$_ }) -join ' | '
    }

    AfterAll {
        Remove-Module ImportExcel -ErrorAction SilentlyContinue
    }

    It "the named tab is the one read (New, Tab, not 2025's Old, Tab)" {
        $rows | Should -HaveCount 1
        $rows[0].Employee | Should -Be 'New, Tab'
    }

    It 'an Excel error and a date in a text column are skipped with a warning; a real hire date and a plain number are kept' {
        $rows[0].Mobile | Should -BeNullOrEmpty
        $rows[0].Office | Should -BeNullOrEmpty
        $rows[0].Hired | Should -Not -BeNullOrEmpty
        [string]$rows[0].Extension | Should -Be '1234'
        $printed | Should -Match "'Mobile' holds the Excel error #N/A for 'New, Tab'"
        $printed | Should -Match "'Office' holds a date \(2-Jan\) for 'New, Tab'"
    }

    It 'the workbook itself is left as it was (a d-mmm cell reads back as a date)' {
        $fileAfter = Import-Excel -Path $tabsPath -WorksheetName '2026'
        $fileAfter[0].Office | Should -BeOfType [datetime]
        $fileAfter[0].Office.Day | Should -Be 2
    }

    It "'[!] Example HR Sheet.xlsx' is read by its literal path" {
        $bracketPath = Join-Path $TestDrive '[!] Example HR Sheet.xlsx'
        Copy-Item -LiteralPath $tabsPath -Destination $bracketPath
        $bracketRows = @(Import-EmployeeSheet -path $bracketPath -worksheet '2026' -attributeMap $attributeMap 6>$null)
        $bracketRows | Should -HaveCount 1
        $bracketRows[0].Employee | Should -Be 'New, Tab'
    }

    It "a file that won't open reads 'Couldn't open the sheet '{name}': {reason}'" {
        $badPath = Join-Path $TestDrive '[x] Not A Workbook.xlsx'
        Set-Content -LiteralPath $badPath 'not a workbook'
        { Import-EmployeeSheet -path $badPath -attributeMap $attributeMap 6>$null } | Should -Throw "Couldn't open the sheet '``[x``] Not A Workbook.xlsx': ?*"
    }
}
