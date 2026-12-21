# Export-ReportExcel (ITAT.Global.Core): report workbooks written with the bundled ImportExcel and read back cell by
# cell. Autosize is off here: off Windows it needs GDI+
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    # The real module, not an earlier file's stub of the same name; from the repo, since a loaded EPPlus.dll stays
    # locked and the TestDrive couldn't be deleted
    Remove-Module ImportExcel -ErrorAction SilentlyContinue
    . (Join-Path $PSScriptRoot '../Helpers/Find-TestModule.ps1')
    Import-Module (Find-TestModule -name 'ImportExcel' -root (Join-Path $PSScriptRoot '../..')).FullName -Force 3>$null
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force

    # Writes one worksheet through Export-ReportExcel; returns every cell read back from the file, and the file
    $export = {
        param([object[]]$rows, [hashtable[]]$columnSpecs)
        $path = Join-Path $TestDrive ('report-' + [guid]::NewGuid().ToString('N').Substring(0, 6) + '.xlsx')
        Export-ReportExcel -sheets @(@{ name = 'Headquarters'; tableName = 'HQ_DATA'; data = $rows }) -path $path -columnSpecs $columnSpecs -excelOptions @{ autoSize = $false; headerBold = $true; freezeTopRow = $true } -WarningAction SilentlyContinue | Out-Null
        $package = Open-ExcelPackage -Path $path
        try {
            $sheet = $package.Workbook.Worksheets['Headquarters']
            $cells = @{}
            foreach ($cell in $sheet.Cells[$sheet.Dimension.Address]) {
                $cells[$cell.Address] = [PSCustomObject]@{ value = $cell.Value; formula = [string]$cell.Formula; link = $cell.Hyperlink }
            }
        } finally {
            Close-ExcelPackage $package -NoSave
        }
        [PSCustomObject]@{ cells = $cells; path = $path }
    }
}

AfterAll {
    Remove-Module ImportExcel -ErrorAction SilentlyContinue
}

Describe 'Export-ReportExcel' {
    Context "AD text that starts with '=' stays text; web addresses stay text" {
        BeforeAll {
            $cells = (& $export @(
                    [PSCustomObject]@{ Employee = 'Doe, John'; Notes = '=1+1'; Web = 'http://evil.example/x' }
                    [PSCustomObject]@{ Employee = '=HYPERLINK("http://evil.example/x","Click")'; Notes = "=cmd|'/c calc'!A1"; Web = 'www.example.test' }
                )).cells
        }

        It "no cell holds a formula; '=' text comes back exactly as written" {
            @($cells.Values | Where-Object { $_.formula }) | Should -HaveCount 0
            $cells['B2'].value | Should -Be '=1+1'
            $cells['A3'].value | Should -Be '=HYPERLINK("http://evil.example/x","Click")'
            $cells['B3'].value | Should -Be "=cmd|'/c calc'!A1"
        }

        It 'a web address is plain text, not a hyperlink' {
            @($cells.Values | Where-Object { $_.link }) | Should -HaveCount 0
            $cells['C2'].value | Should -Be 'http://evil.example/x'
        }

        It 'ordinary text is untouched' {
            $cells['A2'].value | Should -Be 'Doe, John'
            $cells['A1'].value | Should -Be 'Employee'
        }
    }

    Context 'text that looks like a number stays as written, with no Excel warning' {
        BeforeAll {
            $written = & $export @(
                [PSCustomObject]@{ Employee = 'Doe, John'; Code = '00123'; Rate = '374.4900'; Count = '12' }
                [PSCustomObject]@{ Employee = 'Roe, Jane'; Code = '835.1000'; Rate = '1e3'; Count = 'n/a' }
            ) @(@{ header = 'Employee' }, @{ header = 'Code' }, @{ header = 'Rate'; conditionalFormat = @(@{ rule = 'notBlank'; background = '#FFFF00' }) }, @{ header = 'Count' })
            $cells = $written.cells
        }

        It "'00123', '374.4900', '835.1000' and '1e3' stay text exactly as written (374.4900 became 374.49)" {
            # -BeExactly on strings: a number read back would compare equal after conversion (123 -eq '00123')
            foreach ($address in 'B2', 'C2', 'B3', 'C3') { $cells[$address].value | Should -BeOfType [string] }
            $cells['B2'].value | Should -BeExactly '00123'
            $cells['C2'].value | Should -BeExactly '374.4900'
            $cells['B3'].value | Should -BeExactly '835.1000'
            $cells['C3'].value | Should -BeExactly '1e3'
        }

        It "'12' stays text too (the 'number' format alias went: nothing could set it)" {
            $cells['D2'].value | Should -BeExactly '12'
            $cells['D3'].value | Should -Be 'n/a'
        }

        It "the sheet ignores 'number stored as text' across its range, after conditional formatting and before the table" {
            Add-Type -AssemblyName System.IO.Compression.FileSystem
            $zip = [IO.Compression.ZipFile]::OpenRead($written.path)
            try {
                $reader = New-Object IO.StreamReader(@($zip.Entries | Where-Object { $_.FullName -like 'xl/worksheets/sheet*.xml' })[0].Open())
                [xml]$sheetXml = $reader.ReadToEnd()
                $reader.Close()
            } finally {
                $zip.Dispose()
            }
            $order = [System.Collections.Generic.List[string]]@($sheetXml.DocumentElement.ChildNodes | ForEach-Object { $_.LocalName })
            $ignored = $sheetXml.DocumentElement.ignoredErrors.ignoredError
            $ignored.sqref | Should -Be 'A1:D3'
            $ignored.numberStoredAsText | Should -Be '1'
            $order.IndexOf('conditionalFormatting') | Should -BeLessThan $order.IndexOf('ignoredErrors')
            $order.IndexOf('ignoredErrors') | Should -Be ($order.IndexOf('tableParts') - 1)
        }
    }

    It 'a number from a number column is a numeric cell; text beside it in the same column stays text' {
        $cells = (& $export @(
                [PSCustomObject]@{ Employee = 'Doe, John'; 'Employee ID' = [long]12345 }
                [PSCustomObject]@{ Employee = 'Roe, Jane'; 'Employee ID' = '00123' }
            ) @(@{ header = 'Employee' }, @{ header = 'Employee ID' })).cells
        $cells['B2'].value | Should -BeOfType [double]
        $cells['B2'].value | Should -Be 12345
        $cells['B3'].value | Should -BeExactly '00123'
    }
}
