# Select-SheetTab (Update-ADEmployee.ps1): which tab of an update workbook is read.
# Workbooks are written and read with the bundled ImportExcel
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    # The real ImportExcel from the repo, never a TestDrive copy: a loaded EPPlus.dll stays locked
    Remove-Module ImportExcel -ErrorAction SilentlyContinue
    . (Join-Path $PSScriptRoot '../Helpers/Find-TestModule.ps1')
    Import-Module (Find-TestModule -name 'ImportExcel' -root (Join-Path $PSScriptRoot '../..')).FullName -Force 3>$null
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    . (Get-ScriptFunction -path (Join-Path $sandbox 'Scripts/ActiveDirectory/Update-ADEmployee.ps1') -name 'Select-SheetTab')

    # Two tabs, as a workbook kept a tab per year would be: 2025 first (the old one), 2026 second; and one with a single tab
    $tabsPath = Join-Path $TestDrive 'tabs.xlsx'
    [PSCustomObject]@{ Employee = 'Old, Tab' } | Export-Excel -Path $tabsPath -WorksheetName '2025' -WarningAction SilentlyContinue
    [PSCustomObject]@{ Employee = 'New, Tab' } | Export-Excel -Path $tabsPath -WorksheetName '2026' -WarningAction SilentlyContinue
    $singlePath = Join-Path $TestDrive 'single.xlsx'
    [PSCustomObject]@{ Employee = 'Only, Tab' } | Export-Excel -Path $singlePath -WorksheetName 'Sheet1' -WarningAction SilentlyContinue

    # The tab picked with the answers given in turn, and what was printed
    $pick = {
        param([string]$path, [string]$worksheet, [string[]]$answers = @())
        $global:promptAnswers = [System.Collections.Queue]::new([object[]]$answers)
        $output = @(& { Select-SheetTab -path $path -worksheet $worksheet } 6>&1)
        [PSCustomObject]@{
            tab  = @($output | Where-Object { $_ -is [string] })[0]
            text = @($output | Where-Object { $_ -isnot [string] } | ForEach-Object { [string]$_ }) -join ' | '
        }
    }
    $pickError = { param([string]$path, [string]$worksheet) try { & $pick $path $worksheet | Out-Null; '' } catch { $_.Exception.Message } }
}

AfterAll {
    Remove-Module ImportExcel -ErrorAction SilentlyContinue
    Remove-Variable -Name promptAnswers -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Select-SheetTab' {
    BeforeEach {
        Mock Read-Host { if ($global:promptAnswers.Count -eq 0) { throw 'PROMPTED' }; [string]$global:promptAnswers.Dequeue() }
    }

    It 'with two tabs both are listed and one is asked for; Enter, an unknown answer and then 2 picks 2026; a name works too' {
        $picked = & $pick $tabsPath '' @('', 'nope', '2')
        $picked.tab | Should -Be '2026'
        $picked.text | Should -Match '1  2025'
        $picked.text | Should -Match '2  2026'
        [regex]::Matches($picked.text, "isn't one of the tabs").Count | Should -Be 2
        (& $pick $tabsPath '' @('2025')).tab | Should -Be '2025'
    }

    It '-worksheet (any case) asks nothing; one tab asks nothing; an unknown -worksheet names the tabs there are' {
        (& $pick $tabsPath '2026').tab | Should -Be '2026'
        (& $pick $singlePath '').tab | Should -Be 'Sheet1'
        & $pickError $tabsPath 'March' | Should -Match "no tab named 'March'. Its tabs: 2025, 2026"
    }

    It "'[!] Example HR Sheet.xlsx' is read by its literal path: its tabs are listed" {
        $bracketPath = Join-Path $TestDrive '[!] Example HR Sheet.xlsx'
        Copy-Item -LiteralPath $tabsPath -Destination $bracketPath
        (& $pick $bracketPath '2026').tab | Should -Be '2026'
    }

    It "a file that won't open reads 'Couldn't open the sheet '{name}': {reason}', not ImportExcel's own error" {
        $badPath = Join-Path $TestDrive '[x] Not A Workbook.xlsx'
        Set-Content -LiteralPath $badPath 'not a workbook'
        $badError = & $pickError $badPath ''
        $badError | Should -BeLike "Couldn't open the sheet '``[x``] Not A Workbook.xlsx': ?*"
        $badError | Should -Not -Match 'FileStream|Get-ExcelSheetInfo'
    }
}
