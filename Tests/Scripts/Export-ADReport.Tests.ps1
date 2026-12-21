# Export-ADReport end to end against the stub AD and the bundled ImportExcel:
# a report written, a failed run's record, -managerLevels and -includeAttributes from the command line and the
# prompt. Site HQ of the made-up configs holds the accounts; site BR's OUs are there but empty
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '../Stubs/ActiveDirectory/ActiveDirectory.psd1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive -realExcel
    # The real module here too, to read the workbooks back: the repo's, since a loaded EPPlus.dll stays locked and
    # the TestDrive couldn't be deleted. The script runs use the sandbox's copy in their own process
    Remove-Module ImportExcel -ErrorAction SilentlyContinue
    . (Join-Path $PSScriptRoot '../Helpers/Find-TestModule.ps1')
    Import-Module (Find-TestModule -name 'ImportExcel' -root (Join-Path $PSScriptRoot '../..')).FullName -Force 3>$null
    $base = 'OU=Example,DC=example,DC=test'
    $hq01 = "OU=HQ01,OU=users,OU=hq,$base"
    $state = @{ objects = @(
            New-StubADObject -class user -name 'Roe, Ann' -username 'aroe' -ou $hq01 -properties @{ employeeID = '1002'; Company = 'Example Fiber LLC'; department = 'Accounting'; title = 'Accountant' }
            New-StubADObject -class user -name 'Doe, John' -username 'jdoe1' -ou $hq01 -properties @{ employeeID = '1001'; Company = 'Example Fiber LLC'; department = 'Accounting'; title = 'Clerk'; manager = "CN=Roe\, Ann,$hq01"; ipPhone = '1234' }
            New-StubADObject -class organizationalUnit -name 'users' -ou "OU=branch,$base"
            New-StubADObject -class organizationalUnit -name 'contacts' -ou "OU=branch,$base"
        ) }
    $hrColumns = @((Get-Content -LiteralPath (Join-Path $sandbox 'Configurations/ActiveDirectory/reports.json') -Raw | ConvertFrom-Json).profiles.hr.columns).Count
    $run = { param([string]$arguments, [string[]]$answers = @()) Invoke-ToolkitScript -sandbox $sandbox -script 'Export-ADReport' -arguments $arguments -state $state -answers $answers }
}

AfterAll {
    Remove-Module ActiveDirectory, ImportExcel -Force -ErrorAction SilentlyContinue
}

Describe 'Export-ADReport' {
    It '-listProfiles reads no AD: exit 0, the profiles listed under the banner; nothing about the execution policy or the language mode' {
        $toolkitVersion = (Import-PowerShellDataFile -LiteralPath (Join-Path $sandbox 'Modules/ITAT.Global.Core/ITAT.Global.Core.psd1')).ModuleVersion
        $listed = & $run '-listProfiles'
        $listed.exit | Should -Be 0 -Because $listed.text
        $listed.text | Should -Match 'phonebook'
        $listed.text | Should -Match "Script  : Export-ADReport $([regex]::Escape($toolkitVersion))"
        $listed.text | Should -Not -Match 'Execution Policy|LanguageMode|FullLanguage|language mode'
        $listed.reads | Should -HaveCount 0
    }

    Context 'A report written' {
        BeforeAll {
            $written = & $run '-site HQ -p diag-it -quiet'
            $reportPath = Join-Path $sandbox 'Data/ActiveDirectory/HQ IT Diagnostic Org Chart Report.xlsx'
        }

        It 'a run with accounts writes the profile''s workbook, one row per account, and a successful record' {
            $written.exit | Should -Be 0
            Test-Path -LiteralPath $reportPath | Should -BeTrue
            $rows = @(Import-Excel -Path $reportPath)
            $rows | Should -HaveCount 2
            ($rows.Username | Sort-Object) -join ',' | Should -Be 'aroe,jdoe1'
            @($rows | Where-Object { $_.Username -eq 'jdoe1' })[0].Manager | Should -Be 'Roe, Ann'
            $written.records | Should -HaveCount 1
            $written.records[0].result | Should -Be 'success'
            $written.records[0].counts.accounts | Should -Be 2
            $written.records[0].items[0].outcome | Should -Be 'exported'
        }
    }

    Context 'A failed run' {
        BeforeAll {
            $failed = & $run '-site BR -p hr -quiet'
            $record = @($failed.records)[0]
        }

        It 'report: exit 1 and one record, named for site and profile' {
            $failed.exit | Should -Be 1
            $failed.records | Should -HaveCount 1
            @(Get-ChildItem -LiteralPath (Join-Path $sandbox 'Logs') -Recurse -Filter "Report Record *_?????? - BR hr - $env:USERNAME.json") | Should -HaveCount 1
        }

        It 'report record: failed, the site item is empty, the error says why' {
            $record.script | Should -Be 'Export-ADReport'
            $record.result | Should -Be 'failed'
            $record.items[0].site | Should -Be 'BR'
            $record.items[0].outcome | Should -Be 'empty'
            $record.error.message | Should -Match 'No accounts were returned'
            $record.inputs.profile | Should -Be 'hr'
            $record.sites[0] | Should -Be 'BR'
        }

        It 'report -quiet: no record path printed' {
            $failed.text | Should -Not -Match 'Run record:'
        }

        It 'a failed report shows the short error (consoleErrorDetail short): the message and where the detail is, no line or type' {
            $failed.text | Should -Match 'REPORT FAILED'
            $failed.text | Should -Match 'No accounts were returned'
            $failed.text | Should -Match 'The full error detail is in the run record'
            $failed.text | Should -Not -Match 'at line \d'
            $failed.text | Should -Not -Match 'System\.Management\.Automation\.RuntimeException'
        }
    }

    Context '-managerLevels' {
        It "command line: -m 3.2, 0 and 11 are refused before any record or AD query (3.2 used to round to 3)" {
            $decimal = & $run '-site HQ -p hr -m 3.2'
            $decimal.text | Should -Match "whole number from 1 to 10; '3.2'"
            (& $run '-site HQ -p hr -managerLevels 0').text | Should -Match "whole number from 1 to 10; '0'"
            (& $run '-site HQ -p hr -managerLevels 11').text | Should -Match "'11' isn't one"
            $decimal.records | Should -HaveCount 0
            $decimal.reads | Should -HaveCount 0
            $decimal.text | Should -Not -Match 'Loading'
        }

        It 'command line: -m 3 is shown and recorded as 3' {
            $three = & $run '-site HQ -p hr -m 3'
            $three.text | Should -Match 'Manager levels: 3'
            $three.records | Should -HaveCount 1
            $three.records[0].inputs.managerLevels | Should -Be 3
        }

        It "-m at the prompt wins over -managerLevels on the command line; without it, the command line's still counts" {
            (& $run '-m 2' @('HQ -p hr -m 4')).text | Should -Match 'Manager levels: 4'
            (& $run '-m 2' @('HQ -p hr')).text | Should -Match 'Manager levels: 2'
        }
    }

    It "-p without -site is the prompt's default (it fell back to hr); -p at the prompt still wins" {
        $cliProfile = & $run '-p phone' @('HQ')
        $cliProfile.text | Should -Match 'default: phonebook'
        $cliProfile.text | Should -Match 'Profile: phonebook'
        (& $run '-p phone' @('HQ -p it')).text | Should -Match 'Profile: it'
    }

    It 'end to end: alone it builds the custom profile; with -p hr it adds a column; the record keeps the list' {
        $customRun = & $run "-site HQ -quiet -includeAttributes 'employee, ipPhone(Extension)'"
        $customRun.text | Should -Match 'Profile: custom'
        $customRun.text | Should -Match 'Columns: 2 '
        $customRun.records[0].inputs.includeAttributes | Should -Be 'employee, ipPhone(Extension)'
        $customRun.records[0].inputs.profile | Should -Be 'custom'
        $hrRun = & $run "-site HQ -p hr -quiet -includeAttributes 'ipPhone(Extension)'"
        $hrRun.text | Should -Match 'Profile: hr'
        $hrRun.text | Should -Match "Columns: $($hrColumns + 1) "
    }
}
