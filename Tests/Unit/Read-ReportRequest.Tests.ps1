# Read-ReportRequest (Export-ADReport.ps1): the site, profile and manager levels typed at the prompt
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    . (Get-ScriptFunction -path (Join-Path $sandbox 'Scripts/ActiveDirectory/Export-ADReport.ps1') -name 'Resolve-ReportProfileName', 'Read-ReportRequest')

    # The prompt with the answers given in turn: the request it returns, and what it printed
    $ask = {
        param([string[]]$answers, [int]$maxManagerLevels = 10, [string[]]$validProfiles = @('hr', 'it', 'diagnostic-hr', 'diagnostic-it'))
        $global:promptAnswers = [System.Collections.Queue]::new([object[]]$answers)
        $output = @(& { Read-ReportRequest -siteChoices @('HQ', 'ALL') -validProfiles $validProfiles -profileAliases @{ 'diag-hr' = 'diagnostic-hr'; 'diag-it' = 'diagnostic-it' } -defaultProfile 'hr' -maxManagerLevels $maxManagerLevels } 6>&1)
        [PSCustomObject]@{
            request = @($output | Where-Object { $_ -is [hashtable] })[0]
            text    = @($output | Where-Object { $_ -isnot [hashtable] } | ForEach-Object { [string]$_ }) -join "`n"
        }
    }
}

AfterAll {
    Remove-Variable -Name promptAnswers -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Read-ReportRequest' {
    BeforeEach {
        # Test the queue's Count, not its truth: an Enter ('') must be answerable
        Mock Read-Host { if ($global:promptAnswers.Count -eq 0) { throw 'PROMPTED' }; [string]$global:promptAnswers.Dequeue() }
    }

    It "'-diag-hr' without -p is refused and asked again; 'HQ -p diag-it' then takes the alias" {
        $asked = & $ask @('HQ -diag-hr', 'HQ -p diag-it')
        $asked.text | Should -Match "isn't an option here"
        $asked.request.profile | Should -Be 'diagnostic-it'
        $asked.request.site | Should -Be 'HQ'
    }

    It "'HQ -p it -m 4' and 'HQ -managerLevels=3' give the levels; without -m it's 0" {
        $asked = & $ask @('HQ -p it -m 4')
        $asked.request.managerLevels | Should -Be 4
        $asked.request.profile | Should -Be 'it'
        $equals = & $ask @('HQ -managerLevels=3')
        $equals.request.managerLevels | Should -Be 3
        $equals.request.profile | Should -Be 'hr'
        (& $ask @('HQ -p it')).request.managerLevels | Should -Be 0
    }

    It 'over the cap or not a number is explained and asked again' {
        $retried = & $ask @('HQ -m 11', 'HQ -m two', 'HQ -m 2')
        $retried.request.managerLevels | Should -Be 2
        [regex]::Matches($retried.text, 'from 1 to 10').Count | Should -Be 2
    }

    It 'with no maxManagerLevels in reports.json, -m is refused and asked again; without -m it runs' {
        $noCap = & $ask @('HQ -m 3', 'HQ') 0
        $noCap.request.managerLevels | Should -Be 0
        $noCap.text | Should -Match 'no defaults.maxManagerLevels'
    }
}
