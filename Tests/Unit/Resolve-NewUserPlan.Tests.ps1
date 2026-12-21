# Resolve-NewUserPlan (ITAT.ActiveDirectory.Core): one new user's username, password and flags, shared by Update and Convert
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '../Stubs/ActiveDirectory/ActiveDirectory.psd1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    # One copy of each module: Mock and InModuleScope refuse to pick between an earlier test file's copy and this one
    Remove-Module ITAT.ActiveDirectory.Core, ITAT.Global.Core -ErrorAction SilentlyContinue
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
    $accounts = (Get-ToolkitConfig -system 'ActiveDirectory' -configs 'accounts')['accounts']
    $policy = [PSCustomObject]@{ MinPasswordLength = 8; ComplexityEnabled = $true }
    # The plan and the console text; $answers are typed at the username prompt in turn
    $getPlan = {
        param([string]$jobTitle, [string[]]$answers, [hashtable]$extra = @{})
        $script:answers = [System.Collections.Queue]::new([object[]]$answers)
        $output = @(& { Resolve-NewUserPlan -accountsConfig $accounts -displayName 'Doe, John' -jobTitle $jobTitle -surname 'Doe' -givenName 'John' `
                    -passwordMode 'perUser' -passwordProfileName 'activeDirectory' -passwordPolicy $policy @extra } 3>&1 6>&1)
        [PSCustomObject]@{
            plan = @($output | Where-Object { $_ -is [PSCustomObject] -and $_.PSObject.Properties['flags'] })[0]
            text = ($output | Where-Object { $_ -is [System.Management.Automation.InformationRecord] } | ForEach-Object { [string]$_ }) -join ' | '
        }
    }
}

AfterAll {
    Remove-Module ActiveDirectory -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name stub -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Resolve-NewUserPlan' {
    BeforeEach {
        # Every username is free
        $global:stub = @{ objects = @() }
        InModuleScope ITAT.ActiveDirectory.Core { $script:reusedPasswords = @{} }
        Mock Read-Host -ModuleName ITAT.ActiveDirectory.Core {
            if ($AsSecureString) { return (ConvertTo-SecureString 'Plan#Pass26' -AsPlainText -Force) }
            if ($script:answers.Count) { return $script:answers.Dequeue() }
            throw 'PROMPTED'
        }
    }

    It "with no account type: the default template's name, one typed password asked as 'Password for ''doe1'':', the newAccount flags" {
        $result = & $getPlan 'Shift Leader' ''
        $result.plan.username | Should -Be 'doe1'
        $result.plan.password | Should -BeOfType [securestring]
        $result.text | Should -Match "Password for 'doe1':"
        $result.text | Should -Not -Match 'the new user'
        $result.plan.flags.enabled | Should -BeTrue
        $result.plan.flags.passwordNeverExpires | Should -BeFalse
        $result.plan.sharedPassword | Should -BeFalse
        $result.plan.typeMode | Should -Be 'perUser'
        Should -Invoke Read-Host -ModuleName ITAT.ActiveDirectory.Core -Times 1 -Exactly -ParameterFilter { $AsSecureString }
    }

    It "an LTO title picks the type's template, batch mode and flags; -skipPassword asks for no password" {
        $result = & $getPlan 'LTO, Finishing' '' @{ skipPassword = $true }
        $result.plan.username | Should -Be 'hq-lto-doe1'
        $result.plan.typeName | Should -Be 'LTO'
        $result.plan.typeMode | Should -Be 'batch'
        $result.plan.sharedPassword | Should -BeTrue
        $result.plan.flags.passwordNeverExpires | Should -BeTrue
        $result.plan.flags.cannotChangePassword | Should -BeTrue
        $result.plan.password | Should -BeNullOrEmpty
        Should -Invoke Read-Host -ModuleName ITAT.ActiveDirectory.Core -Times 0 -Exactly -ParameterFilter { $AsSecureString }
    }

    It "a whole-run batch password is handed over without asking; an LTO's own batch still asks its shared password" {
        $runPassword = ConvertTo-SecureString 'Batch#Run26' -AsPlainText -Force
        $batch = & $getPlan 'Shift Leader' '' @{ batchPassword = $runPassword }
        [object]::ReferenceEquals($batch.plan.password, $runPassword) | Should -BeTrue
        Should -Invoke Read-Host -ModuleName ITAT.ActiveDirectory.Core -Times 0 -Exactly -ParameterFilter { $AsSecureString }
        $lto = & $getPlan 'LTO, Finishing' '' @{ batchPassword = $runPassword }
        [object]::ReferenceEquals($lto.plan.password, $runPassword) | Should -BeFalse
        $lto.text | Should -Match 'Password for every LTO account in this run'
        Should -Invoke Read-Host -ModuleName ITAT.ActiveDirectory.Core -Times 1 -Exactly -ParameterFilter { $AsSecureString }
    }

    It 'no username agreed returns a plan with no username, no password and no flags, and asks no password' {
        $result = & $getPlan 'Shift Leader' @('a b', 'a b', 'a b', 'a b', 'a b')
        $result.plan | Should -Not -BeNullOrEmpty
        $result.plan.username | Should -BeNullOrEmpty
        $result.plan.password | Should -BeNullOrEmpty
        $result.plan.flags | Should -BeNullOrEmpty
        Should -Invoke Read-Host -ModuleName ITAT.ActiveDirectory.Core -Times 0 -Exactly -ParameterFilter { $AsSecureString }
    }
}
