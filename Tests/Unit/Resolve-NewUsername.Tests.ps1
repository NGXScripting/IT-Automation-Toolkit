# Resolve-NewUsername (ITAT.ActiveDirectory.Core): a new account's username, from the sheet or the template, against the stub AD
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '../Stubs/ActiveDirectory/ActiveDirectory.psd1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    # One copy of each module: Mock and InModuleScope refuse to pick between an earlier test file's copy and this one
    Remove-Module ITAT.ActiveDirectory.Core, ITAT.Global.Core -ErrorAction SilentlyContinue
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
    $hq01 = 'OU=HQ01,OU=users,OU=hq,OU=Example,DC=example,DC=test'
    # The username agreed, and the console text; $answers are typed at the prompt in turn
    $resolve = {
        param([string]$sheetUsername, [string[]]$answers = @())
        $script:answers = [System.Collections.Queue]::new([object[]]$answers)
        $global:stub.reads = @()
        $output = @(& { Resolve-NewUsername -displayName 'Doe, John' -template '{sn:7}{n}' -surname 'Doe' -givenName 'John' -sheetUsername $sheetUsername } 3>&1 6>&1)
        [PSCustomObject]@{
            name = @($output | Where-Object { $_ -is [string] })[0]
            text = ($output | Where-Object { $_ -isnot [string] } | ForEach-Object { [string]$_ }) -join ' | '
        }
    }
}

AfterAll {
    Remove-Module ActiveDirectory -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name stub -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Resolve-NewUsername' {
    BeforeEach {
        # jdoe1 and doe1 are taken, so the template's name is doe2
        $global:stub = @{
            objects = @(
                New-StubADObject -class user -name 'Doe, Jim' -username 'jdoe1' -ou $hq01
                New-StubADObject -class user -name 'Doe, Dan' -username 'doe1' -ou $hq01
            )
        }
        Mock Read-Host -ModuleName ITAT.ActiveDirectory.Core { if ($script:answers.Count) { return $script:answers.Dequeue() }; throw 'PROMPTED' }
    }

    It 'a usable, free sheet username is taken with no prompt' {
        $result = & $resolve 'Free.Name'
        $result.name | Should -Be 'free.name'
        $result.text | Should -Match "Username 'free.name' \(from sheet\)"
        Should -Invoke Read-Host -ModuleName ITAT.ActiveDirectory.Core -Times 0 -Exactly
    }

    It "'a b/c', '*' and a 21-character sheet username are refused before any lookup, and the prompt offers the template's name" {
        $spaced = & $resolve 'a b/c' ''
        $spaced.name | Should -Be 'doe2'
        $spaced.text | Should -Match "Username from the sheet: 'a b/c' contains characters AD will not accept"
        @($global:stub.reads -match 'a b') | Should -BeNullOrEmpty
        $star = & $resolve '*' ''
        $star.name | Should -Be 'doe2'
        @($global:stub.reads -like '*sAMAccountName=`**') | Should -BeNullOrEmpty
        $long = & $resolve ('x' * 21) ''
        $long.name | Should -Be 'doe2'
        $long.text | Should -Match 'is 21 characters; a logon name is at most 20'
    }

    It "a taken sheet username warns and offers the template's name, not the taken one" {
        $taken = & $resolve 'jdoe1' ''
        $taken.name | Should -Be 'doe2'
        $taken.text | Should -Match "'jdoe1' is already taken"
        $taken.text | Should -Match 'Suggested:\s*\|\s*doe2'
    }

    It 'a typed name over 20 characters is refused and asked again' {
        $typed = & $resolve '' ('y' * 21), 'okname'
        $typed.name | Should -Be 'okname'
        $typed.text | Should -Match 'is 21 characters'
    }

    It "an AD error during the lookup stops, instead of reading as 'free'" {
        $global:stub.fail = @(@{ command = 'Get-ADObject'; match = '*free.name*'; error = 'The server is not operational' })
        { & $resolve 'free.name' } | Should -Throw '*not operational*'
    }
}
