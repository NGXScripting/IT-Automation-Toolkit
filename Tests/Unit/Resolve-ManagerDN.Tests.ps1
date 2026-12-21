# Resolve-ManagerDN (ITAT.ActiveDirectory.Core): duplicate managers picked by the nearest OU, in process
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '../Stubs/ActiveDirectory/ActiveDirectory.psd1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    # Other files leave their own copies loaded, and Mock -ModuleName refuses two (as Read-ValidatedPassword)
    Remove-Module ITAT.ActiveDirectory.Core, ITAT.Global.Core -ErrorAction SilentlyContinue
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force

    $base = 'OU=Example,DC=example,DC=test'
    $hqUsers = "OU=users,OU=hq,$base"
    $hq01 = "OU=HQ01,$hqUsers"
    $hq02 = "OU=HQ02,$hqUsers"
    $brUsers = "OU=users,OU=br,$base"
    $hqBoss = New-StubADObject -class user -name 'Boss, Bob' -username 'bossb1' -ou $hq01
    $hq02Boss = New-StubADObject -class user -name 'Boss, Bob' -username 'bossb2' -ou $hq02
    $brBoss = New-StubADObject -class user -name 'Boss, Bob' -username 'bossb3' -ou $brUsers
    $settingOff = @{ environment = [PSCustomObject]@{ matchNearestManager = $false } }
    # The example environment.json leaves the pick to the operator: these tests turn it on
    $settingOn = @{ environment = [PSCustomObject]@{ matchNearestManager = $true } }
}

AfterAll {
    Remove-Module ITAT.ActiveDirectory.Core, ITAT.Global.Core, ActiveDirectory -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name stub -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Resolve-ManagerDN: duplicate managers' {
    BeforeEach {
        Mock Read-Host { throw 'PROMPTED' } -ModuleName ITAT.ActiveDirectory.Core
    }

    It 'picks the manager sharing the most OU levels with the user, with no prompt; escaped commas in the CN are not levels' {
        $global:stub = @{ objects = @($brBoss, $hqBoss) }
        Resolve-ManagerDN -managerName 'Boss, Bob' -userOU "OU=line 1,OU=production,$hq01" -config $settingOn | Should -Be $hqBoss.DistinguishedName
        Resolve-ManagerDN -managerName 'Boss, Bob' -userOU $brUsers -config $settingOn | Should -Be $brBoss.DistinguishedName
        Should -Invoke Read-Host -ModuleName ITAT.ActiveDirectory.Core -Times 0
    }

    It 'the company code prefix no longer decides: a user OU nearer the BR manager gets the BR manager' {
        $global:stub = @{ objects = @($hqBoss, $brBoss) }
        Resolve-ManagerDN -managerName 'Boss, Bob' -userOU "OU=temp,$brUsers" -config $settingOn | Should -Be $brBoss.DistinguishedName
    }

    It 'a tie asks, offering only the tied managers' {
        $global:stub = @{ objects = @($hqBoss, $brBoss, $hq02Boss) }
        Mock Read-Host { '2' } -ModuleName ITAT.ActiveDirectory.Core
        $output = Resolve-ManagerDN -managerName 'Boss, Bob' -userOU $hqUsers -config $settingOn 6>&1
        @($output | Where-Object { $_ -is [string] })[-1] | Should -Be $hq02Boss.DistinguishedName
        ($output | Out-String) | Should -Not -Match 'bossb3'
        Should -Invoke Read-Host -ModuleName ITAT.ActiveDirectory.Core -Times 1
    }

    It 'matchNearestManager false asks even when one manager is nearer' {
        $global:stub = @{ objects = @($hqBoss, $brBoss) }
        Mock Read-Host { '2' } -ModuleName ITAT.ActiveDirectory.Core
        $output = Resolve-ManagerDN -managerName 'Boss, Bob' -userOU $hq01 -config $settingOff 6>&1
        @($output | Where-Object { $_ -is [string] })[-1] | Should -Be $brBoss.DistinguishedName
        Should -Invoke Read-Host -ModuleName ITAT.ActiveDirectory.Core -Times 1
    }

    It 'without -userOU it asks, as before' {
        $global:stub = @{ objects = @($hqBoss, $brBoss) }
        Mock Read-Host { '1' } -ModuleName ITAT.ActiveDirectory.Core
        $output = Resolve-ManagerDN -managerName 'Boss, Bob' 6>&1
        @($output | Where-Object { $_ -is [string] })[-1] | Should -Be $hqBoss.DistinguishedName
        Should -Invoke Read-Host -ModuleName ITAT.ActiveDirectory.Core -Times 1
    }
}
