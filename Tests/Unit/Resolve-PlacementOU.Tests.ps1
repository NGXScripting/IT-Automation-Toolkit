# Resolve-PlacementOU (ITAT.ActiveDirectory.Core): the OU a department's people belong in, against the stub AD
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '../Stubs/ActiveDirectory/ActiveDirectory.psd1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    # One copy of each module: Mock and InModuleScope refuse to pick between an earlier test file's copy and this one
    Remove-Module ITAT.ActiveDirectory.Core, ITAT.Global.Core -ErrorAction SilentlyContinue
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
    $base = 'OU=Example,DC=example,DC=test'
    $hqUsers = "OU=users,OU=hq,$base"
    $environment = (Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment')['environment']
    $siteStandards = Get-Standardizations -config (Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'employeeStandardizations')
    $place = { param($department, $companyCode, $standards = $siteStandards, [switch]$contact) Resolve-PlacementOU -standards $standards -environment $environment -site 'HQ' -department $department -companyCode $companyCode -contact:$contact }
}

AfterAll {
    Remove-Module ActiveDirectory -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name stub -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Resolve-PlacementOU' {
    BeforeEach {
        # The OUs that exist; HQ02 has no maintenance OU
        $global:stub = @{
            objects = @(
                New-StubADObject -class organizationalUnit -name 'line 1' -ou "OU=production,OU=HQ01,$hqUsers"
                New-StubADObject -class organizationalUnit -name 'leadership training' -ou "OU=HQ02,$hqUsers"
                New-StubADObject -class organizationalUnit -name 'shipping' -ou "OU=HQ01,$hqUsers"
                New-StubADObject -class organizationalUnit -name 'contacts' -ou "OU=hq,$base"
            )
        }
        # Lookups are remembered for the run: each test starts a new one
        InModuleScope ITAT.ActiveDirectory.Core { $script:ouExists = @{} }
    }

    It '{company} becomes the company OU; a fixed path ignores it; no company or a missing OU give a reason, no DN' {
        (& $place 'Production, Line 1' 'HQ01').dn | Should -Be "OU=line 1,OU=production,OU=HQ01,$hqUsers"
        (& $place 'Leadership Training' 'HQ01').dn | Should -Be "OU=leadership training,OU=HQ02,$hqUsers"
        $noCompany = & $place 'Shipping' ''
        $noCompany.dn | Should -BeNullOrEmpty
        $noCompany.reason | Should -Match 'no company OU'
        $missing = & $place 'Maintenance' 'HQ02'
        $missing.dn | Should -BeNullOrEmpty
        $missing.reason | Should -Match "OU=maintenance,OU=HQ02.*doesn't exist"
    }

    It 'a set contactOU sends contacts there (under the site OU); empty keeps them with the users' {
        (& $place 'Shipping' 'HQ01' -contact).dn | Should -Be "OU=shipping,OU=HQ01,$hqUsers"
        $contactStandards = Get-Standardizations -config (Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'employeeStandardizations')
        $contactStandards.placement.contactOU = 'OU=contacts'
        (& $place 'Shipping' 'HQ01' $contactStandards -contact).dn | Should -Be "OU=contacts,OU=hq,$base"
    }

    It "through PowerShell 7's compatibility session (a RemoteException naming the AD type) 'not found' is still the OU-doesn't-exist reason; a server error still stops the call" {
        $global:stub.fail = @(
            @{ command = 'Get-ADOrganizationalUnit'; match = '*OU=maintenance*'; error = 'Remote:ADIdentityNotFoundException' }
            @{ command = 'Get-ADOrganizationalUnit'; match = '*OU=accounting*'; error = 'Remote:ADServerDownException' }
        )
        $missing = & $place 'Maintenance' 'HQ01'
        $missing.dn | Should -BeNullOrEmpty
        $missing.reason | Should -Match "doesn't exist"
        { & $place 'Accounting' 'HQ01' } | Should -Throw '*Directory object not found*'
    }

    It "a server error from the OU lookup stops the call; a real 'not found' is still the OU-doesn't-exist reason, asked of AD once" {
        $global:stub.fail = @(@{ command = 'Get-ADOrganizationalUnit'; match = '*OU=accounting*'; error = 'ADServerDownException' })
        { & $place 'Accounting' 'HQ01' } | Should -Throw '*Unable to contact the server*'
        (& $place 'Maintenance' 'HQ01').reason | Should -Match "doesn't exist"
        (& $place 'Maintenance' 'HQ01').dn | Should -BeNullOrEmpty
        @($global:stub.reads | Where-Object { $_ -like 'Get-ADOrganizationalUnit*OU=maintenance*' }) | Should -HaveCount 1
    }
}
