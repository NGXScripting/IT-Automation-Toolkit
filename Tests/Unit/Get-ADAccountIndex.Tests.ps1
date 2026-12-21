# Get-ADAccountIndex (ITAT.ActiveDirectory.Core): every account by display name, for manager lookups, against the stub AD
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '../Stubs/ActiveDirectory/ActiveDirectory.psd1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
}

AfterAll {
    Remove-Module ActiveDirectory -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name stub -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Get-ADAccountIndex' {
    It "the keys are in the same Unicode form as the sheet's names: a decomposed 'ñ' in AD is found as 'Muñoz, Ana'" {
        $global:stub = @{ objects = @(New-StubADObject -class user -name "Mun$([char]0x0303)oz, Ana" -username 'munoza' -ou 'OU=HQ01,OU=users,OU=hq,OU=Example,DC=example,DC=test' -properties @{ displayName = "Mun$([char]0x0303)oz, Ana" }) }
        $index = Get-ADAccountIndex -config @{ environment = [PSCustomObject]@{ baseOU = 'OU=Example,DC=example,DC=test' } }
        $index['users'].ContainsKey('Muñoz, Ana') | Should -BeTrue
    }

    It "periods are ignored: 'Doe Sr., John' is found as 'Doe Sr, John', and both spellings are one duplicate set" {
        $hq01 = 'OU=HQ01,OU=users,OU=hq,OU=Example,DC=example,DC=test'
        $global:stub = @{ objects = @(
                New-StubADObject -class user -name 'Doe Sr., John' -username 'jdoesr' -ou $hq01
                New-StubADObject -class user -name 'Roe, Ann' -username 'aroe' -ou $hq01
            ) }
        $environment = @{ environment = [PSCustomObject]@{ baseOU = 'OU=Example,DC=example,DC=test' } }
        $index = Get-ADAccountIndex -config $environment
        @($index['users']['Doe Sr, John'])[0].SamAccountName | Should -Be 'jdoesr'
        $global:stub.objects += New-StubADObject -class user -name 'Doe Sr, John' -username 'jdoesr2' -ou $hq01
        @((Get-ADAccountIndex -config $environment)['users']['Doe Sr, John']) | Should -HaveCount 2
    }

    It 'by employeeID, users and contacts are indexed by their ID; one with no ID is in the name index only; a shared ID is one set of two' {
        $hq01 = 'OU=HQ01,OU=users,OU=hq,OU=Example,DC=example,DC=test'
        $global:stub = @{ objects = @(
                New-StubADObject -class user -name 'Doe, John' -username 'jdoe1' -ou $hq01 -properties @{ employeeID = ' 00123 ' }
                New-StubADObject -class user -name 'Roe, Ann' -username 'aroe' -ou $hq01
                New-StubADObject -class user -name 'Twin, One' -username 'twin1' -ou $hq01 -properties @{ employeeID = '900' }
                New-StubADObject -class user -name 'Twin, Two' -username 'twin2' -ou $hq01 -properties @{ employeeID = '900' }
                New-StubADObject -class contact -name 'Contact, Cal' -ou $hq01 -properties @{ employeeID = 'C55' }
            ) }
        $index = Get-ADAccountIndex -config @{ environment = [PSCustomObject]@{ baseOU = 'OU=Example,DC=example,DC=test' } } -matchKey 'employeeID'
        @($index['keyUsers']['00123'])[0].SamAccountName | Should -Be 'jdoe1'
        $index['keyUsers'].ContainsKey('123') | Should -BeFalse
        @($index['keyUsers']['900']) | Should -HaveCount 2
        @($index['keyContacts']['c55'])[0].Name | Should -Be 'Contact, Cal'
        $index['keyUsers'].Count | Should -Be 2
        $index['users'].ContainsKey('Roe, Ann') | Should -BeTrue
    }

    It 'by objectGUID the keys are the GUIDs in AD''s form; by displayName the key indexes are the name indexes' {
        $guid = [guid]::NewGuid()
        $global:stub = @{ objects = @(New-StubADObject -class user -name 'Guid, Gus' -username 'ggus' -ou 'OU=HQ01,OU=users,OU=hq,OU=Example,DC=example,DC=test' -properties @{ ObjectGUID = $guid }) }
        $config = @{ environment = [PSCustomObject]@{ baseOU = 'OU=Example,DC=example,DC=test' } }
        @((Get-ADAccountIndex -config $config -matchKey 'objectGUID')['keyUsers'][$guid.ToString()])[0].SamAccountName | Should -Be 'ggus'
        $byName = Get-ADAccountIndex -config $config
        [object]::ReferenceEquals($byName['keyUsers'], $byName['users']) | Should -BeTrue
    }
}

Describe 'ConvertTo-MatchKey' {
    It 'a GUID with braces or in capitals is AD''s form; an Employee ID is trimmed and keeps its leading zeros ; a name loses its periods; blank is empty' {
        ConvertTo-MatchKey -matchKey 'objectGUID' -value '{3F2504E0-4F89-11D3-9A0C-0305E82C3301}' | Should -BeExactly '3f2504e0-4f89-11d3-9a0c-0305e82c3301'
        ConvertTo-MatchKey -matchKey 'objectGUID' -value ([guid]'3f2504e0-4f89-11d3-9a0c-0305e82c3301') | Should -BeExactly '3f2504e0-4f89-11d3-9a0c-0305e82c3301'
        ConvertTo-MatchKey -matchKey 'objectGUID' -value ' not-a-guid ' | Should -Be 'not-a-guid'
        ConvertTo-MatchKey -matchKey 'employeeID' -value ' 00123 ' | Should -Be '00123'
        ConvertTo-MatchKey -matchKey 'displayName' -value 'Doe Sr., John' | Should -Be 'Doe Sr, John'
        ConvertTo-MatchKey -matchKey 'employeeID' -value $null | Should -Be ''
    }
}
