# Get-NewAccountAttributes (Update-ADEmployee.ps1): the attributes a new account is created with
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
    . (Get-ScriptFunction -path (Join-Path $sandbox 'Scripts/ActiveDirectory/Update-ADEmployee.ps1') -name 'Import-EmployeeSheet', 'Get-UpdateProperties', 'Get-NewAccountAttributes')
    $attributeMap = Get-AttributeMap -config (Get-ToolkitConfig -system 'ActiveDirectory' -configs 'attributes')
    $sheet = Join-Path $TestDrive 'new.csv'
    Set-Content -LiteralPath $sheet -Encoding UTF8 -Value "Employee,Office,Home Drive`n`"A, One`",Plant 2,H:"
    $row = @(Import-EmployeeSheet -path $sheet -attributeMap $attributeMap 6>$null)[0]
}

Describe 'Get-NewAccountAttributes' {
    It 'a name with periods: none in cn or displayName, and the creation stamp' {
        $periodSheet = Join-Path $TestDrive 'periods.csv'
        Set-Content -LiteralPath $periodSheet -Encoding UTF8 -Value "Employee`n`"Doe Sr., John`""
        $periodRow = @(Import-EmployeeSheet -path $periodSheet -attributeMap $attributeMap 6>$null)[0]
        $created = Get-NewAccountAttributes -employee $periodRow -nameParts @{ sn = 'Doe Sr'; givenName = 'John' } -siteDetails $null `
            -attributeMap $attributeMap -companies @{ codeToName = @{}; nameToCode = @{} }
        $created.Name | Should -Be 'Doe Sr, John'
        $created.OtherAttributes['displayName'] | Should -Be 'Doe Sr, John'
        $created.OtherAttributes['comment'] | Should -Be $attributeMap.stamps['create'].comment
        $created.OtherAttributes['comment'] | Should -Match '^Scripted Modification - Creation by '
    }

    It "with -includeAttributes the sheet's value beats the site's; the site still fills the rest" {
        $created = Get-NewAccountAttributes -employee $row -nameParts @{ sn = 'A'; givenName = 'One' } -siteDetails ([PSCustomObject]@{ officeLocation = 'Site Office'; city = 'Springfield' }) `
            -attributeMap $attributeMap -companies @{ codeToName = @{}; nameToCode = @{} } -includeAttributes
        $created.OtherAttributes['physicalDeliveryOfficeName'] | Should -Be 'Plant 2'
        $created.OtherAttributes['l'] | Should -Be 'Springfield'
        $created.OtherAttributes['homeDrive'] | Should -Be 'H:'
    }

    It 'each site property goes to the attribute of its attributes.json entry; one with no entry, or no attribute, is not written' {
        $created = Get-NewAccountAttributes -employee $row -nameParts @{ sn = 'A'; givenName = 'One' } `
            -siteDetails ([PSCustomObject]@{ officeLocation = 'Site Office'; street = '1 Main St'; countryAbbrev = 'US'; parking = 'Lot B'; type = 'Staff' }) `
            -attributeMap $attributeMap -companies @{ codeToName = @{}; nameToCode = @{} }
        $created.OtherAttributes['physicalDeliveryOfficeName'] | Should -Be 'Site Office'
        $created.OtherAttributes['streetAddress'] | Should -Be '1 Main St'
        $created.OtherAttributes['c'] | Should -Be 'US'
        @($created.OtherAttributes.Values) | Should -Not -Contain 'Lot B'
        @($created.OtherAttributes.Values) | Should -Not -Contain 'Staff'
    }
}
