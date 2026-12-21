# Get-UpdateProperties (Update-ADEmployee.ps1): what an update writes for one sheet row
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
    . (Get-ScriptFunction -path (Join-Path $sandbox 'Scripts/ActiveDirectory/Update-ADEmployee.ps1') -name 'Import-EmployeeSheet', 'Get-UpdateProperties')
    $attributeMap = Get-AttributeMap -config (Get-ToolkitConfig -system 'ActiveDirectory' -configs 'attributes')
    $noLookups = @{ codeToName = @{}; nameToCode = @{} }
    $sheet = Join-Path $TestDrive 'include.csv'
    Set-Content -LiteralPath $sheet -Encoding UTF8 -Value "Employee,Office,Home Drive,Email Hidden?`n`"A, One`",Plant 2,H:,TRUE`n`"B, Two`",,,false"
    $rows = @(Import-EmployeeSheet -path $sheet -attributeMap $attributeMap 6>$null)
}

Describe 'Get-UpdateProperties' {
    It 'with -includeAttributes the includeAttributes entries are written (false still written, as a boolean); without it they aren''t' {
        $on = Get-UpdateProperties -employee $rows[0] -attributeMap $attributeMap -companies $noLookups -includeAttributes
        $on['physicalDeliveryOfficeName'] | Should -Be 'Plant 2'
        $on['homeDrive'] | Should -Be 'H:'
        $on['msExchHideFromAddressLists'] | Should -BeTrue
        $falseOn = Get-UpdateProperties -employee $rows[1] -attributeMap $attributeMap -companies $noLookups -includeAttributes
        $falseOn.ContainsKey('msExchHideFromAddressLists') | Should -BeTrue
        $falseOn['msExchHideFromAddressLists'] | Should -BeOfType [bool]
        $falseOn['msExchHideFromAddressLists'] | Should -BeFalse
        $falseOn.ContainsKey('homeDrive') | Should -BeFalse -Because 'an empty cell writes nothing'
        $off = Get-UpdateProperties -employee $rows[0] -attributeMap $attributeMap -companies $noLookups
        foreach ($attribute in 'physicalDeliveryOfficeName', 'homeDrive', 'msExchHideFromAddressLists') { $off.ContainsKey($attribute) | Should -BeFalse -Because $attribute }
    }

    It 'the match attribute is never written on an update; without -matchAttribute (a new account) it is' {
        $idSheet = Join-Path $TestDrive 'withid.csv'
        Set-Content -LiteralPath $idSheet -Encoding UTF8 -Value "Employee,Employee ID,Job Title`n`"A, One`",00123,Operator"
        $idRow = @(Import-EmployeeSheet -path $idSheet -attributeMap $attributeMap 6>$null)[0]
        $update = Get-UpdateProperties -employee $idRow -attributeMap $attributeMap -companies $noLookups -matchAttribute 'employeeID'
        $update.ContainsKey('employeeID') | Should -BeFalse
        $update['title'] | Should -Be 'Operator'
        (Get-UpdateProperties -employee $idRow -attributeMap $attributeMap -companies $noLookups)['employeeID'] | Should -Be '00123'
    }
}
