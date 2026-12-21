# Compare-Properties (Update-ADEmployee.ps1): which attributes an update changes
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    . (Get-ScriptFunction -path (Join-Path $sandbox 'Scripts/ActiveDirectory/Update-ADEmployee.ps1') -name 'Compare-Properties')
}

Describe 'Compare-Properties' {
    It "a change of case only is a change; the same manager DN, text and true are not" {
        $managerDN = 'CN=Roe\, Ann,OU=HQ01,OU=users,OU=hq,OU=Example,DC=example,DC=test'
        $changes = @(Compare-Properties -employeeName 'Case, Cal' `
                -oldProperties @{ title = 'lube tech'; sn = 'MCDONALD'; manager = $managerDN; office = 'Plant 2'; msExchHideFromAddressLists = $true } `
                -newProperties @{ title = 'Lube Tech'; sn = 'McDonald'; manager = $managerDN; office = 'Plant 2'; msExchHideFromAddressLists = $true })
        (@($changes.Property) | Sort-Object) -join ',' | Should -Be 'sn,title'
        @($changes | Where-Object { $_.Property -eq 'title' })[0].NewValue | Should -BeExactly 'Lube Tech'
    }

    It 'a new value where AD has none is a change; nothing to write is none' {
        @(Compare-Properties -employeeName 'New, Nia' -oldProperties @{} -newProperties @{ title = 'Electrician' }).Property | Should -Be 'title'
        @(Compare-Properties -employeeName 'Same, Sid' -oldProperties @{ title = 'Electrician' } -newProperties @{}) | Should -HaveCount 0
    }
}
