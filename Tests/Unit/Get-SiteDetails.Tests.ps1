# Get-SiteDetails (ITAT.ActiveDirectory.Core): a company's address and location
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
}

Describe 'Get-SiteDetails' {
    It 'reads environment.json by itself when no config is handed in: the company''s site properties' {
        (Get-SiteDetails -companyCode 'HQ01').officeLocation | Should -Be 'Headquarters'
        (Get-SiteDetails -companyCode ' br01 ').city | Should -Be 'Branchville'
    }

    It 'a company not in environment.json gets a warning and no details, even when its first two letters name a site' {
        Get-SiteDetails -companyCode 'HQ99' 6>$null | Should -BeNullOrEmpty
        (Get-SiteDetails -companyCode 'HQ99' 6>&1 | Out-String) | Should -Match "No site found in environment.json for company 'HQ99'"
    }
}
