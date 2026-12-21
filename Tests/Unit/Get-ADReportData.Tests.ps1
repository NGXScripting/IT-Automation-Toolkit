# Get-ADReportData (ITAT.ActiveDirectory.Core): one site's search, scopes applied, against the stub AD.
# Each search base returns the accounts under it, as AD does
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '../Stubs/ActiveDirectory/ActiveDirectory.psd1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force

    $hqUsers = 'OU=users,OU=hq,OU=Example,DC=example,DC=test'
    # A regular account, a terminated one, a service account by its name (.*-svc-.*) and a contractor (kmoss)
    $global:stub = @{ objects = @(
            New-StubADObject -class user -name 'Doe, John' -username 'jdoe1' -ou "OU=HQ01,$hqUsers"
            New-StubADObject -class user -name 'Gone, Gary' -username 'gone1' -ou "OU=terminated,OU=IT,$hqUsers" -properties @{ Enabled = $false }
            New-StubADObject -class user -name 'Service, X' -username 'hq-svc-x' -ou "OU=HQ01,$hqUsers"
            New-StubADObject -class user -name 'Moss, Kim' -username 'kmoss' -ou "OU=HQ01,$hqUsers"
            # The service scope's OUs: a search base that doesn't exist throws, as in AD
            New-StubADObject -class organizationalUnit -name 'svc' -ou "OU=IT,$hqUsers"
            New-StubADObject -class organizationalUnit -name 'shared email' -ou "OU=IT,$hqUsers"
        ) }

    # The usernames a one-column profile finds with the scope settings given (only, include, exclude)
    $search = {
        param([hashtable]$settings)
        $config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'reports', 'attributes'
        $scopeProfile = [PSCustomObject]@{ description = 'scope test'; fileName = 'scope.xlsx'; objectTypes = @('user'); sortBy = 'username'; columns = @('username') }
        foreach ($key in $settings.Keys) { $scopeProfile | Add-Member -NotePropertyName $key -NotePropertyValue $settings[$key] }
        $config['reports'].profiles | Add-Member -NotePropertyName scopetest -NotePropertyValue $scopeProfile
        $context = Get-ADReportContext -config $config -reportProfile 'scopetest' -sites @('HQ')
        (@(Get-ADReportData -context $context -site 'HQ' | ForEach-Object { $_.Username }) | Sort-Object) -join ','
    }
}

AfterAll {
    Remove-Module ActiveDirectory -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name stub -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Get-ADReportData' {
    It 'search loop: none set skips every scope; only finds just the terminated; include adds them back (named wins over exclude); exclude [] keeps all' {
        & $search @{} | Should -Be 'jdoe1'
        & $search @{ only = @('terminated') } | Should -Be 'gone1'
        & $search @{ include = @('terminated', 'contractors') } | Should -Be 'gone1,jdoe1,kmoss'
        & $search @{ exclude = @() } | Should -Be 'gone1,hq-svc-x,jdoe1,kmoss'
    }

    It 'search loop: only service finds a -svc- account in the normal search' {
        & $search @{ only = @('service') } | Should -Be 'hq-svc-x'
    }
}
