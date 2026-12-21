# Get-ADReportContext (ITAT.ActiveDirectory.Core): a report profile turned into columns, AD properties, scopes and
# settings, on the made-up configs and the stub AD
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '../Stubs/ActiveDirectory/ActiveDirectory.psd1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force

    $base = 'OU=Example,DC=example,DC=test'
    $hqUsers = "OU=users,OU=hq,$base"
    $terminatedOU = "OU=terminated,OU=IT,OU=users,OU=hq,$base"
    $contactsOU = "OU=contacts,OU=hq,$base"
    # One account, so the base OU exists for the manager index query
    $global:stub = @{ objects = @(New-StubADObject -class user -name 'Doe, John' -username 'jdoe1' -ou "OU=HQ01,$hqUsers") }

    # A context for site HQ; the stub's reads are cleared first, so each count is this call's alone
    $newContext = {
        param($config, [string]$profileName, [int]$levels = 0, [string]$include = '')
        $global:stub.reads = @()
        $passOn = @{ config = $config; reportProfile = $profileName; sites = @('HQ'); managerLevels = $levels }
        if ($include) { $passOn.includeAttributes = $include }
        Get-ADReportContext @passOn
    }
    $contextError = { param($config, [string]$profileName, [int]$levels = 0, [string]$include = '') try { & $newContext $config $profileName $levels $include | Out-Null; '' } catch { $_.Exception.Message } }
    $indexQueries = { @($global:stub.reads | Where-Object { $_ -like 'Get-ADUser -Filter DirectReports*' }).Count }
    $schemaLookups = { @($global:stub.reads | Where-Object { $_ -like 'Get-ADObject -LDAPFilter (lDAPDisplayName=*' }).Count }
}

AfterAll {
    Remove-Module ActiveDirectory -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name stub -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Get-ADReportContext' {
    BeforeEach {
        # A fresh copy per test: some change it
        $config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'reports', 'attributes'
        $headerOf = { param($keys) @($keys | ForEach-Object { $config['attributes'].attributes.$_.header }) }
    }

    Context 'manager levels' {
        It 'no -managerLevels leaves a profile exactly as listed (hr: Manager only), with no extra columns' {
            $plain = & $newContext $config 'hr'
            ($plain.columns.header -join '|') | Should -Be ((& $headerOf $config['reports'].profiles.hr.columns) -join '|')
        }

        It '-managerLevels 4 puts Manager, Upper Manager, Manager 3, Manager 4 where Manager was, with one index query' {
            $plainCount = @((& $newContext $config 'hr').columns).Count
            $four = & $newContext $config 'hr' 4
            $headers = @($four.columns.header)
            $at = [array]::IndexOf($headers, 'Manager')
            $at | Should -BeGreaterThan 0
            ($headers[$at..($at + 3)] -join '|') | Should -Be 'Manager|Upper Manager|Manager 3|Manager 4'
            $headers.Count | Should -Be ($plainCount + 3)
            & $indexQueries | Should -Be 1
        }

        It '-managerLevels 1 drops Upper Manager from a profile that has it; In Org Chart stays' {
            $one = & $newContext $config 'diagnostic-it' 1
            $one.columns.header | Should -Contain 'Manager'
            $one.columns.header | Should -Not -Contain 'Upper Manager'
            @($one.columns | Where-Object { $_.source -eq 'calc:inOrgChart' }) | Should -HaveCount 1
        }

        It 'a profile with no manager column gets the levels at the end' {
            $phone = & $newContext $config 'phonebook' 2
            (@($phone.columns.header)[-2..-1] -join '|') | Should -Be 'Manager|Upper Manager'
            $phone.needsManagerIndex | Should -BeTrue
        }

        It 'more than maxManagerLevels (10) is refused, naming the setting, before the index query' {
            $capError = & $contextError $config 'hr' 11
            $capError | Should -Match 'at most 10 manager levels'
            $capError | Should -Match 'maxManagerLevels'
            & $indexQueries | Should -Be 0
        }

        It 'the cap lives only in reports.json: without maxManagerLevels, asking for levels stops and names it; a run without levels is unaffected' {
            $config['reports'].defaults.PSObject.Properties.Remove('maxManagerLevels')
            & $contextError $config 'hr' 2 | Should -Match 'no defaults.maxManagerLevels'
            (& $newContext $config 'hr').columns.header | Should -Contain 'Manager'
        }

        It "a profile's managerLevels is used, and -managerLevels overrides it" {
            $config['reports'].profiles.hr | Add-Member -NotePropertyName 'managerLevels' -NotePropertyValue 3
            (& $newContext $config 'hr').columns.header | Should -Contain 'Manager 3'
            $overridden = & $newContext $config 'hr' 2
            $overridden.columns.header | Should -Not -Contain 'Manager 3'
            $overridden.columns.header | Should -Contain 'Upper Manager'
        }
    }

    Context '-includeAttributes' {
        It 'alone, the custom profile holds just the items: library keys keep their header, raw attributes are read as AD names them' {
            $custom = & $newContext $config 'custom' 0 'employee, username, IPPHONE(Extension), proxyAddresses'
            ($custom.columns.header -join '|') | Should -Be 'Employee|Username|Extension|proxyAddresses'
            @($custom.columns)[2].source | Should -Be 'ipPhone'
            $custom.adProperties | Should -Contain 'ipPhone'
            $custom.adProperties | Should -Contain 'proxyAddresses'
            $custom.fileName | Should -Be '{site} Custom Report.xlsx'
            # Only the two raw attributes are looked up in the schema
            & $schemaLookups | Should -Be 2
        }

        It 'a multi-value attribute is marked to be joined; a single-value one is not' {
            $columns = @((& $newContext $config 'custom' 0 'employee, username, ipPhone, proxyAddresses').columns)
            $columns[3].join | Should -BeTrue
            $columns[2].join | Should -BeFalse
            $columns[0].join | Should -BeFalse
        }

        It "with -p hr the items follow hr's columns, and the file becomes '... - Custom' so HR's read-only file is never overwritten" {
            $plain = & $newContext $config 'hr'
            $withHr = & $newContext $config 'hr' 0 'ipPhone(Extension)'
            @($withHr.columns.header)[-1] | Should -Be 'Extension'
            @($withHr.columns).Count | Should -Be (@($plain.columns).Count + 1)
            $withHr.fileName | Should -Be '{site} Org Chart Report - Custom.xlsx'
            $plain.fileName | Should -Be '{site} Org Chart Report.xlsx'
        }

        It 'a header in brackets renames a library column too, and may hold a comma' {
            $renamed = & $newContext $config 'custom' 0 'employee(Last, First), whenCreated(Created)'
            ($renamed.columns.header -join '|') | Should -Be 'Last, First|Created'
            @($renamed.columns)[0].source | Should -Be 'displayName'
        }

        It 'unknown names are listed together; binary attributes, unreadable items, duplicate headers and an empty custom report are refused' {
            & $contextError $config 'custom' 0 'ipPhoen, ipPhone, bogus' | Should -Match 'not a key in attributes.json or an attribute in AD: ipPhoen, bogus\.'
            & $contextError $config 'custom' 0 'thumbnailPhoto' | Should -Match "'thumbnailPhoto' holds binary data"
            & $contextError $config 'custom' 0 'ipPhone(Ext' | Should -Match "can't read 'ipPhone\(Ext'"
            & $contextError $config 'hr' 0 'employee' | Should -Match "share the header 'Employee'"
            & $contextError $config 'custom' | Should -Match 'has no columns'
        }

        It 'with -m: an included manager column is where the levels go' {
            ((& $newContext $config 'custom' 3 'employee, manager').columns.header -join '|') | Should -Be 'Employee|Manager|Upper Manager|Manager 3'
        }

        It "a file-time attribute (pwdLastSet) is a date column in reports.json's dateTimeFormat" {
            $fileTimes = & $newContext $config 'custom' 0 'employee, pwdLastSet(Password Set)'
            @($fileTimes.columns)[1].isDate | Should -BeTrue
            @($fileTimes.columns)[1].format | Should -Be $config['reports'].defaults.dateTimeFormat
        }

        It "-includeAttributes company is AD's company attribute (header Company Name); companyCode is the code (header Company)" {
            $columns = @((& $newContext $config 'custom' 0 'company, companyCode').columns)
            $columns[0].source | Should -Be 'company'
            $columns[0].header | Should -Be 'Company Name'
            $columns[1].source | Should -Be 'calc:companyCode'
            $columns[1].header | Should -Be 'Company'
        }
    }

    Context 'Sorting, dates and Excel options' {
        It 'sortBy takes a key or a header; both become the header rows are sorted on; a name that is neither passes through' {
            $config['reports'].profiles.audit.sortBy = @('department', 'Employee', 'nowhere')
            ((& $newContext $config 'audit').sortBy -join '|') | Should -Be 'Department|Employee|nowhere'
        }

        It "a report date's format comes from its entry (report.dateFormat)" {
            $config['attributes'].attributes.hired.report.dateFormat = 'MM/dd/yyyy'
            @((& $newContext $config 'hr').columns | Where-Object { $_.key -eq 'hired' })[0].format | Should -Be 'MM/dd/yyyy'
        }

        It "a profile's excel block merges over the defaults: the phonebook bolds Last Name (its first column), header 15, data 12; other profiles bold nothing and keep the default data size" {
            $phone = & $newContext $config 'phonebook'
            $hr = & $newContext $config 'hr'
            @($phone.excelOptions.boldColumns) | Should -Contain 'lastName'
            $phone.columns[0].key | Should -Be 'lastName'
            $phone.excelOptions.headerBold | Should -BeTrue
            $phone.excelOptions.headerFontSize | Should -Be 15
            $phone.excelOptions.fontSize | Should -Be 12
            $hr.excelOptions.boldColumns | Should -BeNullOrEmpty
            $hr.excelOptions.fontSize | Should -BeNullOrEmpty
        }

        It 'a list sortBy sorts by each in turn: the phonebook by Department, Company, Last Name' {
            ((& $newContext $config 'phonebook').sortBy -join '>') | Should -Be 'Department>Company>Last Name'
        }
    }

    Context 'Search scopes' {
        It "profiles: exclude picks the skipped scopes ([]: none; ['service']: service only; none set: every scope, HR's report); the phonebook's include adds and keeps the shared contacts" {
            $config['reports'].profiles.it | Add-Member -NotePropertyName exclude -NotePropertyValue @() -Force
            $config['reports'].profiles.audit | Add-Member -NotePropertyName exclude -NotePropertyValue @('service') -Force
            $it = & $newContext $config 'it'
            $audit = & $newContext $config 'audit'
            $hr = & $newContext $config 'hr'
            $phone = & $newContext $config 'phonebook'
            $it.scopes['HQ'].skip.names | Should -HaveCount 0
            $it.scopes['HQ'].skip.userRegex | Should -BeNullOrEmpty
            ($it.sites['HQ'].searchOU -join '|') | Should -Be $hqUsers
            ($audit.scopes['HQ'].skip.names -join ',') | Should -Be 'service'
            'kmoss' | Should -Not -Match $audit.scopes['HQ'].skip.userRegex
            @($hr.scopes['HQ'].skip.names) | Should -Contain 'contractors'
            'kmoss' | Should -Match $hr.scopes['HQ'].skip.userRegex
            ($phone.sites['HQ'].searchOU -join '|') | Should -Be "$hqUsers|$contactsOU"
            @($phone.scopes['HQ'].skip.names) | Should -Not -Contain 'sharedContacts'
            "CN=Desk,$contactsOU" | Should -Match $phone.scopes['HQ'].keep.ouRegex
        }

        It "profiles: only searches just the scope's OUs (terminated), plus the normal search when it has a username pattern (service); only with include stops" {
            $scopeProfile = [PSCustomObject]@{ description = 'scope test'; fileName = 'scope.xlsx'; objectTypes = @('user'); sortBy = 'username'; columns = @('username'); only = @('terminated') }
            $config['reports'].profiles | Add-Member -NotePropertyName scopetest -NotePropertyValue $scopeProfile
            $terminated = & $newContext $config 'scopetest'
            ($terminated.sites['HQ'].searchOU -join '|') | Should -Be $terminatedOU
            $terminated.scopes['HQ'].onlyKept | Should -BeTrue
            @($terminated.scopes['HQ'].skip.names) | Should -Not -Contain 'terminated'
            $scopeProfile.only = @('service')
            $service = & $newContext $config 'scopetest'
            @($service.sites['HQ'].searchOU) | Should -Contain $hqUsers
            @($service.sites['HQ'].searchOU) | Should -Contain "OU=svc,OU=IT,OU=users,OU=hq,$base"
            $scopeProfile | Add-Member -NotePropertyName include -NotePropertyValue @('sharedContacts')
            & $contextError $config 'scopetest' | Should -Match 'both only and include'
        }

        It 'IT all-accounts: objectTypes and exclude [] from the profile; Created and Password Set are date columns, read from AD as whenCreated' {
            $itAll = & $newContext $config 'itaccounts'
            ($itAll.objectTypes -join ',') | Should -Be 'user'
            $itAll.scopes['HQ'].skip.names | Should -HaveCount 0
            ($itAll.columns.header -join '|') | Should -Be ((& $headerOf $config['reports'].profiles.itaccounts.columns) -join '|')
            @($itAll.columns | Where-Object { $_.key -eq 'created' })[0].isDate | Should -BeTrue
            @($itAll.columns | Where-Object { $_.key -eq 'passwordLastSet' })[0].isDate | Should -BeTrue
            $itAll.adProperties | Should -Contain 'whenCreated'
        }
    }
}
