# Get-ADReportRow (ITAT.ActiveDirectory.Core, private): one AD object turned into a report row: the manager chain,
# joined and file-time attributes. On the made-up configs and the stub AD
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '../Stubs/ActiveDirectory/ActiveDirectory.psd1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    # One copy of each module: InModuleScope refuses to pick between an earlier test file's copy and this one
    Remove-Module ITAT.ActiveDirectory.Core, ITAT.Global.Core -ErrorAction SilentlyContinue
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force

    $hq01 = 'OU=HQ01,OU=users,OU=hq,OU=Example,DC=example,DC=test'
    $dnOf = { param([string]$name) "CN=$($name -replace ',', '\,'),$hq01" }
    # The managers the index finds (each manages someone). Chief, Carla is the made-up top-level manager and isn't in
    # the branch; Vice, Val reaches her through an override (environment.json's managerOverrides), not AD
    $manager = { param([string]$name, [string]$managerDN) New-StubADObject -class user -name $name -username ($name -replace '\W', '').ToLower() -ou $hq01 -properties @{ manager = $managerDN } }
    $global:stub = @{ objects = @(
            (& $manager 'Vice, Val' '')
            (& $manager 'Boss, Big' (& $dnOf 'Vice, Val'))
            (& $manager 'Lead, Line' (& $dnOf 'Boss, Big'))
            (& $manager 'Super, Visor' (& $dnOf 'Lead, Line'))
            (& $manager 'Loop, Ann' (& $dnOf 'Loop, Bob'))
            (& $manager 'Loop, Bob' (& $dnOf 'Loop, Ann'))
            (& $manager 'Edge, Ed' 'CN=Far\, Away,OU=Other,DC=elsewhere')
            (& $manager 'Edgy, Eve' (& $dnOf 'Edge, Ed'))
            (& $manager 'Worker, Wes' (& $dnOf 'Super, Visor'))
            # A disabled manager three levels up (Gone), a hidden one (Hidden), and one with no manager who
            # isn't the top (Orphan)
            # Built directly: 5.1 has no .ForEach() on a single PSCustomObject
            New-StubADObject -class user -name 'Gone, Gus' -username 'gonegus' -ou $hq01 -properties @{ manager = (& $dnOf 'Vice, Val'); Enabled = $false }
            (& $manager 'Mid, Mo' (& $dnOf 'Gone, Gus'))
            (& $manager 'Low, Lu' (& $dnOf 'Mid, Mo'))
            New-StubADObject -class user -name 'Hidden, Hal' -username 'hiddenhal' -ou $hq01 -properties @{ manager = (& $dnOf 'Vice, Val'); msExchHideFromAddressLists = $true }
            (& $manager 'Under, Hal' (& $dnOf 'Hidden, Hal'))
            (& $manager 'Orphan, Oz' '')
            # The index only holds people with direct reports, as AD's does
            (& $manager 'Ray, Low' (& $dnOf 'Low, Lu'))
            (& $manager 'Ray, Under' (& $dnOf 'Under, Hal'))
            (& $manager 'Ray, Orphan' (& $dnOf 'Orphan, Oz'))
        ) }

    $newContext = {
        param($config, [string]$profileName, [int]$levels = 0, [string]$include = '')
        $global:stub.reads = @()
        $passOn = @{ config = $config; reportProfile = $profileName; sites = @('HQ'); managerLevels = $levels }
        if ($include) { $passOn.includeAttributes = $include }
        Get-ADReportContext @passOn
    }
    # A row for someone named, reporting to the manager given (a DN)
    $getRow = {
        param($context, [string]$name, [string]$managerDN)
        $object = [PSCustomObject]@{ DisplayName = $name; Manager = $managerDN; Enabled = $true; objectClass = 'user'; SamAccountName = 'x'
            DistinguishedName = (& $dnOf $name); msExchHideFromAddressLists = $false; Company = ''; title = ''; department = '' }
        InModuleScope ITAT.ActiveDirectory.Core -Parameters @{ object = $object; context = $context } { Get-ADReportRow -adObject $object -context $context -objectType 'user' }
    }
    $rowOf = { param($context, $object) InModuleScope ITAT.ActiveDirectory.Core -Parameters @{ object = $object; context = $context } { Get-ADReportRow -adObject $object -context $context -objectType 'user' } }
}

AfterAll {
    Remove-Module ActiveDirectory -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name stub -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Get-ADReportRow' {
    BeforeEach {
        $config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'reports', 'attributes'
        $config['environment'].managerOverrides | Add-Member -NotePropertyName 'Vice, Val' -NotePropertyValue ([PSCustomObject]@{ manager = 'Chief, Carla' })
    }

    Context 'the manager chain' {
        BeforeEach {
            $seven = & $newContext $config 'diagnostic-it' 7
        }

        It "the chain walks the index, then an override (Vice -> Chief), and stops at the top-level manager; the rest show managerChainEnd ('<--')" {
            $row = & $getRow $seven 'Worker, Wes' (& $dnOf 'Super, Visor')
            $row.Manager | Should -Be 'Super, Visor'
            $row.'Upper Manager' | Should -Be 'Lead, Line'
            $row.'Manager 3' | Should -Be 'Boss, Big'
            $row.'Manager 4' | Should -Be 'Vice, Val'
            $row.'Manager 5' | Should -Be 'Chief, Carla'
            $row.'Manager 6' | Should -Be '<--'
            $row.'Manager 7' | Should -Be '<--'
        }

        It 'a loop (Ann manages Bob, Bob manages Ann) stops instead of repeating' {
            $row = & $getRow $seven 'Looped, Lou' (& $dnOf 'Loop, Ann')
            $row.Manager | Should -Be 'Loop, Ann'
            $row.'Upper Manager' | Should -Be 'Loop, Bob'
            $row.'Manager 3' | Should -Be '<--'
        }

        It 'a chain that leaves the managed branch ends there (filled the same way), with no extra AD query' {
            $row = & $getRow $seven 'Edgy, Eve' (& $dnOf 'Edge, Ed')
            $row.'Upper Manager' | Should -Be 'Far, Away'
            $row.'Manager 3' | Should -Be '<--'
            @($global:stub.reads | Where-Object { $_ -like 'Get-ADUser*' }) | Should -HaveCount 1
        }

        It "the top-level manager's own reports: Upper Manager stays the top (as today), Manager 3 is the chain end" {
            $row = & $getRow $seven 'Direct, Dee' 'CN=Chief\, Carla,OU=Board,DC=elsewhere'
            $row.Manager | Should -Be 'Chief, Carla'
            $row.'Upper Manager' | Should -Be 'Chief, Carla'
            $row.'Manager 3' | Should -Be '<--'
        }

        It 'Manager, Upper Manager and In Org Chart come out the same with or without extra levels' {
            $two = & $newContext $config 'diagnostic-it'
            $chiefDN = 'CN=Chief\, Carla,OU=Board,DC=elsewhere'
            foreach ($case in @(@('Worker, Wes', (& $dnOf 'Super, Visor')), @('Looped, Lou', (& $dnOf 'Loop, Ann')), @('Edgy, Eve', (& $dnOf 'Edge, Ed')), @('Direct, Dee', $chiefDN), @('Boss, Big', (& $dnOf 'Vice, Val')))) {
                $before = & $getRow $two $case[0] $case[1]
                $after = & $getRow $seven $case[0] $case[1]
                $after.Manager | Should -Be $before.Manager
                $after.'Upper Manager' | Should -Be $before.'Upper Manager'
                $before.'In Org Chart' | Should -Not -BeNullOrEmpty
                $after.'In Org Chart' | Should -Be $before.'In Org Chart'
            }
        }

        It 'no Upper Manager means no walk and no fill: Manager 3 and up stay empty' {
            $row = & $getRow $seven 'Lonely, Lee' 'CN=Contact\, Only,OU=contacts,DC=elsewhere'
            $row.Manager | Should -Be 'Contact, Only'
            $row.'Upper Manager' | Should -BeNullOrEmpty
            $row.'Manager 3' | Should -BeNullOrEmpty
        }
    }

    It "managerChainEnd 'repeat' fills with the last manager, 'blank' leaves it empty, other text is shown as written, and a profile can set its own" {
        $chainEnds = @{}
        foreach ($setting in @('repeat', 'blank', 'No higher manager')) {
            $config['reports'].defaults.managerChainEnd = $setting
            $chainEnds[$setting] = & $getRow (& $newContext $config 'diagnostic-it' 6) 'Worker, Wes' (& $dnOf 'Super, Visor')
        }
        $config['reports'].profiles.hr | Add-Member -NotePropertyName 'managerChainEnd' -NotePropertyValue 'top'
        $profileEnd = & $getRow (& $newContext $config 'hr' 6) 'Worker, Wes' (& $dnOf 'Super, Visor')
        $chainEnds['repeat'].'Manager 6' | Should -Be 'Chief, Carla'
        $chainEnds['repeat'].'Manager 5' | Should -Be 'Chief, Carla'
        $chainEnds['blank'].'Manager 6' | Should -BeNullOrEmpty
        $chainEnds['No higher manager'].'Manager 6' | Should -Be 'No higher manager'
        $profileEnd.'Manager 6' | Should -Be 'top'
    }

    Context '-includeAttributes values' {
        It "a row joins a multi-value attribute with '; '" {
            $custom = & $newContext $config 'custom' 0 'employee, username, ipPhone(Extension), proxyAddresses'
            $row = & $rowOf $custom ([PSCustomObject]@{ DisplayName = 'Doe, Jo'; SamAccountName = 'jdoe'; ipPhone = '1234'; proxyAddresses = @('SMTP:a@x', 'smtp:b@x'); objectClass = 'user' })
            $row.proxyAddresses | Should -Be 'SMTP:a@x; smtp:b@x'
            $row.Extension | Should -Be '1234'
            $row.Username | Should -Be 'jdoe'
        }

        It 'file-time attributes (large integers like pwdLastSet) become dates; 0 and the largest value (never) are blank (pwdLastSet showed 1.3E+17)' {
            $fileTimes = & $newContext $config 'custom' 0 'employee, pwdLastSet(Password Set), accountExpires(Expires)'
            $setOn = [datetime]'2026-10-15 08:30'
            $timeRow = & $rowOf $fileTimes ([PSCustomObject]@{ DisplayName = 'Doe, Jo'; pwdLastSet = [long]$setOn.ToFileTime(); accountExpires = [long]::MaxValue; objectClass = 'user' })
            $zeroRow = & $rowOf $fileTimes ([PSCustomObject]@{ DisplayName = 'Doe, Jo'; pwdLastSet = [long]0; accountExpires = [long]0; objectClass = 'user' })
            $timeRow.'Password Set' | Should -BeOfType [datetime]
            $timeRow.'Password Set' | Should -Be $setOn
            $timeRow.Expires | Should -BeNullOrEmpty
            $zeroRow.'Password Set' | Should -BeNullOrEmpty
        }
    }

    Context 'a number column (attributes.json report.number)' {
        BeforeEach {
            $idRow = { param($context, $id) & $rowOf $context ([PSCustomObject]@{ DisplayName = 'Doe, Jo'; employeeID = $id; objectClass = 'user' }) }
        }

        It 'a plain whole number is written as a number; leading zeros, other text and over 15 digits stay text, as written' {
            # -Force: the example attributes.json already makes Employee ID a number column
            $config['attributes'].attributes.employeeId.report | Add-Member -NotePropertyName number -NotePropertyValue $true -Force
            $numbers = & $newContext $config 'custom' 0 'employee, employeeId'
            (& $idRow $numbers '12345').'Employee ID' | Should -BeOfType [long]
            (& $idRow $numbers '12345').'Employee ID' | Should -Be 12345
            (& $idRow $numbers '0').'Employee ID' | Should -BeOfType [long]
            foreach ($asText in '00123', 'A12', '1 234', '12.5', '-5', '1234567890123456') {
                (& $idRow $numbers $asText).'Employee ID' | Should -BeOfType [string] -Because $asText
                (& $idRow $numbers $asText).'Employee ID' | Should -Be $asText
            }
            (& $idRow $numbers $null).'Employee ID' | Should -BeNullOrEmpty
        }

        It 'a sort on a number column is by value (9 before 10), as Export-ADReport sorts its rows' {
            $config['attributes'].attributes.employeeId.report | Add-Member -NotePropertyName number -NotePropertyValue $true -Force
            $numbers = & $newContext $config 'custom' 0 'employee, employeeId'
            $sorted = @('10', '9', '100') | ForEach-Object { & $idRow $numbers $_ } | Sort-Object -Property 'Employee ID'
            @($sorted.'Employee ID') | Should -Be @(9, 10, 100)
        }

        It 'without report.number the column stays text, as before' {
            $config['attributes'].attributes.employeeId.report.PSObject.Properties.Remove('number')
            $text = & $newContext $config 'custom' 0 'employee, employeeId'
            (& $idRow $text '12345').'Employee ID' | Should -BeOfType [string]
        }
    }

    It 'the Object GUID column holds the GUID as text, the form Update-ADEmployee reads back' {
        $context = & $newContext $config 'diagnostic-it'
        $guid = [guid]::NewGuid()
        $object = [PSCustomObject]@{ DisplayName = 'Worker, Wes'; Manager = (& $dnOf 'Super, Visor'); Enabled = $true; objectClass = 'user'; SamAccountName = 'x'; ObjectGUID = $guid
            DistinguishedName = (& $dnOf 'Worker, Wes'); msExchHideFromAddressLists = $false; Company = ''; title = ''; department = '' }
        $row = & $rowOf $context $object
        $row.'Object GUID' | Should -BeOfType [string]
        $row.'Object GUID' | Should -Be $guid.ToString()
    }
}

Describe 'Get-ADReportRow: In Org Chart' {
    BeforeEach {
        $config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'reports', 'attributes'
        $config['environment'].managerOverrides | Add-Member -NotePropertyName 'Vice, Val' -NotePropertyValue ([PSCustomObject]@{ manager = 'Chief, Carla' })
        $inChart = { param($context, [string]$name, [string]$managerDN) (& $getRow $context $name $managerDN).'In Org Chart' }
    }

    It 'a whole chain up to the top-level manager, through an override, is in the chart' {
        & $inChart (& $newContext $config 'diagnostic-it') 'Worker, Wes' (& $dnOf 'Super, Visor') | Should -BeTrue
    }

    It 'a disabled manager three levels up takes everyone below them out (only two levels were checked)' {
        $context = & $newContext $config 'diagnostic-it'
        & $inChart $context 'Row, Ray' (& $dnOf 'Low, Lu') | Should -BeFalse
        & $inChart $context 'Mid, Mo' (& $dnOf 'Gone, Gus') | Should -BeFalse
    }

    It "a manager hidden from the address list takes everyone below them out" {
        $context = & $newContext $config 'diagnostic-it'
        & $inChart $context 'Row, Ray' (& $dnOf 'Hidden, Hal') | Should -BeFalse
        & $inChart $context 'Row, Ray' (& $dnOf 'Under, Hal') | Should -BeFalse
    }

    It 'no manager at all is out; the top-level manager with no manager is in' {
        $context = & $newContext $config 'diagnostic-it'
        & $inChart $context 'Nobody, Nell' '' | Should -BeFalse
        $config['environment'].managerOverrides.PSObject.Properties.Remove('Chief, Carla')
        & $inChart (& $newContext $config 'diagnostic-it') 'Chief, Carla' '' | Should -BeTrue
    }

    It "a manager with no manager of their own who isn't the top, and a loop, are out" {
        $context = & $newContext $config 'diagnostic-it'
        & $inChart $context 'Row, Ray' (& $dnOf 'Orphan, Oz') | Should -BeFalse
        & $inChart $context 'Looped, Lou' (& $dnOf 'Loop, Ann') | Should -BeFalse
    }

    It 'a manager the report cannot see (another domain, or outside baseOU): assumeOutsideManagersEnabled decides' {
        $outsideBase = 'CN=Far\, Away,OU=Other,DC=example,DC=test'
        & $inChart (& $newContext $config 'diagnostic-it') 'Edgy, Eve' (& $dnOf 'Edge, Ed') | Should -BeTrue
        & $inChart (& $newContext $config 'diagnostic-it') 'Row, Ray' $outsideBase | Should -BeTrue
        $config['environment'].reportRules.assumeOutsideManagersEnabled = $false
        & $inChart (& $newContext $config 'diagnostic-it') 'Edgy, Eve' (& $dnOf 'Edge, Ed') | Should -BeFalse
        & $inChart (& $newContext $config 'diagnostic-it') 'Row, Ray' $outsideBase | Should -BeFalse
    }

    It 'without assumeOutsideManagersEnabled a manager the report cannot see breaks the chain' {
        $config['environment'].reportRules.PSObject.Properties.Remove('assumeOutsideManagersEnabled')
        & $inChart (& $newContext $config 'diagnostic-it') 'Edgy, Eve' (& $dnOf 'Edge, Ed') | Should -BeFalse
    }

    It "an override naming someone with no override of their own is a manager the report can't see" {
        $config['environment'].managerOverrides | Add-Member -NotePropertyName 'Row, Ray' -NotePropertyValue ([PSCustomObject]@{ manager = 'Ghost, Gil' })
        & $inChart (& $newContext $config 'diagnostic-it') 'Row, Ray' '' | Should -BeTrue
        $config['environment'].reportRules.assumeOutsideManagersEnabled = $false
        & $inChart (& $newContext $config 'diagnostic-it') 'Row, Ray' '' | Should -BeFalse
    }

    It "the row's own disabled or hidden account is out, whatever the chain" {
        $context = & $newContext $config 'diagnostic-it'
        $row = [PSCustomObject]@{ DisplayName = 'Off, Olly'; Manager = (& $dnOf 'Super, Visor'); Enabled = $false; objectClass = 'user'; SamAccountName = 'x'
            DistinguishedName = (& $dnOf 'Off, Olly'); msExchHideFromAddressLists = $false; Company = ''; title = ''; department = '' }
        (& $rowOf $context $row).'In Org Chart' | Should -BeFalse
        $row.Enabled = $true
        $row.msExchHideFromAddressLists = $true
        (& $rowOf $context $row).'In Org Chart' | Should -BeFalse
    }
}
