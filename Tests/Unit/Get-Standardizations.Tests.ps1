# Get-Standardizations (ITAT.ActiveDirectory.Core): employeeStandardizations.json loaded and checked; Resolve-Standardization reads it
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
    $standardsFile = Join-Path $sandbox 'Configurations/ActiveDirectory/employeeStandardizations.json'
    $standardsText = Get-Content -LiteralPath $standardsFile -Raw -Encoding UTF8
    # Loads employeeStandardizations.json as edited by $change, then puts the file back
    $loadEdited = {
        param([scriptblock]$change, [switch]$ignoreStandards)
        $edited = $standardsText | ConvertFrom-Json
        & $change $edited
        $edited | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $standardsFile -Encoding UTF8
        try { Get-Standardizations -config (Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'employeeStandardizations') -ignoreStandards:$ignoreStandards } finally { Set-Content -LiteralPath $standardsFile -Encoding UTF8 -Value $standardsText -NoNewline }
    }
    $standards = Get-Standardizations -config (Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'employeeStandardizations')
    # The sandbox's environment.json with the switch set to $switch ($null: the key removed), and the standards file or none
    $configWith = {
        param($switch, [switch]$noFile)
        $config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'employeeStandardizations'
        if ($null -eq $switch) { $config['environment'].PSObject.Properties.Remove('employeeStandardizations') } else { $config['environment'].employeeStandardizations = $switch }
        if ($noFile) { $config.Remove('employeeStandardizations') }
        $config
    }
    $resolve = { param($kind, $site, $value) Resolve-Standardization -standards $standards -kind $kind -site $site -value $value }
}

Describe 'Get-Standardizations' {
    It 'the site''s titles and departments load, with onUnknown and the placement settings' {
        $standards.sites['HQ']['title'].descriptionFor.Count | Should -Be 6
        $standards.sites['HQ']['department'].ouFor.Count | Should -Be 6
        $standards.onUnknown | Should -Be 'hold'
        $standards.placement.contactOU | Should -Be ''
        $standards.placement.placeNewAccounts | Should -BeTrue
        $standards.placement.exclude -join ',' | Should -Be 'service,admin,test,ras,terminated'
    }

    It 'a listed title, an alias (any case and spacing), an unknown, ignored and unchecked titles are told apart' {
        $standard = & $resolve 'title' 'HQ' 'Technician, Lubrication'
        $standard.status | Should -Be 'standard'
        $standard.detail | Should -Be 'Lubricate the assigned equipment'
        $alias = & $resolve 'title' 'HQ' ' lube   TECH '
        $alias.status | Should -Be 'alias'
        $alias.value | Should -Be 'Technician, Lubrication'
        $alias.detail | Should -Be $standard.detail
        (& $resolve 'title' 'HQ' 'Wizard').status | Should -Be 'unknown'
        (& $resolve 'title' 'HQ' 'Service Account, Test1').status | Should -Be 'ignored'
        (& $resolve 'title' 'HQ' 'Trainee, Operator').status | Should -Be 'ignored'
        (& $resolve 'title' 'BR' 'Wizard').status | Should -Be 'unchecked' -Because 'BR has no lists'
        (& $resolve 'title' '' 'Wizard').status | Should -Be 'unchecked'
    }

    It 'a department alias finds its department, with its OU' {
        $department = & $resolve 'department' 'HQ' 'it services'
        $department.status | Should -Be 'alias'
        $department.value | Should -Be 'Information Technology'
        $department.detail | Should -Be 'OU=it'
    }

    It 'a broken employeeStandardizations.json stops with every problem listed' {
        $brokenError = try {
            & $loadEdited {
                param($f)
                $f.settings.onUnknown = 'maybe'
                $f.settings.ignoreTitles = @('[unclosed')
                $f.sites.HQ.titles.Electrician.description = ' '
                $f.sites.HQ.titles.'Shift Leader'.aliases = @('Lube Tech')
            } | Out-Null
            ''
        } catch { $_.Exception.Message }
        $brokenError | Should -Match "onUnknown is 'maybe'"
        $brokenError | Should -Match "'\[unclosed' isn't a valid regular expression"
        $brokenError | Should -Match "HQ title 'Electrician' has no description"
        $brokenError | Should -Match "HQ uses 'Lube Tech' for both"
    }

    It 'switched on with no employeeStandardizations.json, the run stops and says how to proceed' {
        { Get-Standardizations -config (& $configWith $true -noFile) } | Should -Throw '*Employee standardizations are on (employeeStandardizations in environment.json), but no employeeStandardizations.json was found. Turn them off to proceed.*'
    }

    It 'switched off, or the key missing, the file is not read: no lists, no placement, no patterns, a broken file passes' {
        $config = & $configWith $false
        $config['employeeStandardizations'].settings.onUnknown = 'maybe'
        $config['employeeStandardizations'].sites.HQ.titles.Electrician.description = ' '
        $off = Get-Standardizations -config $config
        $off.enabled | Should -BeFalse
        $off.sites.Count | Should -Be 0
        $off.placement.placeNewAccounts | Should -BeFalse
        $off.placement.placeUpdatedAccounts | Should -BeFalse
        @($off.ignoreTitles) | Should -HaveCount 0
        @($off.protectedDescriptions) | Should -HaveCount 0
        (Resolve-Standardization -standards $off -kind 'title' -site 'HQ' -value 'Wizard').status | Should -Be 'unchecked'
        $missingKey = Get-Standardizations -config (& $configWith $null)
        $missingKey.enabled | Should -BeFalse -Because 'a missing switch is off'
        $missingKey.sites.Count | Should -Be 0
        (Get-Standardizations -config (& $configWith $false -noFile)).enabled | Should -BeFalse -Because 'off with no file is fine'
    }

    It '-ignoreStandards gives no site lists and no placement, and a broken list isn''t checked; the patterns still load' {
        $switched = & $loadEdited {
            param($f)
            $f.sites.HQ.titles.Electrician.description = ' '
        } -ignoreStandards
        $switched.enabled | Should -BeFalse
        $switched.sites.Count | Should -Be 0
        $switched.placement.placeNewAccounts | Should -BeFalse
        $switched.placement.placeUpdatedAccounts | Should -BeFalse
        @($switched.ignoreTitles) | Should -HaveCount 3
        @($switched.protectedDescriptions) | Should -HaveCount 7
    }

    It 'settings.enabled is no longer read; the switch in environment.json alone turns them on' {
        $standards.enabled | Should -BeTrue
        $legacy = & $loadEdited { param($f) $f.settings | Add-Member -NotePropertyName 'enabled' -NotePropertyValue $false }
        $legacy.enabled | Should -BeTrue
        $legacy.sites['HQ'] | Should -Not -BeNullOrEmpty
    }

    It 'placement holds no record path (each script reads its own from toolkit.json)' {
        $standards.placement.PSObject.Properties['runRecord'] | Should -BeNullOrEmpty
    }
}
