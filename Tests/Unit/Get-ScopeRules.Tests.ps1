# Get-ScopeRules (ITAT.ActiveDirectory.Core): search scopes from environment.json
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
    $config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment'
    $base = $config['environment'].baseOU
    $allRules = Get-ScopeRules -config $config -site 'HQ'
}

Describe 'Get-ScopeRules' {
    It 'every scope by default: a site''s contractor, a global pattern and a scope''s OU all match; patterns are anchored' {
        'kmoss' | Should -Match $allRules.userRegex
        'hq-svc-x' | Should -Match $allRules.userRegex
        'skmoss' | Should -Not -Match $allRules.userRegex
        "CN=Gone,OU=terminated,OU=IT,OU=users,OU=hq,$base" | Should -Match $allRules.ouRegex
    }

    It 'the Sync scopes leave contractors out; an empty list matches nobody' {
        $syncRules = Get-ScopeRules -config $config -site 'HQ' -names 'service', 'admin', 'test', 'ras', 'terminated'
        'kmoss' | Should -Not -Match $syncRules.userRegex
        'adm-joe' | Should -Match $syncRules.userRegex
        'hq-ras-vendor' | Should -Match $syncRules.userRegex
        $noRules = Get-ScopeRules -config $config -site 'HQ' -names @()
        $noRules.userRegex | Should -BeNullOrEmpty
        $noRules.ouRegex | Should -BeNullOrEmpty
    }

    It 'a misspelt scope stops, listing the scopes there are; so does an unknown site' {
        { Get-ScopeRules -config $config -site 'HQ' -names 'servce' } | Should -Throw "*no search scope named 'servce'*contractors*"
        { Get-ScopeRules -config $config -site 'ZZ' } | Should -Throw "*Site 'ZZ' is not defined*"
    }

    It 'a raw OU counts only at its own site' {
        $raw = 'OU=vra,OU=IT,OU=users,OU=branch'
        (Get-ScopeRules -config $config -site 'HQ' -names $raw).ouRegex | Should -BeNullOrEmpty
        $atBranch = Get-ScopeRules -config $config -site 'BR' -names $raw
        $atBranch.searchOUs | Should -Be "$raw,$base"
        "CN=v,$raw,$base" | Should -Match $atBranch.ouRegex
    }

    It 'the normal search is the site''s searchOU: one OU, or several (users and contacts)' {
        $allRules.normalSearch | Should -Be "OU=users,OU=hq,$base"
        (Get-ScopeRules -config $config -site 'BR' -names @()).normalSearch -join '|' | Should -Be "OU=users,OU=branch,$base|OU=contacts,OU=branch,$base"
    }

    It 'an invalid user pattern stops, naming the pattern' {
        $broken = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment'
        $broken['environment'].searchScopes | Add-Member -NotePropertyName 'broken' -NotePropertyValue ([PSCustomObject]@{ users = @('adm(') })
        { Get-ScopeRules -config $broken -site 'HQ' -names 'broken' } | Should -Throw "*user pattern 'adm(' isn't a valid regular expression*"
    }
}
