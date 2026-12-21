# Resolve-ReportProfileName (Export-ADReport.ps1): a typed profile name to a profile
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    . (Get-ScriptFunction -path (Join-Path $sandbox 'Scripts/ActiveDirectory/Export-ADReport.ps1') -name 'Resolve-ReportProfileName')
    $validProfiles = @('hr', 'diagnostic-hr', 'diagnostic-it', 'phonebook')
    $aliases = @{ 'diag-hr' = 'diagnostic-hr'; 'diag-it' = 'diagnostic-it' }
    $resolve = { param([string]$requested) Resolve-ReportProfileName -requested $requested -validProfiles $validProfiles -profileAliases $aliases -defaultProfile 'hr' }
}

Describe 'Resolve-ReportProfileName' {
    It 'an exact name wins, then an alias, then a unique prefix; nothing typed is the default' {
        & $resolve 'hr' | Should -Be 'hr'
        & $resolve 'diag-hr' | Should -Be 'diagnostic-hr'
        & $resolve 'ph' | Should -Be 'phonebook'
        & $resolve '' | Should -Be 'hr'
    }

    It "an ambiguous prefix ('diag') stops, listing what it matches; an unknown name lists the profiles" {
        { & $resolve 'diag' } | Should -Throw "*ambiguous - it matches: diagnostic-hr, diagnostic-it*"
        { & $resolve 'nope' } | Should -Throw "*Unknown report profile 'nope'. Valid profiles: hr, diagnostic-hr*"
    }
}
