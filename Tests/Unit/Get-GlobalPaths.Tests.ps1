# Get-GlobalPaths (ITAT.Global.Core): the toolkit's folders, from where the module was loaded
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
}

Describe 'Get-GlobalPaths' {
    It 'Root, Modules and Dependencies point at the copy the module was loaded from' {
        $paths = Get-GlobalPaths
        $paths.Root | Should -Be $sandbox
        $paths.Modules | Should -Be (Join-Path $sandbox 'Modules')
        $paths.Dependencies | Should -Be (Join-Path $sandbox 'Dependencies')
    }
}
