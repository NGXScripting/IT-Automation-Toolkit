# Initialize-ExternalModules (ITAT.Global.Core): the modules a script needs, from Dependencies first
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    # One copy of each module: Mock and InModuleScope refuse to pick between an earlier test file's copy and this one
    Remove-Module ITAT.ActiveDirectory.Core, ITAT.Global.Core -ErrorAction SilentlyContinue
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force

    # A made-up module (not ImportExcel) in a folder: its manifest says its version, and loading it records where from
    function New-StubModule([string]$folder, [string]$version) {
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $folder 'ItatStubModule.psm1') -Value ('function Get-ItatStubSource { ''' + $folder + ''' }')
        New-ModuleManifest -Path (Join-Path $folder 'ItatStubModule.psd1') -RootModule 'ItatStubModule.psm1' -ModuleVersion $version -FunctionsToExport 'Get-ItatStubSource'
    }
    $bundled = Join-Path $sandbox 'Dependencies/ItatStubModule'
}

Describe 'Initialize-ExternalModules' {
    # Cleared after every test, so one that fails part-way leaves nothing for the next
    AfterEach {
        Remove-Module ItatStubModule -Force -ErrorAction SilentlyContinue
        Remove-Item -LiteralPath $bundled -Recurse -Force -ErrorAction SilentlyContinue
    }

    It 'carries on when the execution policy is set by Group Policy' {
        Mock Get-ExecutionPolicy -ModuleName ITAT.Global.Core { 'RemoteSigned' }
        Mock Set-ExecutionPolicy -ModuleName ITAT.Global.Core { throw 'overridden by a policy defined at a more specific scope' }
        { Initialize-ExternalModules -modules 'Microsoft.PowerShell.Utility' } | Should -Not -Throw
        Should -Invoke Set-ExecutionPolicy -ModuleName ITAT.Global.Core -Times 1 -Exactly
    }

    It 'sets the process execution policy to Bypass when it is not already, and leaves it when it is' {
        Mock Get-ExecutionPolicy -ModuleName ITAT.Global.Core { 'RemoteSigned' }
        Mock Set-ExecutionPolicy -ModuleName ITAT.Global.Core { }
        Initialize-ExternalModules -modules 'Microsoft.PowerShell.Utility'
        Should -Invoke Set-ExecutionPolicy -ModuleName ITAT.Global.Core -Times 1 -Exactly -ParameterFilter { $ExecutionPolicy -eq 'Bypass' -and $Scope -eq 'Process' }
        Mock Get-ExecutionPolicy -ModuleName ITAT.Global.Core { 'Bypass' }
        Initialize-ExternalModules -modules 'Microsoft.PowerShell.Utility'
        Should -Invoke Set-ExecutionPolicy -ModuleName ITAT.Global.Core -Times 1 -Exactly
    }

    It 'a version folder in Dependencies wins over a flat copy beside it; a flat copy alone loads too' {
        New-StubModule $bundled '7.0.0'
        New-StubModule (Join-Path $bundled '7.8.10') '7.8.10'
        Initialize-ExternalModules -modules 'ItatStubModule'
        (Get-Module ItatStubModule).Version | Should -Be '7.8.10'
        Get-ItatStubSource | Should -Be (Join-Path $bundled '7.8.10')
        Remove-Module ItatStubModule -Force
        Remove-Item -LiteralPath (Join-Path $bundled '7.8.10') -Recurse -Force
        Initialize-ExternalModules -modules 'ItatStubModule'
        (Get-Module ItatStubModule).Version | Should -Be '7.0.0'
    }

    It 'a module not in Dependencies loads by name from the module path, as RSAT''s ActiveDirectory does' {
        $modulePath = Join-Path $TestDrive 'modulepath'
        New-StubModule (Join-Path $modulePath 'ItatStubModule') '1.0.0'
        $savedPath = $env:PSModulePath
        try {
            $env:PSModulePath = $modulePath + [IO.Path]::PathSeparator + $savedPath
            Initialize-ExternalModules -modules 'ItatStubModule'
        } finally {
            $env:PSModulePath = $savedPath
        }
        Get-ItatStubSource | Should -Be (Join-Path $modulePath 'ItatStubModule')
    }

    It 'a module it can''t find stops the run, named in the error' {
        { Initialize-ExternalModules -modules 'NoSuchModuleXyz' } | Should -Throw "*'NoSuchModuleXyz' could not be loaded*"
    }

    It 'prints nothing' {
        New-StubModule $bundled '1.0.0'
        $printed = & { Initialize-ExternalModules -modules 'ItatStubModule' } 6>&1 | Out-String
        $printed.Trim() | Should -BeNullOrEmpty
    }
}
