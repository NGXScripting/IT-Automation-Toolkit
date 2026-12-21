# Connect-DomainController (ITAT.ActiveDirectory.Core): a domain controller that answers, used for the whole run.
# 127.0.0.1 answers on 9389 (a listener here); 127.0.0.2 doesn't
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '../Stubs/ActiveDirectory/ActiveDirectory.psd1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    # One copy of each module: Mock and InModuleScope refuse to pick between an earlier test file's copy and this one
    Remove-Module ITAT.ActiveDirectory.Core, ITAT.Global.Core -ErrorAction SilentlyContinue
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
    $listener = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, 9389)
    # Already in use means another listener answers for us
    try { $listener.Start() } catch { $listener = $null }
    $dcConfig = { param([object[]]$list) @{ environment = [PSCustomObject]@{ domainControllers = $list; dcTimeoutSeconds = 1 } } }
}

AfterAll {
    if ($listener) { $listener.Stop() }
    InModuleScope ITAT.ActiveDirectory.Core { $script:PSDefaultParameterValues = @{} }
    Remove-Module ActiveDirectory -Force -ErrorAction SilentlyContinue
}

Describe 'Connect-DomainController' {
    BeforeEach {
        # Windows' first choice is the silent one; a fresh lookup (-ForceDiscover) finds the one that answers
        Mock Get-ADDomainController -ModuleName ITAT.ActiveDirectory.Core { [PSCustomObject]@{ HostName = $(if ($ForceDiscover) { '127.0.0.1' } else { '127.0.0.2' }) } }
    }

    It "the listed DCs are tried in order; the first that answers is every AD command's -Server, in the module and the caller" {
        Connect-DomainController -config (& $dcConfig @('127.0.0.2', '127.0.0.1')) | Should -Be '127.0.0.1'
        (Get-Module ITAT.ActiveDirectory.Core).SessionState.PSVariable.GetValue('PSDefaultParameterValues')['*-AD*:Server'] | Should -Be '127.0.0.1'
        $PSDefaultParameterValues['*-AD*:Server'] | Should -Be '127.0.0.1'
        Should -Invoke Get-ADDomainController -ModuleName ITAT.ActiveDirectory.Core -Times 0 -Exactly
    }

    It "with none listed, Windows' choice is used; a silent one is looked up again, fresh" {
        Connect-DomainController -config (& $dcConfig @()) | Should -Be '127.0.0.1'
        Should -Invoke Get-ADDomainController -ModuleName ITAT.ActiveDirectory.Core -Times 1 -Exactly -ParameterFilter { -not $ForceDiscover }
        Should -Invoke Get-ADDomainController -ModuleName ITAT.ActiveDirectory.Core -Times 1 -Exactly -ParameterFilter { $ForceDiscover }
    }

    It 'a DC handed over (-domainController) is used instead of the list; nothing answering stops, naming what was tried' {
        Connect-DomainController -config (& $dcConfig @('127.0.0.2')) -domainController '127.0.0.1' | Should -Be '127.0.0.1'
        { Connect-DomainController -config (& $dcConfig @('127.0.0.2')) } | Should -Throw '*No domain controller answered, so nothing was read or changed. Tried: 127.0.0.2 (1 s each)*'
    }
}
