# Read-ValidatedPassword (ITAT.ActiveDirectory.Core): a new account's password, typed or generated, held to the domain policy
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    # A profile the domain policy always refuses (letters only), in the sandbox's toolkit.json only
    $toolkitFile = Join-Path $sandbox 'Configurations/Global/toolkit.json'
    $toolkit = Get-Content -LiteralPath $toolkitFile -Raw -Encoding UTF8 | ConvertFrom-Json
    $toolkit.passwordProfiles | Add-Member -NotePropertyName 'lettersOnly' -NotePropertyValue ([PSCustomObject]@{ length = 12; characterSets = [PSCustomObject]@{ lower = 'abc' }; minimumFromEach = 1 })
    $toolkit | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $toolkitFile -Encoding UTF8
    # One copy of each module: Mock and InModuleScope refuse to pick between an earlier test file's copy and this one
    Remove-Module ITAT.ActiveDirectory.Core, ITAT.Global.Core -ErrorAction SilentlyContinue
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
    $policy = [PSCustomObject]@{ MinPasswordLength = 8; ComplexityEnabled = $true }
}

Describe 'Read-ValidatedPassword' {
    BeforeEach {
        # Passwords kept for -reuseFor last the whole run: each test starts a new one
        InModuleScope ITAT.ActiveDirectory.Core { $script:reusedPasswords = @{} }
    }

    It '-generateProfile asks nothing and prints nothing (the caller shows it once the account exists)' {
        Mock Read-Host -ModuleName ITAT.ActiveDirectory.Core { throw 'PROMPTED' }
        $output = @(& { Read-ValidatedPassword -prompt "Password for 'doe1':" -policy $policy -displayName 'Doe, John' -samAccountName 'doe1' -generateProfile 'activeDirectory' } 6>&1)
        $password = @($output | Where-Object { $_ -is [securestring] })[0]
        [Net.NetworkCredential]::new('', $password).Password.Length | Should -Be 11
        @($output | Where-Object { $_ -is [System.Management.Automation.InformationRecord] }) | Should -BeNullOrEmpty
        Should -Invoke Read-Host -ModuleName ITAT.ActiveDirectory.Core -Times 0 -Exactly
    }

    It 'a profile the domain policy always refuses stops after the tries, naming the profile; nothing asked' {
        Mock Read-Host -ModuleName ITAT.ActiveDirectory.Core { throw 'PROMPTED' }
        { Read-ValidatedPassword -prompt 'x' -policy $policy -displayName 'Doe, John' -generateProfile 'lettersOnly' 6>$null } |
            Should -Throw "*No generated password met the domain policy in 5 tries*'lettersOnly'*"
        Should -Invoke Read-Host -ModuleName ITAT.ActiveDirectory.Core -Times 0 -Exactly
    }

    # The prompt text is printed before each ask, so it's dropped here
    It '-reuseFor asks once (no confirmation) and hands the same password to later accounts; one it doesn''t suit is refused; another name asks again' {
        Mock Read-Host -ModuleName ITAT.ActiveDirectory.Core { ConvertTo-SecureString 'Yard#Pass26' -AsPlainText -Force }
        $first = Read-ValidatedPassword -prompt 'LTO?' -policy $policy -displayName 'Wms, Walt' -samAccountName 'hq-lto-wms1' -reuseFor 'LTO' 6>$null
        $second = Read-ValidatedPassword -prompt 'LTO?' -policy $policy -displayName 'Wms, Wanda' -samAccountName 'hq-lto-wms2' -reuseFor 'LTO' 6>$null
        Should -Invoke Read-Host -ModuleName ITAT.ActiveDirectory.Core -Times 1 -Exactly
        [object]::ReferenceEquals($first, $second) | Should -BeTrue
        # 'yard' is in the password, so it doesn't suit an account named for it
        { Read-ValidatedPassword -prompt 'LTO?' -policy $policy -displayName 'Yard, Yuri' -samAccountName 'hq-lto-yard1' -reuseFor 'LTO' 6>$null } |
            Should -Throw "*The LTO password typed earlier in this run doesn't suit 'hq-lto-yard1'*"
        Read-ValidatedPassword -prompt 'Other?' -policy $policy -displayName 'Wms, Walt' -samAccountName 'x1' -reuseFor 'Other' 6>$null | Out-Null
        Should -Invoke Read-Host -ModuleName ITAT.ActiveDirectory.Core -Times 2 -Exactly
    }
}
