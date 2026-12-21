# Write-Console (ITAT.Global.Core): every console line the toolkit prints, its held blocks and deferred headers
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    # One copy of each module: Mock and InModuleScope refuse to pick between an earlier test file's copy and this one
    Remove-Module ITAT.ActiveDirectory.Core, ITAT.Global.Core -ErrorAction SilentlyContinue
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    # The printed lines of a block, one string each
    $printed = { param([scriptblock]$lines) @(& $lines 6>&1 | ForEach-Object { [string]$_ }) }
}

Describe 'Write-Console' {
    BeforeEach {
        # Clears anything an earlier test left held, as every script's banner does
        Show-ScriptBanner -scriptPath (Join-Path $sandbox 'Scripts/ActiveDirectory/Export-ADReport.ps1') -quiet
    }

    It 'an action line pads the verb to 10 (a ten-letter verb still gets a space) and the name to 24; held notes, then warnings, print as labelled blocks before the next section; nothing is held twice' {
        $lines = & $printed {
            Write-Console 'held note' -kind detail -hold
            Write-Console 'held warning' -kind warning -hold
            Write-Console 'Doe, Jane' -verb 'updated' -reason '3 attributes' -kind success
            Write-Console 'Next' -kind section
            Write-Console 'Roe, Ann' -verb 'x400 added' -reason 'a@b'
            Write-Console 'Poe, Al' -verb 'no change' -kind detail
            Write-Console 'After' -kind section
        }
        $lines[0] | Should -BeExactly '  updated   Doe, Jane                 3 attributes'
        $lines[1..4] -join '|' | Should -BeExactly "`n  Notes|    held note|`n  Warnings|    held warning"
        $lines[5] | Should -BeExactly "`n--------- Next ---------`n"
        $lines[6] | Should -BeExactly '  x400 added Roe, Ann                  a@b'
        $lines[7] | Should -BeExactly '  no change Poe, Al'
        $lines[8] | Should -BeExactly "`n--------- After ---------`n"
        $lines | Should -HaveCount 9
    }

    It 'one colour per meaning (prompt Cyan, detail DarkGray, success Green, warning Yellow, error Red, section DarkCyan, info none)' {
        $colors = InModuleScope ITAT.Global.Core { $script:consoleColors }
        $colors.prompt | Should -Be 'Cyan'
        $colors.detail | Should -Be 'DarkGray'
        $colors.success | Should -Be 'Green'
        $colors.warning | Should -Be 'Yellow'
        $colors.error | Should -Be 'Red'
        $colors.section | Should -Be 'DarkCyan'
        $colors.ContainsKey('info') | Should -BeFalse
    }

    It 'a -deferred header prints with its first line; another header, or only held lines, drops it' {
        $text = (& $printed {
                Write-Console 'Empty Step' -kind section -deferred
                Write-Console 'Next Step' -kind section
                Write-Console 'Used Step' -kind section -deferred
                Write-Console 'a line under it'
                Write-Console 'Held Step' -kind section -deferred
                Write-Console 'a held note' -kind detail -hold
                Write-Console 'Last Step' -kind section
            }) -join "`n"
        $text | Should -Not -Match 'Empty Step'
        $text | Should -Match 'Next Step'
        $text | Should -Match 'Used Step[\s\S]*a line under it'
        $text | Should -Not -Match 'Held Step'
        $text | Should -Match 'Notes\s+a held note[\s\S]*Last Step'
    }
}
