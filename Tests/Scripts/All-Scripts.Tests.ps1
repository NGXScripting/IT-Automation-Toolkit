# What all six scripts do the same way at start, end to end in a child process: ConstrainedLanguage caught
# before anything loads. Site HQ of the made-up configs
BeforeDiscovery {
    $scripts = @('Export-ADReport', 'Update-ADEmployee', 'Convert-ADAccount', 'New-UserMailbox', 'Sync-ADGroups', 'Sync-ADPlacement' | ForEach-Object { @{ name = $_ } })
}

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
}

Describe 'All scripts: <name>' -ForEach $scripts {
    It 'in ConstrainedLanguage it stops before loading anything: one error naming the mode and the fix, exit 1, no wall of errors' {
        $arguments = if ($name -eq 'Export-ADReport') { '-listProfiles' } else { '-WhatIf' }
        $run = Invoke-ToolkitScript -sandbox $sandbox -script $name -arguments $arguments -languageMode ConstrainedLanguage
        $run.exit | Should -Be 1 -Because $run.text
        # Errors counted, not lines: 5.1 prints one error as eight lines (At line, CategoryInfo ...), 7 as one or two
        [regex]::Matches($run.text, 'runs in ConstrainedLanguage mode').Count | Should -Be 1 -Because $run.text
        [regex]::Matches($run.text, 'CategoryInfo').Count | Should -BeLessOrEqual 1 -Because $run.text
        $run.text | Should -Not -Match 'Cannot create type|Required module failed|is not recognized'
        $run.calls | Should -HaveCount 0
        $run.reads | Should -HaveCount 0
    }
}

Describe 'All scripts: dot-sourced' {
    It "Export-ADReport -listProfiles dot-sourced, as VS Code's F5 runs it: it runs, and leaves none of its parameter variables behind" {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Export-ADReport' -arguments '-listProfiles -site HQ' -dotSource
        $run.exit | Should -Be 0 -Because $run.text
        $run.text | Should -Match 'hr'
        $run.variables | Should -Not -BeNullOrEmpty -Because 'the session must still be there after the run'
        @($run.variables | Where-Object { $_ -in 'site', 'reportProfile', 'managerLevels', 'includeAttributes', 'outputPath', 'quiet', 'listProfiles' }) | Should -BeNullOrEmpty
    }
}
