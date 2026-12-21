# Get-ToolkitConfig (ITAT.Global.Core): config files loaded and trimmed
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    $configFolder = Join-Path $sandbox 'Configurations/ActiveDirectory'
}

Describe 'Get-ToolkitConfig' {
    It 'loads every file in the folder, or just the ones named, keyed by name' {
        @((Get-ToolkitConfig -system 'ActiveDirectory').Keys | Sort-Object) -join ',' | Should -Be 'accounts,attributes,employeeStandardizations,environment,exchange,rbacGroupings,reports'
        @((Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'reports').Keys | Sort-Object) -join ',' | Should -Be 'environment,reports'
    }

    It '-optional loads a config whose file exists and skips one whose file is missing, without an error' {
        $loaded = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment' -optional 'employeeStandardizations', 'nope'
        @($loaded.Keys | Sort-Object) -join ',' | Should -Be 'employeeStandardizations,environment'
    }

    It 'a missing config or folder stops, naming it' {
        { Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'nope' } | Should -Throw '*not found*nope*'
        { Get-ToolkitConfig -system 'Nowhere' } | Should -Throw "*'Nowhere' does not exist*"
    }

    It 'trimming changes nothing in configs without stray spaces; spaces inside a value are kept' {
        $loaded = Get-ToolkitConfig -system 'ActiveDirectory'
        foreach ($file in Get-ChildItem -LiteralPath $configFolder -Filter '*.json') {
            $asWritten = Get-Content -LiteralPath $file.FullName -Raw -Encoding UTF8 | ConvertFrom-Json | ConvertTo-Json -Depth 20 -Compress
            $loaded[$file.BaseName] | ConvertTo-Json -Depth 20 -Compress | Should -Be $asWritten -Because $file.Name
        }
        $loaded['exchange'].sites.HQ.x400Template | Should -BeLike '*;A= ;P=*'
    }

    It 'padded strings in arrays and nested objects come back trimmed; numbers and true/false are left alone' {
        $environmentFile = Join-Path $configFolder 'environment.json'
        $original = Get-Content -LiteralPath $environmentFile -Raw -Encoding UTF8
        try {
            Set-Content -LiteralPath $environmentFile -Encoding UTF8 -Value ($original -replace '"kmoss"', '"  kmoss "' -replace '"tlee"', '" tlee"' -replace '"Headquarters"', '" Headquarters  "')
            $padded = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'reports'
            @($padded['environment'].sites.HQ.searchScopes.contractors.users) -join ',' | Should -Be 'tlee,kmoss'
            $padded['environment'].sites.HQ.name | Should -Be 'Headquarters'
            $padded['reports'].defaults.excel.headerFontSize | Should -Be 15
            $padded['reports'].defaults.excel.headerBold | Should -BeOfType [bool]
        } finally {
            Set-Content -LiteralPath $environmentFile -Encoding UTF8 -Value $original -NoNewline
        }
    }

    It 'a config copy in a subfolder never replaces the real one (named or all configs)' {
        $backupFolder = Join-Path $configFolder 'backup'
        New-Item -ItemType Directory -Path $backupFolder -Force | Out-Null
        try {
            Set-Content -LiteralPath (Join-Path $backupFolder 'exchange.json') -Encoding UTF8 -Value '{ "defaults": { "smtpTemplate": "OLD-RECORD" }, "sites": {} }'
            (Get-ToolkitConfig -system 'ActiveDirectory' -configs 'exchange')['exchange'].defaults.smtpTemplate | Should -Not -Be 'OLD-RECORD'
            (Get-ToolkitConfig -system 'ActiveDirectory')['exchange'].defaults.smtpTemplate | Should -Not -Be 'OLD-RECORD'
        } finally {
            Remove-Item -LiteralPath $backupFolder -Recurse -Force
        }
    }
}
