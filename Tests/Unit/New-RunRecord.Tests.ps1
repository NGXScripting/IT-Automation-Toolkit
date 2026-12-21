# New-RunRecord (ITAT.Global.Core): the shared run-record layout, and record retention when a record starts
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    $syncScript = Join-Path $sandbox 'Scripts/ActiveDirectory/Sync-ADGroups.ps1'
    $toolkitVersion = (Import-PowerShellDataFile -LiteralPath (Join-Path $sandbox 'Modules/ITAT.Global.Core/ITAT.Global.Core.psd1')).ModuleVersion
    $toolkitFile = Join-Path $sandbox 'Configurations/Global/toolkit.json'
    $toolkitText = Get-Content -LiteralPath $toolkitFile -Raw -Encoding UTF8
    $setRetention = { param($value) Set-Content -LiteralPath $toolkitFile -Value ($toolkitText -replace '"recordRetentionDays":\s*"[^"]*"', "`"recordRetentionDays`": `"$value`"") -NoNewline -Encoding UTF8 }
}

AfterAll {
    Remove-Module ITAT.Global.Core -Force -ErrorAction SilentlyContinue
}

Describe 'New-RunRecord' {
    It 'the shared keys in order, the toolkit version, blank sites dropped' {
        $record = New-RunRecord -scriptPath $syncScript -sites @('HQ', '') -inputs ([PSCustomObject]@{ a = 1 }) -counts ([PSCustomObject]@{ b = 2 })
        ($record.PSObject.Properties.Name -join ',') | Should -Be 'script,version,timestamp,executedBy,domainController,sites,result,whatIf,inputs,counts,items,warnings,error'
        $record.script | Should -Be 'Sync-ADGroups'
        $record.version | Should -Be $toolkitVersion
        @($record.sites) | Should -Be @('HQ')
        $record.result | Should -Be 'incomplete'
        $record.inputs.a | Should -Be 1
        $record.counts.b | Should -Be 2
        $record.error | Should -BeNullOrEmpty
    }
}

Describe 'New-RunRecord: the version comes from the manifest' {
    BeforeAll {
        $manifestPath = Join-Path $sandbox 'Modules/ITAT.Global.Core/ITAT.Global.Core.psd1'
        $manifestText = [IO.File]::ReadAllText($manifestPath)
    }

    AfterAll {
        [IO.File]::WriteAllText($manifestPath, $manifestText, (New-Object System.Text.UTF8Encoding($true)))
        Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    }

    It 'records the manifest version, whatever the script holds' {
        [IO.File]::WriteAllText($manifestPath, ($manifestText -replace "ModuleVersion\s*=\s*'[^']*'", "ModuleVersion     = '9.8.7'"), (New-Object System.Text.UTF8Encoding($true)))
        Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
        (New-RunRecord -scriptPath $syncScript).version | Should -Be '9.8.7'
    }
}

Describe 'New-RunRecord: record retention' {
    BeforeEach {
        $folder = Join-Path $sandbox 'Logs/ActiveDirectory/Retention'
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
        $oldJson = Join-Path $folder 'old.json'
        $newJson = Join-Path $folder 'new.json'
        $oldOther = Join-Path $folder 'old.txt'
        $oldData = Join-Path $sandbox 'Data/old.json'
        foreach ($file in $oldJson, $newJson, $oldOther, $oldData) { Set-Content -LiteralPath $file -Value '{}' }
        foreach ($file in $oldJson, $oldOther, $oldData) { (Get-Item -LiteralPath $file).LastWriteTime = (Get-Date).AddDays(-3) }
    }

    AfterEach {
        Set-Content -LiteralPath $toolkitFile -Value $toolkitText -NoNewline -Encoding UTF8
    }

    It 'recordRetentionDays empty (the default): every record is kept' {
        New-RunRecord -scriptPath $syncScript | Out-Null
        $oldJson | Should -Exist
        $newJson | Should -Exist
    }

    It 'a -WhatIf run deletes nothing' {
        & $setRetention '2'
        New-RunRecord -scriptPath $syncScript -isWhatIf | Out-Null
        $oldJson | Should -Exist
    }

    It 'retention 2 days: an old .json under Logs is deleted; a new one, other files and .json outside Logs are kept' {
        & $setRetention '2'
        New-RunRecord -scriptPath $syncScript | Out-Null
        $oldJson | Should -Not -Exist
        $newJson | Should -Exist
        $oldOther | Should -Exist
        $oldData | Should -Exist
    }

    It 'a value that is not a whole number of days (1 or more) stops with a message' {
        & $setRetention 'two'
        { New-RunRecord -scriptPath $syncScript } | Should -Throw "*recordRetentionDays is 'two'*"
        & $setRetention '0'
        { New-RunRecord -scriptPath $syncScript } | Should -Throw '*whole number of days*'
    }
}
