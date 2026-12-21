# Write-ErrorReport (ITAT.Global.Core): how much of an error the console shows, by toolkit.json's consoleErrorDetail
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    $toolkitFile = Join-Path $sandbox 'Configurations/Global/toolkit.json'
    $toolkitText = Get-Content -LiteralPath $toolkitFile -Raw -Encoding UTF8
    $setDetail = { param($value) Set-Content -LiteralPath $toolkitFile -Value ($toolkitText -replace '"consoleErrorDetail":\s*"[^"]*"', "`"consoleErrorDetail`": `"$value`"") -NoNewline -Encoding UTF8 }

    try { throw [System.Exception]::new('The outer failure', [System.Exception]::new('the inner reason')) } catch { $sampleError = $_ }
    $recordPath = Join-Path $sandbox 'Logs/ActiveDirectory/ErrorDetail/record.json'
    New-Item -ItemType Directory -Path (Split-Path -Parent $recordPath) -Force | Out-Null
    Set-Content -LiteralPath $recordPath -Value '{}'
    # The console text, from the information and verbose streams
    $showError = { param([hashtable]$extra) $splat = @{ errorRecord = $sampleError; heading = 'TEST FAILED' } + $extra; (Write-ErrorReport @splat 6>&1 4>&1 | Out-String) }
}

AfterAll {
    Set-Content -LiteralPath $toolkitFile -Value $toolkitText -NoNewline -Encoding UTF8
    Remove-Module ITAT.Global.Core -Force -ErrorAction SilentlyContinue
}

Describe 'Write-ErrorReport' {
    It 'short: heading and main message, then a line that the detail is in the run record (no path: the script prints it); no inner exception, line or type' {
        & $setDetail 'short'
        $text = & $showError @{ recordPath = $recordPath }
        $text | Should -Match 'TEST FAILED'
        $text | Should -Match 'The outer failure'
        $text | Should -Match 'The full error detail is in the run record\.'
        $text | Should -Not -Match 'record\.json'
        $text | Should -Not -Match 'the inner reason'
        $text | Should -Not -Match 'at line'
        $text | Should -Not -Match 'System\.Exception'
    }

    It 'short still shows full detail when the record does not exist yet, when no record is named, and with -Verbose' {
        & $setDetail 'short'
        $missing = Join-Path $sandbox 'Logs/ActiveDirectory/ErrorDetail/missing.json'
        foreach ($text in (& $showError @{ recordPath = $missing }), (& $showError @{}), (& $showError @{ recordPath = $recordPath; Verbose = $true })) {
            $text | Should -Match 'the inner reason'
            $text | Should -Match 'at line \d'
            $text | Should -Not -Match 'full error detail is in the run record'
        }
    }

    It 'full, or a value that isn''t short, shows the inner exception, line and type' {
        foreach ($value in 'full', 'loud') {
            & $setDetail $value
            $text = & $showError @{ recordPath = $recordPath }
            $text | Should -Match 'cause \(inner exception\) : the inner reason'
            $text | Should -Match 'at line \d'
            $text | Should -Match 'System\.Exception'
        }
    }
}
