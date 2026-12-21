# Expand-PathToken (ITAT.Global.Core): {tokens} in record paths, file names and stamps
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    $toolkitFile = Join-Path $sandbox 'Configurations/Global/toolkit.json'
}

Describe 'Expand-PathToken' {
    It '{date:MM-dd-yy} and {time:HH-mm} take the format written; {date} and {time} use toolkit.json' {
        Expand-PathToken -text 'r {date:MM-dd-yy} {time:HH-mm}' | Should -Match '^r \d\d-\d\d-\d\d \d\d-\d\d$'
        Expand-PathToken -text '{date}_{time}' | Should -Match '^\d{4}-\d\d-\d\d_\d{6}$'
    }

    It '{time} has seconds, so two runs in the same minute never share a file' {
        Expand-PathToken -text '{time}' | Should -Match '^\d{6}$'
    }

    It 'a / or : in a format stays as typed, whatever the culture''s separator' {
        Expand-PathToken -text '{date:MM/dd/yyyy} {time:HH:mm}' | Should -Match '^\d\d/\d\d/\d{4} \d\d:\d\d$'
    }

    It 'with no tokenFormats.date, a bare {date} stops naming the key; a token with its own format still works' {
        $original = Get-Content -LiteralPath $toolkitFile -Raw -Encoding UTF8
        try {
            $edited = $original | ConvertFrom-Json
            $edited.tokenFormats.PSObject.Properties.Remove('date')
            $edited | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $toolkitFile -Encoding UTF8
            { Expand-PathToken -text 'x {date}' } | Should -Throw '*no tokenFormats.date*'
            Expand-PathToken -text 'x {date:yyyy}' | Should -Match '^x \d{4}$'
        } finally {
            Set-Content -LiteralPath $toolkitFile -Encoding UTF8 -Value $original -NoNewline
        }
    }

    It '{username} is whoever runs it; the folder tokens are the toolkit''s folders, {Templates} included' {
        Expand-PathToken -text '{username}' | Should -Be ([string]$env:USERNAME)
        Expand-PathToken -text '{Templates}\Excel\x.xlsx' | Should -Be ((Get-GlobalPaths).Templates + '\Excel\x.xlsx')
        Expand-PathToken -text '{Logs}' | Should -Be (Join-Path $sandbox 'Logs')
    }

    It 'matches tokens ignoring case; a caller''s token wins over a built-in one; a $ passes through' {
        Expand-PathToken -text '{site} {SITE}' -tokens @{ site = 'HQ' } | Should -Be 'HQ HQ'
        Expand-PathToken -text '{Logs}' -tokens @{ Logs = 'elsewhere' } | Should -Be 'elsewhere'
        Expand-PathToken -text 'C:\Share$\{site}' -tokens @{ site = 'HQ' } | Should -Be 'C:\Share$\HQ'
    }

    It 'a token value holding its own placeholder is inserted once and returns' {
        # Run apart with a time limit, so a hang fails the test instead of stalling the suite
        $run = [powershell]::Create()
        $modulePath = Join-Path $sandbox 'Modules/ITAT.Global.Core'
        [void]$run.AddScript("Import-Module '$modulePath' -Force; Expand-PathToken -text 'Conversion - {name}.json' -tokens @{ name = 'Test {name} Account' }")
        $handle = $run.BeginInvoke()
        $result = if ($handle.AsyncWaitHandle.WaitOne(10000)) { [string]@($run.EndInvoke($handle))[0] } else { $run.Stop(); 'TIMEOUT' }
        $run.Dispose()
        $result | Should -Be 'Conversion - Test {name} Account.json'
    }

    It 'blank text comes back as it was' {
        Expand-PathToken -text '' | Should -Be ''
    }
}
