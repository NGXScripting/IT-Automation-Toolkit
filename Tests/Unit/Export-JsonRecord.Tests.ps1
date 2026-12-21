# Export-JsonRecord (ITAT.Global.Core): run records on disk
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    $record = [PSCustomObject]@{ script = 'Test'; result = 'success' }
}

Describe 'Export-JsonRecord' {
    It 'a missing folder inside the toolkit is created and the record written; then written straight away' {
        $path = Join-Path $sandbox 'Logs/ActiveDirectory/NewFolder/Deeper/record.json'
        Export-JsonRecord -record $record -path $path | Should -Be $path
        Export-JsonRecord -record $record -path $path | Should -Be $path
        (Get-Content -LiteralPath $path -Raw -Encoding UTF8 | ConvertFrom-Json).result | Should -Be 'success'
    }

    It 'a missing folder outside the toolkit is not created, and says so; an existing one is written to' {
        $outside = Join-Path $TestDrive 'share/missing'
        { Export-JsonRecord -record $record -path (Join-Path $outside 'record.json') } | Should -Throw "*outside the toolkit's folders*"
        Test-Path -LiteralPath $outside | Should -BeFalse
        New-Item -ItemType Directory -Path (Join-Path $TestDrive 'share') -Force | Out-Null
        Test-Path -LiteralPath (Export-JsonRecord -record $record -path (Join-Path $TestDrive 'share/record.json')) | Should -BeTrue
    }

    It 'a value holding an escape sequence reads back unchanged; quotes, angle brackets and ampersands stay readable; a record is replaced; no temp file is left' {
        $folder = Join-Path $sandbox 'Logs/json-test'
        $path = Join-Path $folder 'record.json'
        # Built from its character code: a tool could turn the typed text into '&'
        $escapedValue = 'Smith ' + [char]92 + 'u0026 Sons'
        Export-JsonRecord -record ([PSCustomObject]@{ a = 'first'; b = "O'Brien & <Co>" }) -path $path | Out-Null
        Export-JsonRecord -record ([PSCustomObject]@{ a = 'second'; b = "O'Brien & <Co>" }) -path $path | Out-Null
        $text = Get-Content -LiteralPath $path -Raw -Encoding UTF8
        $text | Should -Match "O'Brien & <Co>"
        ($text | ConvertFrom-Json).a | Should -Be 'second'
        @(Get-ChildItem -LiteralPath $folder -Filter '*.tmp') | Should -HaveCount 0
        Export-JsonRecord -record ([PSCustomObject]@{ a = $escapedValue }) -path $path | Out-Null
        (Get-Content -LiteralPath $path -Raw -Encoding UTF8 | ConvertFrom-Json).a | Should -Be $escapedValue
    }
}
