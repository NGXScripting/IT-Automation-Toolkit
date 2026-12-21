# Expand-NameTemplate (ITAT.ActiveDirectory.Core): usernames and SMTP addresses from a template
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
}

Describe 'Expand-NameTemplate' {
    It 'cuts a token to its length, lower-cases it, and leaves {n} for the caller' {
        Expand-NameTemplate -template '{sn:7}{n}' -surname 'Abernathy' -givenName 'Zoe' | Should -Be 'abernat{n}'
    }

    It 'accents are dropped from logon names, not the letters' {
        Expand-NameTemplate -template '{sn}{n}' -surname 'Accouñt' -givenName 'Test 1' | Should -Be 'account{n}'
        Expand-NameTemplate -template '{givenName:1}.{sn}' -surname 'Müller-Groß' -givenName 'Élodie' | Should -Be 'e.mullergross'
    }

    It 'ß, æ, ø, œ and ł are spelled out, and a decomposed ñ reads as n' {
        Expand-NameTemplate -template '{sn}' -surname 'Sæbø Łukasz Œuvre' -givenName 'x' | Should -Be 'oeuvre'
        Expand-NameTemplate -template '{sn}' -surname 'Sæbø' -givenName 'x' | Should -Be 'saebo'
        Expand-NameTemplate -template '{sn}' -surname "Mun$([char]0x0303)oz" -givenName 'x' | Should -Be 'munoz'
    }

    It 'a surname word with no letters is dropped like a suffix; the last word left is {sn}' {
        $suffixes = @('Jr', 'Sr')
        Expand-NameTemplate -template '{sn}' -surname 'Account 1' -givenName 'Test' -suffixes $suffixes | Should -Be 'account'
        Expand-NameTemplate -template '{sn}' -surname 'Doe Sr.' -givenName 'John' -suffixes $suffixes | Should -Be 'doe'
        Expand-NameTemplate -template '{sn}' -surname 'Garcia Lopez' -givenName 'Ana' -suffixes $suffixes | Should -Be 'lopez'
        Expand-NameTemplate -template '{sn}' -surname "Doe $([char]0x00C9)$([char]0x00D1)" -givenName 'x' -suffixes $suffixes | Should -Be 'en'
        Expand-NameTemplate -template '{sn}' -surname '1 2' -givenName 'x' -suffixes $suffixes | Should -Be '2'
    }
}
