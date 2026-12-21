# New-RandomPassword (ITAT.Global.Core): passwords from toolkit.json's passwordProfiles
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force

    # Test profiles beside the shipped one, in the sandbox's toolkit.json only
    $toolkitFile = Join-Path $sandbox 'Configurations/Global/toolkit.json'
    $toolkit = Get-Content -LiteralPath $toolkitFile -Raw -Encoding UTF8 | ConvertFrom-Json
    $profiles = @{
        pin        = @{ length = 4; characterSets = @{ x = 'x'; y = 'y' }; minimumFromEach = 2; firstCharacterFrom = @('y') }
        noMinimum  = @{ length = 3; characterSets = @{ x = 'x'; y = 'y' }; minimumFromEach = 0; firstCharacterFrom = @('y') }
        badFirst   = @{ length = 3; characterSets = @{ x = 'x' }; minimumFromEach = 1; firstCharacterFrom = @('letters') }
        tooShort   = @{ length = 3; characterSets = @{ a = 'a'; b = 'b' }; minimumFromEach = 2 }
    }
    foreach ($name in $profiles.Keys) { $toolkit.passwordProfiles | Add-Member -NotePropertyName $name -NotePropertyValue ([PSCustomObject]$profiles[$name]) }
    $toolkit | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $toolkitFile -Encoding UTF8

    $samples = @(1..500 | ForEach-Object { New-RandomPassword -profile 'activeDirectory' })
}

Describe 'New-RandomPassword' {
    It 'activeDirectory passwords are 11 characters with an upper, lower, number and special in every one' {
        @($samples | Where-Object { $_.Length -eq 11 -and $_ -cmatch '[A-Z]' -and $_ -cmatch '[a-z]' -and $_ -match '[0-9]' -and $_ -match '[^A-Za-z0-9]' }) | Should -HaveCount 500
    }

    It 'no I, l, 1, 0, O, o or & ever; @ is in' {
        @($samples -cmatch '[Il10Oo&]') | Should -HaveCount 0
        @($samples -match '@').Count | Should -BeGreaterThan 0
    }

    It 'every password starts with a letter (firstCharacterFrom upper, lower), so none looks like an Excel formula' {
        @($samples | Where-Object { $_ -cnotmatch '^[A-Za-z]' }) | Should -HaveCount 0
        @($samples | Where-Object { $_ -cmatch '^[A-Z]' }).Count | Should -BeGreaterThan 100
        @($samples | Where-Object { $_ -cmatch '^[a-z]' }).Count | Should -BeGreaterThan 100
    }

    It 'every allowed character turns up (63 = 24 upper + 24 lower + 8 numbers + 7 special), and no two of 500 match' {
        @((-join $samples).ToCharArray() | Select-Object -Unique) | Should -HaveCount 63
        @($samples | Select-Object -Unique) | Should -HaveCount 500
    }

    It 'any profile works: 4 characters, at least 2 from each set, first from its firstCharacterFrom set' {
        $pins = @(1..50 | ForEach-Object { New-RandomPassword -profile 'pin' })
        @($pins | Where-Object { ($_ -replace '[^x]').Length -ne 2 -or ($_ -replace '[^y]').Length -ne 2 -or $_[0] -ne 'y' }) | Should -HaveCount 0
        @($pins | Select-Object -Unique).Count | Should -BeGreaterThan 1
    }

    It 'with no minimums the first character is still from its set; an unknown firstCharacterFrom set is refused' {
        @(1..30 | ForEach-Object { New-RandomPassword -profile 'noMinimum' } | Where-Object { $_[0] -ne 'y' }) | Should -HaveCount 0
        { New-RandomPassword -profile 'badFirst' } | Should -Throw "*firstCharacterFrom names 'letters'*"
    }

    It 'an unknown profile and a length too short for the minimums are refused' {
        { New-RandomPassword -profile 'nope' } | Should -Throw "*no password profile 'nope'*"
        { New-RandomPassword -profile 'tooShort' } | Should -Throw '*length 3 is too short*'
    }
}
