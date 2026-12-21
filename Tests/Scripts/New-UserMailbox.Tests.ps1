# New-UserMailbox: the script end to end against the stub AD and the stub
# Exchange session (Stubs\Exchange.ps1), on site HQ of the made-up configs. Each run is a child process.
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '../Stubs/ActiveDirectory/ActiveDirectory.psd1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    $hq01 = 'OU=HQ01,OU=users,OU=hq,OU=Example,DC=example,DC=test'

    # A user at HQ01 (company Example Fiber LLC, so site HQ), with the two name parts the addresses come from
    function New-MailUser([string]$name, [string]$username, [string]$given, [string]$surname) {
        New-StubADObject -class user -name $name -username $username -ou $hq01 -properties @{ givenName = $given; sn = $surname; company = 'Example Fiber LLC' }
    }
    $doe = New-MailUser 'Doe, John' 'jdoe1' 'John' 'Doe'
    $doeDN = $doe.DistinguishedName
    # exchange.json's HQ template
    $x400 = { param($surname, $given) "X400:C=US;A= ;P=example;O=hq;S=$surname;G=$given;" }

    function Invoke-Mailbox([string]$arguments, [hashtable]$exchange = @{}, [object[]]$people = @($doe), [string[]]$answers = @(), [hashtable]$more = @{}) {
        $state = @{ objects = @($people); exchange = $exchange }
        foreach ($key in $more.Keys) { $state[$key] = $more[$key] }
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'New-UserMailbox' -arguments $arguments -state $state -answers $answers
        $run | Add-Member -NotePropertyName record -NotePropertyValue @($run.records | Where-Object { $_.script -eq 'New-UserMailbox' })[0] -PassThru
    }
}

AfterAll {
    Remove-Module ActiveDirectory -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name stub -Scope Global -ErrorAction SilentlyContinue
}

Describe 'New-UserMailbox: a new mailbox' {
    BeforeAll {
        $run = Invoke-Mailbox '-username jdoe1'
    }

    It 'exit 0, created with the standard pair' {
        $run.exit | Should -Be 0 -Because $run.text
        $run.record.items[0].outcome | Should -Be 'created'
        $run.calls | Should -Contain "Set-Mailbox $doeDN addresses=SMTP:j.doe@example.test|$(& $x400 'Doe' 'John')"
    }

    It 'the address policy goes off before the addresses are written, and nothing is asked' {
        $run.calls[0] | Should -Be "Enable-Mailbox $doeDN database=HQ-DB-01"
        $run.calls[1] | Should -Be "Set-Mailbox $doeDN policy=False"
        $run.text | Should -Not -Match 'PROMPTED'
    }

    It 'the record has the shared layout, with x400Added among its counts, not replaced' {
        ($run.record.PSObject.Properties.Name -join ',') | Should -Be 'script,version,timestamp,executedBy,domainController,sites,result,whatIf,inputs,counts,items,warnings,error'
        $run.record.script | Should -Be 'New-UserMailbox'
        $run.record.sites[0] | Should -Be 'HQ'
        $run.record.result | Should -Be 'success'
        $run.record.counts.PSObject.Properties.Name | Should -Contain 'x400Added'
        $run.record.counts.PSObject.Properties.Name | Should -Not -Contain 'replaced'
    }
}

Describe 'New-UserMailbox: createX400' {
    BeforeAll {
        # createX400 removed (missing means false) and HQ's x400Template gone, so it can't be required
        $noX400Sandbox = New-ToolkitSandbox -path (Join-Path $TestDrive 'noX400') -configEdits @{ 'ActiveDirectory/exchange.json' = '\s*"createX400": true,', '', ',\s*"x400Template": "[^"]*"', '' }
        $falseSandbox = New-ToolkitSandbox -path (Join-Path $TestDrive 'falseX400') -configEdits @{ 'ActiveDirectory/exchange.json' = '"createX400": true', '"createX400": false' }
        $runIn = {
            param($root, $exchange = @{})
            $run = Invoke-ToolkitScript -sandbox $root -script 'New-UserMailbox' -arguments '-username jdoe1' -state @{ objects = @($doe); exchange = $exchange }
            $run | Add-Member -NotePropertyName record -NotePropertyValue @($run.records | Where-Object { $_.script -eq 'New-UserMailbox' })[0] -PassThru
        }
        $smtpOnly = @{ RecipientType = 'UserMailbox'; PrimarySmtpAddress = 'john.doe@example.test'; Database = 'HQ-DB-01'; EmailAddresses = @('SMTP:john.doe@example.test') }
    }

    It 'missing: a new mailbox gets its SMTP address only, and x400Template is not needed' {
        $run = & $runIn $noX400Sandbox
        $run.exit | Should -Be 0 -Because $run.text
        $run.record.items[0].outcome | Should -Be 'created'
        $run.record.items[0].x400 | Should -BeNullOrEmpty
        $run.calls | Should -Contain "Set-Mailbox $doeDN addresses=SMTP:j.doe@example.test"
        $run.text | Should -Not -Match 'X400:' -Because 'no X400 line for the new mailbox'
    }

    It 'missing: an existing mailbox without an X400 is skipped, nothing changed' {
        $run = & $runIn $noX400Sandbox @{ recipients = @{ $doeDN = $smtpOnly }; taken = @('john.doe@example.test') }
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -HaveCount 0
        $run.record.items[0].outcome | Should -Be 'skipped'
        $run.record.items[0].detail | Should -Be 'already has a mailbox'
        $run.record.counts.x400Added | Should -Be 0
    }

    It 'false: the same as missing, even with a site x400Template' {
        $run = & $runIn $falseSandbox
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -Contain "Set-Mailbox $doeDN addresses=SMTP:j.doe@example.test"
    }
}

Describe 'New-UserMailbox: taken addresses, failures and a killed run' {
    It 'X400 taken, SMTP free: j.doe with S=Doe2 (the number goes on the surname)' {
        $run = Invoke-Mailbox '-username jdoe1' @{ taken = @((& $x400 'Doe' 'John')) }
        $run.calls | Should -Contain "Set-Mailbox $doeDN addresses=SMTP:j.doe@example.test|$(& $x400 'Doe2' 'John')"
    }

    It 'both taken: the SMTP and X400 numbers are found separately (j.doe2, S=Doe3)' {
        $run = Invoke-Mailbox '-username jdoe1' @{ taken = @('j.doe@example.test', (& $x400 'Doe' 'John'), (& $x400 'Doe2' 'John')) }
        $run.calls | Should -Contain "Set-Mailbox $doeDN addresses=SMTP:j.doe2@example.test|$(& $x400 'Doe3' 'John')"
    }

    It 'every X400 taken: fails before Enable-Mailbox, nothing changed' {
        $allX400 = @(1..5 | ForEach-Object { & $x400 $(if ($_ -eq 1) { 'Doe' } else { "Doe$_" }) 'John' })
        $run = Invoke-Mailbox '-username jdoe1' @{ taken = $allX400 }
        $run.exit | Should -Be 1
        $run.calls | Should -HaveCount 0
        $run.record.items[0].outcome | Should -Be 'failed'
        $run.record.items[0].detail | Should -Match 'Every X400 address'
    }

    It 'a step failing after Enable-Mailbox disables the new mailbox again' {
        $run = Invoke-Mailbox '-username jdoe1' @{ fail = @(@{ command = 'Set-Mailbox'; match = '*addresses=*'; error = 'The proxy address is already being used' }) }
        $run.exit | Should -Be 1
        $run.calls[-1] | Should -Be "Disable-Mailbox $doeDN"
        $run.record.items[0].detail | Should -Match 'disabled again'
    }

    It 'a run killed between Enable-Mailbox and the address write leaves a record naming the half-made mailbox' {
        $run = Invoke-Mailbox '-username jdoe1' @{ exitOn = @(@{ command = 'Set-Mailbox'; count = 2 }) }
        $run.exit | Should -Be 9
        @($run.record.items) | Should -HaveCount 1
        $run.record.items[0].outcome | Should -Be 'failed'
        $run.record.items[0].detail | Should -Match 'started and not finished'
        $run.record.items[0].username | Should -Be 'jdoe1'
    }

    It "a username that isn't in AD is 'not found' (exit 0, no red failure)" {
        $run = Invoke-Mailbox '-username nosuchuser'
        $run.exit | Should -Be 0 -Because $run.text
        $run.record.items[0].outcome | Should -Be 'notFound'
        $run.text | Should -Match 'not found'
        $run.text | Should -Not -Match 'Cannot find an object'
        $run.calls | Should -HaveCount 0
    }

    It 'any other AD error on the lookup (a DC gone) fails that account, exit 1' {
        $run = Invoke-Mailbox '-username jdoe1' -more @{ fail = @(@{ command = 'Get-ADUser'; match = '*jdoe1*'; error = 'ADServerDownException' }) }
        $run.exit | Should -Be 1
        $run.record.items[0].outcome | Should -Be 'failed'
        $run.text | Should -Match 'Unable to contact the server'
    }
}

Describe 'New-UserMailbox: names in addresses' {
    It "an apostrophe is doubled in the X400 filter" {
        $run = Invoke-Mailbox '-username pobrien' -people @(New-MailUser "O'Brien, Pat" 'pobrien' 'Pat' "O'Brien")
        $run.exit | Should -Be 0 -Because $run.text
        @($run.reads | Where-Object { $_ -like "Get-Recipient -Filter *S=O''Brien;*" }).Count | Should -BeGreaterOrEqual 1
    }

    It "'Muñoz, José María Christopher' gets S=Munoz;G=Jose Maria Chris (accents dropped, capitals kept, G cut to 16) and j.munoz" {
        $run = Invoke-Mailbox '-username munoz1' -people @(New-MailUser 'Muñoz, José María Christopher' 'munoz1' 'José María Christopher' 'Muñoz')
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -Contain "Set-Mailbox CN=Muñoz\, José María Christopher,$hq01 addresses=SMTP:j.munoz@example.test|$(& $x400 'Munoz' 'Jose Maria Chris')"
    }

    It 'a 42-character surname is cut to 40, and to 39 plus its number on a collision; an underscore is dropped from G' {
        $surname = 'Abcdefghijklmnopqrstuvwxyz Abcdefghijklmno'
        $long = New-MailUser "$surname, Jo_Ann" 'long1' 'Jo_Ann' $surname
        $run = Invoke-Mailbox '-username long1' @{ taken = @((& $x400 $surname.Substring(0, 40) 'JoAnn')) } -people @($long)
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -Contain "Set-Mailbox $($long.DistinguishedName) addresses=SMTP:j.abcdefghijklmno@example.test|$(& $x400 ($surname.Substring(0, 39) + '2') 'JoAnn')"
        @($run.reads | Where-Object { $_ -like "Get-Recipient -Filter *S=$($surname.Substring(0, 40));G=JoAnn;*" }).Count | Should -BeGreaterOrEqual 1
    }

    It "a typed SMTP local part spells out ß as the template does ('Strauß' gives strauss, not strau)" {
        $taken = @('j.doe@example.test', 'j.doe2@example.test', 'j.doe3@example.test', 'j.doe4@example.test', 'j.doe5@example.test')
        $run = Invoke-Mailbox '-username jdoe1' @{ taken = $taken } -answers @('Strauß')
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -Contain "Set-Mailbox $doeDN addresses=SMTP:strauss@example.test|$(& $x400 'Doe' 'John')"
    }
}

Describe 'New-UserMailbox: -WhatIf' {
    It '-WhatIf: no Exchange change (its proxies ignore -WhatIf on their own); recorded as created with the planned addresses; a padded username is trimmed' {
        $run = Invoke-Mailbox '-username " jdoe1 " -WhatIf'
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -HaveCount 0
        $run.text | Should -Match 'What if: .*Create mailbox \(j\.doe@example\.test'
        $run.record.whatIf | Should -BeTrue
        $run.record.items[0].outcome | Should -Be 'created'
        $run.record.items[0].smtp | Should -Be 'j.doe@example.test'
        $run.record.items[0].username | Should -Be 'jdoe1'
    }

    It '-WhatIf: a missing X400 is not added, only recorded' {
        $noX400 = @{ RecipientType = 'UserMailbox'; PrimarySmtpAddress = 'john.doe@example.test'; Database = 'HQ-DB-01'; EmailAddresses = @('SMTP:john.doe@example.test') }
        $run = Invoke-Mailbox '-username jdoe1 -WhatIf' @{ recipients = @{ $doeDN = $noX400 }; taken = @('john.doe@example.test') }
        $run.calls | Should -HaveCount 0
        $run.text | Should -Match 'What if: .*Add X400'
        $run.record.items[0].outcome | Should -Be 'x400Added'
    }

    It '-WhatIf session-wide (powershell -File, VS Code): the Exchange commands still import (Set-Item obeys the preference), nothing is created' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'New-UserMailbox' -arguments '-username jdoe1 -WhatIf' -state @{ objects = @($doe); exchange = @{} } -sessionWhatIf
        $record = @($run.records | Where-Object { $_.script -eq 'New-UserMailbox' })[0]
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -HaveCount 0
        $run.text | Should -Not -Match 'did not provide|Set Item'
        $record.whatIf | Should -BeTrue
        $record.items[0].outcome | Should -Be 'created'
    }
}

Describe 'New-UserMailbox: existing recipients' {
    It 'a mailbox with an X400: skipped, nothing changed, nothing asked (the j.doe2 bug)' {
        $withX400 = @{ RecipientType = 'UserMailbox'; PrimarySmtpAddress = 'j.doe@example.test'; Database = 'HQ-DB-01'; EmailAddresses = @('SMTP:j.doe@example.test', (& $x400 'Doe' 'John')) }
        $run = Invoke-Mailbox '-username jdoe1' @{ recipients = @{ $doeDN = $withX400 }; taken = @('j.doe@example.test', (& $x400 'Doe' 'John')) }
        $run.exit | Should -Be 0
        $run.calls | Should -HaveCount 0
        $run.record.items[0].outcome | Should -Be 'skipped'
        $run.text | Should -Match 'SKIPPED .*already has a mailbox'
        $run.text | Should -Not -Match 'PROMPTED'
    }

    It 'a mailbox without an X400: only the X400 is added, other addresses untouched; recorded as x400Added with its existing primary' {
        $noX400 = @{ RecipientType = 'UserMailbox'; PrimarySmtpAddress = 'john.doe@example.test'; Database = 'HQ-DB-01'; EmailAddresses = @('SMTP:john.doe@example.test', 'smtp:jd@example.test') }
        $run = Invoke-Mailbox '-username jdoe1' @{ recipients = @{ $doeDN = $noX400 }; taken = @('john.doe@example.test') }
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -Be @("Set-Mailbox $doeDN add=$(& $x400 'Doe' 'John')")
        $run.record.items[0].outcome | Should -Be 'x400Added'
        $run.record.items[0].smtp | Should -Be 'john.doe@example.test'
        $run.record.counts.x400Added | Should -Be 1
    }

    It 'a recipient that is not a mailbox: skipped and named' {
        $mailUser = @{ RecipientType = 'MailUser'; PrimarySmtpAddress = 'jd@elsewhere.com'; EmailAddresses = @('SMTP:jd@elsewhere.com') }
        $run = Invoke-Mailbox '-username jdoe1' @{ recipients = @{ $doeDN = $mailUser } }
        $run.exit | Should -Be 0
        $run.calls | Should -HaveCount 0
        $run.text | Should -Match 'already a MailUser'
    }
}

Describe 'New-UserMailbox: -quiet and the prompt' {
    It '-quiet: no banner, no Summary header, no key press; a comma list in one -username value is split; inputs.quiet recorded' {
        $run = Invoke-Mailbox "-username 'jdoe1,amann4' -quiet" -people @($doe, (New-MailUser 'Mann, Ann' 'amann4' 'Ann' 'Mann'))
        $run.exit | Should -Be 0 -Because $run.text
        @($run.record.items) | Should -HaveCount 2
        @($run.record.items | Where-Object outcome -eq 'created') | Should -HaveCount 2
        $run.text | Should -Not -Match 'Script  :'
        $run.text | Should -Not -Match '-+ Summary -+'
        $run.text | Should -Match 'Requested 2 \| Created 2'
        $run.text | Should -Not -Match 'Press any key'
        $run.record.inputs.quiet | Should -BeTrue
    }

    It 'without -quiet: the banner and Summary header as before; inputs.quiet false' {
        $run = Invoke-Mailbox '-username jdoe1'
        $run.text | Should -Match 'Script  :'
        $run.text | Should -Match '-+ Summary -+'
        $run.record.inputs.quiet | Should -BeFalse
    }

    It 'a run with no names still leaves a record (written at the start)' {
        $run = Invoke-Mailbox '' -answers @('exit')
        $run.exit | Should -Be 0 -Because $run.text
        $run.record.result | Should -Be 'success'
        @($run.record.items) | Should -HaveCount 0
        $run.record.sites[0] | Should -Be 'HQ'
    }

    It 'the prompt: connects before the first prompt, no "imported:" line; the how-to line shows on the first prompt only' {
        $run = Invoke-Mailbox '' -answers @('jdoe1', 'exit')
        $run.exit | Should -Be 0 -Because $run.text
        $connectAt = $run.text.IndexOf('Connecting to')
        $connectAt | Should -BeGreaterOrEqual 0
        $run.text.IndexOf('Username(s) of the existing') | Should -BeGreaterThan $connectAt
        $run.text | Should -Not -Match 'imported:'
        $run.record.items[0].outcome | Should -Be 'created'
        [regex]::Matches($run.text, 'Username\(s\) of the existing').Count | Should -Be 2
        [regex]::Matches($run.text, 'Several at once is fine').Count | Should -Be 1
    }
}

Describe 'New-UserMailbox: connecting to Exchange' {
    It 'a command the RBAC roles leave out stops the run before any name is asked for, and is recorded' {
        $run = Invoke-Mailbox '' @{ missing = @('Enable-Mailbox') } -answers @('jdoe1', 'exit')
        $run.exit | Should -Be 1
        $run.text | Should -Match 'did not provide: Enable-Mailbox'
        $run.text | Should -Not -Match 'Username\(s\) of the existing'
        $run.calls | Should -HaveCount 0
        $run.record.result | Should -Be 'failed'
        $run.record.error.message | Should -Match 'did not provide: Enable-Mailbox'
        @($run.record.items) | Should -HaveCount 0
    }

    It 'a variable clash during the import is explained: which variable, that this window holds it, how to clear it' {
        $run = Invoke-Mailbox '' @{ clash = $true } -answers @('jdoe1')
        $run.exit | Should -Be 1
        $run.text | Should -Match "This PowerShell window holds a variable \`$to \(value ''\)"
        $run.text | Should -Match 'Remove-Variable to -Scope Global'
        $run.text | Should -Not -Match 'Username\(s\) of the existing'
        $run.record.result | Should -Be 'failed'
        $run.record.error.cause | Should -Match 'attribute cannot be added'
    }
}
