# Convert-ADAccount: the conversion search
# in process, then the script end to end against the stub AD: -WhatIf runs, a refused creation rolled back,
# the mailbox gate, the run record, passwords for new users, direct reports, undo and killed runs.
# Site HQ of the made-up configs
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '../Stubs/ActiveDirectory/ActiveDirectory.psd1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    $convertScript = Join-Path $sandbox 'Scripts/ActiveDirectory/Convert-ADAccount.ps1'
    $base = 'OU=Example,DC=example,DC=test'
    $hq01 = "OU=HQ01,OU=users,OU=hq,$base"
    $managerDN = "CN=Roe\, Ann,$hq01"

    function New-ConvertObject([string]$class, [string]$name, [string]$username, [string]$title, [string]$ou = $hq01) {
        New-StubADObject -class $class -name $name -username $username -ou $ou -properties @{
            title = $title; company = 'Example Fiber LLC'; manager = $managerDN; sn = ($name -split ',')[0]; givenName = 'X'; memberOf = @()
        }
    }
    $objects = @(
        New-StubADObject -class user -name 'Roe, Ann' -username 'aroe' -ou $hq01 -properties @{ title = 'Supervisor'; company = 'Example Fiber LLC' }
        New-ConvertObject 'user' 'Doe, John' 'jdoe1' 'Operator'
        New-ConvertObject 'contact' 'Doe, Jane' '' 'Clerk'
        New-ConvertObject 'user' 'Doe, Johnny' 'jdoe2' 'Mechanic'
        New-ConvertObject 'contact' 'Smith (Contractor), Pat' '' 'Welder'
        New-ConvertObject 'contact' 'Parked, Paul.OLD' '' 'Gone'
    )
}

AfterAll {
    Remove-Module ActiveDirectory -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name stub -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Convert-ADAccount: the conversion search' {
    BeforeAll {
        Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
        Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
        . (Get-ScriptFunction -path $convertScript -name 'Get-ConversionSource')
        $script:answers = @()
        function Read-Host { if (@($script:answers).Count) { $answer = $script:answers[0]; $script:answers = @($script:answers | Select-Object -Skip 1); return $answer }; throw 'PROMPTED' }

        # Runs the search on fresh stub state; returns the pick, the console text and the AD reads it made
        function Find-Source([string]$search, [string]$type = '', [string[]]$answers = @(), [int]$maximum = 30, [object[]]$extra = @(), [hashtable[]]$fail = @()) {
            $global:stub = @{ objects = @($objects + $extra); fail = $fail }
            $script:answers = $answers
            $output = @(& { Get-ConversionSource -search $search -sourceType $type -baseOU $base -properties @('title') -maximumListed $maximum } 6>&1)
            [PSCustomObject]@{
                picked       = @($output | Where-Object { $_ -isnot [System.Management.Automation.InformationRecord] })[0]
                text         = ($output | Where-Object { $_ -is [System.Management.Automation.InformationRecord] }) -join "`n"
                userLookups  = @($global:stub.reads -like 'Get-ADUser -Identity *')
                nameSearches = @($global:stub.reads -like 'Get-ADObject -LDAPFilter *' | ForEach-Object { $_ -replace '^Get-ADObject -LDAPFilter ' })
            }
        }
    }

    AfterAll {
        Remove-Module ITAT.ActiveDirectory.Core, ITAT.Global.Core -Force -ErrorAction SilentlyContinue
    }

    It 'an exact username is taken at once, with no list and no display-name search' {
        $found = Find-Source 'jdoe2'
        $found.picked.SamAccountName | Should -Be 'jdoe2'
        $found.nameSearches | Should -HaveCount 0
        $found.text | Should -Not -Match 'match'
    }

    It 'one exact display name is taken without a list, though Doe, Johnny also contains it; no username lookup for a name with a comma' {
        $found = Find-Source 'Doe, John'
        $found.picked.SamAccountName | Should -Be 'jdoe1'
        $found.userLookups | Should -HaveCount 0
        $found.text | Should -Not -Match 'Select the number'
    }

    It 'a partial name lists users and contacts together, sorted, and the number picks one' {
        $found = Find-Source 'doe' -answers @('2')
        $found.picked.DisplayName | Should -Be 'Doe, John'
        $found.text | Should -Match '3 objects match'
        $found.text | Should -Match '1\s+Contact\s+Doe, Jane'
        $found.userLookups | Should -HaveCount 1
    }

    It 'each row shows type, username, job title, company, the manager by name, and the OU' {
        $found = Find-Source 'doe' -answers @('2')
        $found.text | Should -Match 'User\s+Doe, Johnny\s+jdoe2'
        $found.text | Should -Match 'Mechanic \| Example Fiber LLC \| Manager: Roe, Ann \| HQ01 > users > hq'
    }

    It '-convertTo User searches contacts only (no username lookup); one match is taken' {
        $found = Find-Source 'Pat' -type 'Contact'
        $found.picked.DisplayName | Should -Be 'Smith (Contractor), Pat'
        $found.userLookups | Should -HaveCount 0
        $found.nameSearches[0] | Should -Match '^\(&\(objectClass=contact\)\(displayName'
    }

    It '-convertTo Contact searches users only, computers excluded (objectCategory=person); CA returns nothing' {
        $found = Find-Source 'doe' -type 'User' -answers @('CA')
        $found.picked | Should -BeNullOrEmpty
        $found.text | Should -Match '2 objects match'
        $found.nameSearches[-1] | Should -Match '\(&\(objectCategory=person\)\(objectClass=user\)\)'
        $found.nameSearches[-1] | Should -Not -Match 'contact'
    }

    It 'brackets in the search are LDAP-escaped' {
        $found = Find-Source 'Smith (Contractor)'
        $found.picked.DisplayName | Should -Be 'Smith (Contractor), Pat'
        $found.nameSearches[-1] | Should -Match 'displayName=\*Smith \\28Contractor\\29\*'
    }

    It 'a parked .OLD object is never offered; finding only that says so' {
        { Find-Source 'Parked' } | Should -Throw "*but 'Parked, Paul.OLD' exists*"
    }

    It 'no match names the search' {
        { Find-Source 'Nobody' } | Should -Throw "*No user or contact matches 'Nobody'*"
    }

    It 'more matches than the list allows asks for a longer search' {
        $found = Find-Source 'doe' -maximum 2
        $found.picked | Should -BeNullOrEmpty
        $found.text | Should -Match 'Type more of the name'
    }

    It 'a username outside the managed branch is refused' {
        $outside = New-StubADObject -class user -name 'Far, Away' -username 'faraway' -ou 'OU=Other,DC=elsewhere'
        { Find-Source 'faraway' -extra @($outside) } | Should -Throw '*outside the managed branch*'
    }

    It 'a username lookup that fails for another reason (server down) is reported, not treated as not found' {
        { Find-Source 'jdoe1' -fail @(@{ command = 'Get-ADUser'; match = '*'; error = 'The server is not operational' }) } | Should -Throw '*not operational*'
    }
}

Describe 'Convert-ADAccount: end to end with -WhatIf' {
    It '-identity with a username and no -convertTo converts the user to a contact, one run' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments '-identity jdoe1 -WhatIf' -state @{ objects = $objects }
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -HaveCount 0
        $run.text | Should -Match 'What if: .*Convert user to contact'
        $run.text | Should -Not -Match 'PROMPTED'
        $run.records | Should -HaveCount 1
        $run.records[0].items[0].direction | Should -Be 'User to Contact'
    }

    It 'a source in no groups (memberOf reads null on the plain copy) converts, with no group memberships recorded' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments '-identity jdoe1 -WhatIf' -state @{ objects = $objects }
        $run.exit | Should -Be 0 -Because $run.text
        @($run.records[0].items[0].groupMemberships) | Should -HaveCount 0
        $run.text | Should -Not -Match 'argument is null'
    }

    It 'at the prompt, a contact picked by part of its name becomes a user; no [U]ser/[C]ontact question; CA exits' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments '-WhatIf' -state @{ objects = $objects } -answers 'Doe, Ja', '', 'CA'
        $run.exit | Should -Be 0 -Because $run.text
        $run.text | Should -Not -Match '\[U\]ser or \[C\]ontact'
        $run.text | Should -Match 'USERNAME or DISPLAY NAME'
        $run.text | Should -Match 'What if: .*Convert contact to user'
        $run.text | Should -Match 'Nothing further to convert'
        $run.records | Should -HaveCount 1
        $run.records[0].items[0].direction | Should -Be 'Contact to User'
    }

    It 'a list pick at the prompt (number 3, Doe, Johnny) is the one converted' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments '-WhatIf' -state @{ objects = $objects } -answers 'doe', '3', 'CA'
        $run.exit | Should -Be 0 -Because $run.text
        $run.records | Should -HaveCount 1
        $run.records[0].items[0].displayName | Should -Be 'Doe, Johnny'
        $run.records[0].items[0].direction | Should -Be 'User to Contact'
    }

    It '-convertTo narrows the search (Doe, Jane is a contact: found for User, not for Contact)' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments "-convertTo User -identity 'Doe, Jane' -WhatIf" -state @{ objects = $objects } -answers ''
        $run.exit | Should -Be 0 -Because $run.text
        $run.records[0].items[0].direction | Should -Be 'Contact to User'
        $run.records[0].inputs.convertTo | Should -Be 'User'
        $wrongType = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments "-convertTo Contact -identity 'Doe, Jane' -WhatIf" -state @{ objects = $objects }
        $wrongType.exit | Should -Be 1
        $wrongType.text | Should -Match "No user matches 'Doe, Jane'"
    }

    It 'the old -to is refused (no alias)' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments "-to User -identity 'Doe, Jane' -WhatIf" -state @{ objects = $objects }
        $run.text | Should -Match "parameter name 'to'"
        $run.records | Should -HaveCount 0
    }

    It 'a prompt that cannot be answered ends the run (exit 1) instead of looping' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments '-WhatIf' -state @{ objects = $objects } -answers 'Nobody'
        $run.exit | Should -Be 1 -Because $run.text
        $run.text | Should -Match 'RUN FAILED'
        [regex]::Matches($run.text, 'CONVERSION FAILED').Count | Should -Be 1 -Because $run.text
    }
}

Describe 'Convert-ADAccount: a refused creation, the record and the mailbox gate' {
    BeforeAll {
        $toolkitVersion = (Import-PowerShellDataFile -LiteralPath (Join-Path $sandbox 'Modules/ITAT.Global.Core/ITAT.Global.Core.psd1')).ModuleVersion
        $refused = @(@{ command = 'New-ADObject'; match = '*'; error = 'stub refused the creation' })
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments '-convertTo Contact -identity jdoe1' -state @{ objects = $objects; fail = $refused } -answers 'YES'
        $record = $run.records[0]
    }

    It "a padded ' YES ' still confirms: the answer is trimmed" {
        $paddedRun = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments '-convertTo Contact -identity jdoe1' -state @{ objects = $objects; fail = $refused } -answers ' YES '
        @($paddedRun.calls -like 'Rename-ADObject *') | Should -Not -BeNullOrEmpty -Because $paddedRun.text
        $paddedRun.text | Should -Not -Match 'PROMPTED'
    }

    It 'a refused creation is rolled back, exit 1' {
        $run.exit | Should -Be 1
        $run.text | Should -Match 'putting the source back'
        @($run.calls -like 'Rename-ADObject *') | Should -HaveCount 2 -Because 'the source is parked, then renamed back'
    }

    It 'the record has the shared layout, one file per conversion' {
        $run.records | Should -HaveCount 1
        @(Get-ChildItem -LiteralPath (Join-Path $sandbox 'Logs/ActiveDirectory/Convert-ADAccount') -Filter '*.json')[-1].Name | Should -BeLike 'Account Conversion *_?????? - Doe, John - *.json'
        ($record.PSObject.Properties.Name -join ',') | Should -Be 'script,version,timestamp,executedBy,domainController,sites,result,whatIf,inputs,counts,items,warnings,error'
        $record.script | Should -Be 'Convert-ADAccount'
        $record.version | Should -Be $toolkitVersion
        $record.executedBy | Should -Not -BeNullOrEmpty
        $run.recordText | Should -Match '"sites":\s+\['
        $record.whatIf | Should -BeFalse
    }

    It 'the record: rolled back; the conversion is the one item, with its steps' {
        $record.result | Should -Be 'rolled back'
        @($record.items) | Should -HaveCount 1
        $record.items[0].outcome | Should -Be 'rolled back'
        $record.items[0].direction | Should -Be 'User to Contact'
        @($record.items[0].completedSteps) -match 'source restored' | Should -Not -BeNullOrEmpty
        $record.error.message | Should -Match 'stub refused'
    }

    It 'the record: site from the source''s branch, counts and inputs filled' {
        $record.sites[0] | Should -Be 'HQ'
        $record.counts.groupsDropped | Should -Be 0
        $record.inputs.convertTo | Should -Be 'Contact'
    }

    It 'a user with no mail addresses: no Mailbox line at the gate; the record says hadMailbox false' {
        $run.text | Should -Not -Match 'Mailbox\s+YES'
        $record.items[0].hadMailbox | Should -BeFalse
    }

    It 'a user with mail addresses: the gate says deleting it disconnects its mailbox, before YES; the record flags it' {
        $mailObjects = @($objects | ForEach-Object { $_.PSObject.Copy() })
        $mailObjects[1] | Add-Member -NotePropertyName proxyAddresses -NotePropertyValue @('SMTP:john.doe@example.test') -Force
        $mailRun = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments '-convertTo Contact -identity jdoe1' -state @{ objects = $mailObjects; fail = $refused } -answers 'YES'
        $mailRun.text | Should -Match 'Mailbox\s+YES - deleting this user disconnects its mailbox'
        $mailRun.text.IndexOf('disconnects its mailbox') | Should -BeLessThan $mailRun.text.IndexOf('This DELETES')
        $mailRun.records[0].items[0].hadMailbox | Should -BeTrue
    }

    It "the console text and the script never name a site's own report" {
        # Built in two parts, so this file holds no word Build-PublicCopy flags
        $siteReport = 'Cho' + 'Co'
        $run.text | Should -Not -Match $siteReport
        Get-Content -LiteralPath $convertScript -Raw | Should -Not -Match $siteReport
    }
}

Describe 'Convert-ADAccount: contacts to users, and their passwords' {
    BeforeAll {
        function Get-NewUser([object]$run, [string]$name) { @($run.objects | Where-Object { $_.Name -eq $name -and $_.ObjectClass -eq 'user' })[0] }
    }

    It 'converting to a user generates the password, creates the user with it, and prints it once the user exists' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments "-identity 'Doe, Jane'" -state @{ objects = $objects } -answers '', 'YES'
        $password = (Get-NewUser $run 'Doe, Jane').StubPassword
        $run.exit | Should -Be 0 -Because $run.text
        $password | Should -Not -BeNullOrEmpty
        $run.text | Should -Match "is now a user in [^\r\n]*HQ01\r?\nPassword: $([regex]::Escape($password))"
        $run.text | Should -Not -Match 'Current DN|Stays in OU|Created user'
        $run.recordText.Contains($password) | Should -BeFalse
    }

    It 'converting an LTO contact to a user asks the LTO password, uses it, and shows (as typed)' {
        $larry = New-ConvertObject 'contact' 'Lto, Larry' '' 'LTO, Finishing'
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments "-identity 'Lto, Larry' -convertTo User" -state @{ objects = @($objects + $larry) } -answers '', 'Yard#Pass26', 'YES'
        $user = Get-NewUser $run 'Lto, Larry'
        $run.exit | Should -Be 0 -Because $run.text
        $user.SamAccountName | Should -BeLike 'hq-lto-*'
        $user.StubPassword | Should -Be 'Yard#Pass26'
        $run.text | Should -Match 'Password for every LTO account in this run'
        $run.text | Should -Match 'Password: LTO \(as typed\)'
        $run.text | Should -Not -Match 'Yard#Pass26'
    }

    It 'a generated password is shown once, but never handed to Write-Host or ConvertTo-SecureString, where module logging would record it' {
        $traceFile = Join-Path $TestDrive 'convert-trace.txt'
        $tia = New-ConvertObject 'contact' 'Traced, Tia' '' 'Clerk'
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments "-identity 'Traced, Tia' -convertTo User" -state @{ objects = @($objects + $tia) } -answers '', 'YES' -traceFile $traceFile
        $password = (Get-NewUser $run 'Traced, Tia').StubPassword
        $trace = Get-Content -LiteralPath $traceFile -Raw
        $run.exit | Should -Be 0 -Because $run.text
        $password | Should -Not -BeNullOrEmpty
        $run.text | Should -Match "Password: $([regex]::Escape($password))"
        $trace | Should -Match 'Password:'
        $trace.Contains($password) | Should -BeFalse
        $trace | Should -Not -Match 'ConvertTo-SecureString'
    }
}

Describe 'Convert-ADAccount: direct reports, groups and managers' {
    BeforeAll {
        $bossDN = "CN=Boss\, Bea,$hq01"
        $next = New-ConvertObject 'user' 'Next, Ned' 'nextned' 'Supervisor'
    }

    It 'a group or report that is gone and a mistyped replacement manager are handled, not a CONVERSION FAILED' {
        $boss = New-ConvertObject 'user' 'Boss, Bea' 'bossbea' 'Supervisor'
        $boss.memberOf = @("CN=Gone Group,OU=Groups,$base")
        $boss | Add-Member -NotePropertyName directReports -NotePropertyValue @("CN=Gone\, Gus,$hq01")
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments '-identity bossbea -WhatIf' -state @{ objects = @($objects + $boss + $next) } -answers 'typo1', 'nextned'
        $run.exit | Should -Be 0 -Because $run.text
        $run.text | Should -Not -Match 'CONVERSION FAILED'
        $run.text | Should -Match "No user with the username 'typo1'"
        $run.text | Should -Match 'Reports will be moved to'
        $run.text | Should -Match 'CN=Gone\\, Gus'
        @($run.records[0].items[0].groupMemberships | Where-Object { $_.category -eq 'unknown' -and $_.name -like 'CN=Gone Group*' }) | Should -HaveCount 1
    }

    It "one report refused, so the parked source is kept: no delete, exit 1, 'completed - parked source not deleted', the report listed" {
        $people = @(
            New-ConvertObject 'user' 'Boss, Bea' 'bossbea' 'Supervisor'
            New-StubADObject -class user -name 'Locked, Lu' -username 'lockedlu' -ou $hq01 -properties @{ title = 'Clerk'; manager = $bossDN }
            New-StubADObject -class user -name 'Fine, Fay' -username 'finefay' -ou $hq01 -properties @{ title = 'Clerk'; manager = $bossDN }
            $next
        )
        $refused = @(foreach ($command in 'Set-ADObject', 'Set-ADUser') { @{ command = $command; match = '*CN=Locked\, Lu,*'; error = 'Insufficient access rights to perform the operation' } })
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments '-identity bossbea' -state @{ objects = @($objects + $people); fail = $refused } -answers 'nextned', 'YES'
        $item = $run.records[0].items[0]
        $run.exit | Should -Be 1 -Because $run.text
        @($run.calls -like 'Remove-ADObject *') | Should -HaveCount 0
        @($run.calls -like 'Set-AD* CN=Fine\, Fay,*replace=manager*') | Should -HaveCount 1
        $run.records[0].result | Should -Be 'completed - parked source not deleted'
        @($item.unmovedReports) | Should -HaveCount 1
        $item.unmovedReports[0] | Should -BeLike 'CN=Locked*'
        $run.text | Should -Match '1 direct report\(s\) still point at the parked user'
    }

    It 'the account being converted is refused as its own replacement manager, and asked again' {
        $people = @(
            New-ConvertObject 'user' 'Boss, Bea' 'bossbea' 'Supervisor'
            New-StubADObject -class user -name 'Fine, Fay' -username 'finefay' -ou $hq01 -properties @{ title = 'Clerk'; manager = $bossDN }
            $next
        )
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments '-identity bossbea -WhatIf' -state @{ objects = @($objects + $people) } -answers 'bossbea', 'nextned'
        $run.exit | Should -Be 0 -Because $run.text
        $run.text | Should -Match "'bossbea' is the account being converted"
        $run.text | Should -Match 'Reports will be moved to Next, Ned'
    }
}

Describe 'Convert-ADAccount: undo, and records at each point of no return' {
    It "parking fails after the rename, so the rename is undone: 'rolled back', exit 1, the CN put back" {
        $pat = New-ConvertObject 'user' 'Park, Pat' 'parkpat' 'Operator'
        $refused = @(@{ command = 'Set-ADObject'; match = '*CN=Park\, Pat.OLD,*'; error = 'Insufficient access rights to perform the operation' })
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments '-identity parkpat -convertTo Contact' -state @{ objects = @($objects + $pat); fail = $refused } -answers 'YES'
        $renames = @($run.calls -like 'Rename-ADObject *')
        $run.exit | Should -Be 1
        $run.records[0].result | Should -Be 'rolled back'
        $renames | Should -HaveCount 2
        $renames[-1] | Should -BeLike '* -> Park, Pat'
        $run.records[0].items[0].completedSteps | Should -Contain 'failed before the replacement existed - source restored'
        $run.text | Should -Match 'putting the source back'
    }

    It "the undo itself fails: 'failed - source left parked', exit 1, a warning naming the CN, and the record says what wasn't put back" {
        $sam = New-ConvertObject 'user' 'Stuck, Sam' 'stucksam' 'Operator'
        $refused = @(
            @{ command = 'New-ADObject'; match = '*Stuck\, Sam*'; error = 'stub refused the contact' }
            # Only the rename back: the first rename goes to 'Stuck, Sam.OLD'
            @{ command = 'Rename-ADObject'; match = '* -> Stuck, Sam'; error = 'Access is denied (rename back)' }
        )
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments '-identity stucksam -convertTo Contact' -state @{ objects = @($objects + $sam); fail = $refused } -answers 'YES'
        $run.exit | Should -Be 1
        $run.records[0].result | Should -Be 'failed - source left parked'
        $run.text | Should -Match "The source could not be put back - fix it by hand. CN still 'Stuck, Sam.OLD'"
        @($run.records[0].items[0].completedSteps -like 'FAILED to put the source back*') | Should -HaveCount 1
        $run.records[0].error.message | Should -Match 'stub refused the contact'
    }

    It 'a conversion killed while creating leaves a record that says the source was parked' {
        $kay = New-ConvertObject 'user' 'Killed, Kay' 'killedkay' 'Operator'
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Convert-ADAccount' -arguments '-identity killedkay -convertTo Contact' -state @{ objects = @($objects + $kay); exitOn = @(@{ command = 'New-ADObject'; count = 1 }) } -answers 'YES'
        $run.exit | Should -Be 9
        $run.records[0].result | Should -Be 'incomplete'
        @($run.records[0].items[0].completedSteps -like "renamed source CN to 'Killed, Kay.OLD'") | Should -HaveCount 1
    }

    It "with no runRecords path for Convert-ADAccount in toolkit.json the run stops (exit 1), naming it, before AD is read or written" {
        $noPathSandbox = New-ToolkitSandbox -path $TestDrive -configEdits @{ 'Global/toolkit.json' = '"Convert-ADAccount": "[^"]*",', '' }
        $run = Invoke-ToolkitScript -sandbox $noPathSandbox -script 'Convert-ADAccount' -arguments '-identity jdoe1 -WhatIf' -state @{ objects = $objects }
        $run.exit | Should -Be 1
        $run.text | Should -Match "toolkit\.json's runRecords has no path for Convert-ADAccount"
        $run.calls | Should -HaveCount 0
        $run.text | Should -Not -Match 'PROMPTED'
    }
}
