# Update-ADEmployee: the script end to end against the stub AD,
# one Describe per feature, on site HQ of the made-up configs. A run that needs a config changed gets a
# sandbox of its own (-configEdits). The manager-search and empty-Updates-folder tests run in process
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '../Stubs/ActiveDirectory/ActiveDirectory.psd1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    $updateScript = Join-Path $sandbox 'Scripts/ActiveDirectory/Update-ADEmployee.ps1'
    $base = 'OU=Example,DC=example,DC=test'
    $hqUsers = "OU=users,OU=hq,$base"
    $hq01 = "OU=HQ01,$hqUsers"
    $lineOne = "OU=line 1,OU=production,$hq01"
    $managerDN = "CN=Roe\, Ann,$hq01"

    function New-Person([string]$name, [string]$username, [string]$title, [string]$ou = $hq01, [hashtable]$more = @{}) {
        $properties = @{ title = $title; company = 'Example Fiber LLC'; manager = $managerDN }
        foreach ($key in $more.Keys) { $properties[$key] = $more[$key] }
        New-StubADObject -class user -name $name -username $username -ou $ou -properties $properties
    }
    $objects = @(
        New-StubADObject -class organizationalUnit -name 'HQ01' -ou $hqUsers
        New-StubADObject -class organizationalUnit -name 'HQ02' -ou $hqUsers
        New-StubADObject -class organizationalUnit -name 'production' -ou $hq01
        New-StubADObject -class organizationalUnit -name 'line 1' -ou "OU=production,$hq01"
        New-StubADObject -class user -name 'Roe, Ann' -username 'aroe' -ou $hq01 -properties @{ title = 'Shift Leader'; company = 'Example Fiber LLC' }
        New-Person 'Doe, John' 'jdoe1' 'Operator'
        New-Person 'Doe, Johnny' 'jdoe2' 'Mechanic'
        New-Person 'Gone, Greg' 'ggone' 'Technician, Maintenance' -more @{ description = 'No longer employed (1/30/2026)' }
    )

    # A sheet in a sandbox's Updates folder, picked with -sheet {name}
    function Set-Sheet([string]$name, [string]$text, [string]$root = $sandbox) {
        $folder = Join-Path $root 'Data/ActiveDirectory/Updates'
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $folder "$name.csv") $text
    }
    function Invoke-Update([string]$arguments, [string[]]$answers = @(), [object[]]$extra = @(), [hashtable]$more = @{}, [string]$root = $sandbox, [string]$traceFile = '') {
        $state = @{ objects = @($objects + $extra) }
        foreach ($key in $more.Keys) { $state[$key] = $more[$key] }
        $run = Invoke-ToolkitScript -sandbox $root -script 'Update-ADEmployee' -arguments $arguments -state $state -answers $answers -traceFile $traceFile
        # Update's own record: a mailbox stand-in writes one too
        $run | Add-Member -NotePropertyName record -NotePropertyValue @($run.records | Where-Object { $_.script -eq 'Update-ADEmployee' })[0] -PassThru
    }
    function Get-Item([object]$record, [string]$employee) { @($record.items | Where-Object { $_.employee -eq $employee })[0] }
    function Get-Change([object]$item, [string]$attribute) { @($item.changes | Where-Object { $_.attribute -eq $attribute })[0] }
    function Get-Created([object]$run, [string]$name) { @($run.objects | Where-Object { $_.Name -eq $name -and $_.ObjectClass -eq 'user' })[0] }
}

AfterAll {
    Remove-Module ActiveDirectory -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name stub -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Update-ADEmployee: generated passwords' {
    BeforeAll {
        Set-Sheet 'new' "Employee,Job Title,Company`n`"Starter, Sam`",Shift Leader,HQ01`n`"Second, Sue`",Shift Leader,HQ01"
        $run = Invoke-Update '-sheet new' 'U', '', ''
        $passwords = @('Starter, Sam', 'Second, Sue' | ForEach-Object { (Get-Created $run $_).StubPassword })
    }

    It 'each new user gets its own generated password, printed after its username' {
        $run.exit | Should -Be 0 -Because $run.text
        @($run.calls -like 'New-ADUser *') | Should -HaveCount 2
        $passwords[0] | Should -Not -BeNullOrEmpty
        $passwords[0] | Should -Not -Be $passwords[1]
        foreach ($password in $passwords) { $run.text | Should -Match "Password for '\S+': $([regex]::Escape($password))" }
        $run.text | Should -Not -Match 'PROMPTED'
    }

    It 'no transcript note and no domain policy line with generated passwords; the record says generate and holds no password' {
        $run.text | Should -Not -Match 'never logged'
        $run.text | Should -Not -Match 'Domain password policy'
        $run.record.inputs.passwordPrompt | Should -Be 'generate'
        foreach ($password in $passwords) { $run.recordText.Contains($password) | Should -BeFalse }
    }

    It 'a domain minimum longer than the profile fails each creation clearly (exit 1), nothing created' {
        $longRun = Invoke-Update '-sheet new' 'U', '', '' -more @{ policy = @{ MinPasswordLength = 14; ComplexityEnabled = $true } }
        $longRun.exit | Should -Be 1 -Because $longRun.text
        @($longRun.calls -like 'New-ADUser *') | Should -HaveCount 0
        $longRun.text | Should -Match 'No generated password met the domain policy'
        $longRun.text | Should -Match 'domain minimum length \(14\)'
    }

    It 'a generated password is shown once, but never handed to Write-Host or ConvertTo-SecureString, where module logging would record it' {
        $traceFile = Join-Path $TestDrive 'update-trace.txt'
        Set-Sheet 'logged' "Employee,Job Title,Company`n`"Logged, Lou`",Shift Leader,HQ01"
        $loggedRun = Invoke-Update '-sheet logged' 'U', '' -traceFile $traceFile
        $password = (Get-Created $loggedRun 'Logged, Lou').StubPassword
        $trace = Get-Content -LiteralPath $traceFile -Raw
        $loggedRun.exit | Should -Be 0 -Because $loggedRun.text
        $password | Should -Not -BeNullOrEmpty
        $loggedRun.text | Should -Match "Password for '[^']+': $([regex]::Escape($password))"
        $trace | Should -Match 'Password for'
        $trace.Contains($password) | Should -BeFalse
        $trace | Should -Not -Match 'ConvertTo-SecureString'
    }
}

Describe 'Update-ADEmployee: -includeAttributes' {
    BeforeAll {
        Set-Sheet 'extra' "Employee,Office,Home Drive,Email Hidden?,Random,Company,Job Title`n`"Doe, John`",Plant 2,H:,true,x,HQ01,Shift Leader`n`"Fresh, Fay`",Plant 3,G:,false,y,HQ01,Shift Leader"
    }

    It 'the existing user gets Office, Home Drive and Email Hidden? (and the stamp); the new user is created with them; Random is reported, not written' {
        $run = Invoke-Update '-sheet extra -includeAttributes' 'U', ''
        $run.exit | Should -Be 0 -Because $run.text
        $setCall = @($run.calls -like 'Set-ADUser CN=Doe\, John,*')[0]
        foreach ($attribute in 'physicalDeliveryOfficeName', 'homeDrive', 'msExchHideFromAddressLists', 'comment') { $setCall | Should -Match "\b$attribute\b" }
        $setCall | Should -Not -Match 'Random'
        $fay = Get-Created $run 'Fresh, Fay'
        $fay.homeDrive | Should -Be 'G:'
        $fay.msExchHideFromAddressLists | Should -BeFalse
        $fay.PSObject.Properties['msExchHideFromAddressLists'] | Should -Not -BeNullOrEmpty
        $run.text | Should -Match 'Not written \(no update entry in attributes.json\): Random'
        @($run.record.warnings | Where-Object { $_.category -eq 'column' }) | Should -HaveCount 1
        $run.record.inputs.includeAttributes | Should -BeTrue
    }

    It 'without the switch they are not written; the columns needing it are listed (Random is not) and recorded' {
        $run = Invoke-Update '-sheet extra -noCreate'
        $run.exit | Should -Be 0 -Because $run.text
        @($run.calls | Where-Object { $_ -match 'homeDrive|physicalDeliveryOfficeName|msExchHide' }) | Should -HaveCount 0
        $run.text | Should -Match 'Not written \(needs -includeAttributes\): Office, Home Drive, Email Hidden\?\.'
        $run.text | Should -Not -Match 'Random'
        @($run.record.warnings | Where-Object { $_.category -eq 'column' }) | Should -HaveCount 1
        $run.record.inputs.includeAttributes | Should -BeFalse
    }

    It 'the Email column is never written, with -includeAttributes too : not on an update, not on a new user; it is listed as having no update entry' {
        Set-Sheet 'email' "Employee,Email,Office,Company,Job Title`n`"Doe, John`",new.doe@example.test,Plant 2,HQ01,Shift Leader`n`"Mail, Mae`",mae@example.test,Plant 3,HQ01,Shift Leader"
        $run = Invoke-Update '-sheet email -includeAttributes' 'U', ''
        $run.exit | Should -Be 0 -Because $run.text
        $setCall = @($run.calls -like 'Set-ADUser CN=Doe\, John,*')[0]
        $setCall | Should -Match '\bphysicalDeliveryOfficeName\b'
        $setCall | Should -Not -Match '\bmail\b'
        $run.calls -join "`n" | Should -Not -Match 'example\.test'
        (Get-Created $run 'Mail, Mae').PSObject.Properties['mail'] | Should -BeNullOrEmpty
        $run.text | Should -Match 'Not written \(no update entry in attributes.json\): Email\.'
    }
}

Describe 'Update-ADEmployee: -WhatIf' {
    It '-WhatIf: nothing written to AD, no password asked; says what it would update and create; the record counts it; a padded -sheet name is trimmed' {
        Set-Sheet 'whatif' "Employee,Job Title,Company`n`"Doe, John`",Electrician,HQ01`n`"New, Person`",Shift Leader,HQ01"
        $run = Invoke-Update '-sheet " whatif " -WhatIf' 'U', ''
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -HaveCount 0
        $run.text | Should -Match 'Using: whatif\.csv'
        $run.text | Should -Match 'What if: .*Update user \(.*title'
        $run.text | Should -Match "What if: .*Create user '\S+' in OU=HQ01"
        $run.text | Should -Not -Match 'PROMPTED'
        $run.record.whatIf | Should -BeTrue
        $run.record.counts.updated | Should -Be 1
        $run.record.counts.created | Should -Be 1
    }
}

Describe 'Update-ADEmployee: job titles and standardizations on or off' {
    BeforeAll {
        Set-Sheet 'titles' "Employee,Job Title,Company`n`"Doe, John`",Lube Tech,HQ01`n`"Doe, Johnny`",Wizard,HQ01`n`"Gone, Greg`",Electrician,HQ01`n`"Brand, New`",Wizard,HQ01"
        $titleRun = Invoke-Update '-sheet titles' 'U', ''
        $writeSandbox = New-ToolkitSandbox -path $TestDrive -configEdits @{ 'ActiveDirectory/employeeStandardizations.json' = '"onUnknown": "hold"', '"onUnknown": "write"' }
        Set-Sheet 'blanks' "Employee,Job Title,Company`n`"Doe, John`",,HQ01`n`"Brand, Blank`",,HQ01"
        Set-Sheet 'blanks' "Employee,Job Title,Company`n`"Doe, John`",,HQ01`n`"Brand, Blank`",,HQ01" -root $writeSandbox
        Set-Sheet 'nostandards' "Employee,Job Title,Company,DEPT`n`"Doe, John`",Lube Tech,HQ01,`n`"Brand, New`",Wizard,HQ01,`"production, line 1`""
        $switchRun = Invoke-Update '-sheet nostandards -ignoreStandards' 'U', ''
    }

    It "'Lube Tech' is written as 'Technician, Lubrication' with its description, and the console says so" {
        $doe = Get-Item $titleRun.record 'Doe, John'
        (Get-Change $doe 'title').new | Should -Be 'Technician, Lubrication'
        (Get-Change $doe 'description').new | Should -Be 'Lubricate the assigned equipment'
        $titleRun.text | Should -Match "Job title 'Lube Tech' read as 'Technician, Lubrication'"
    }

    It 'an unknown title holds the row (no update) and the new person (no creation); listed once with its row count, and recorded' {
        (Get-Item $titleRun.record 'Doe, Johnny').outcome | Should -Be 'skipped'
        (Get-Item $titleRun.record 'Doe, Johnny').detail | Should -Match "held: job title 'Wizard'"
        (Get-Item $titleRun.record 'Brand, New').detail | Should -Match 'held'
        @($titleRun.calls -like 'New-ADUser *') | Should -HaveCount 0
        @($titleRun.calls -like 'Set-ADUser *') | Should -HaveCount 2
        $titleRun.text | Should -Match "Not in employeeStandardizations.json: job title HQ 'Wizard' \(2 rows\)"
        @($titleRun.record.warnings | Where-Object { $_.category -eq 'employeeStandardizations' }) | Should -HaveCount 1
    }

    It "a protected description ('No longer employed ...') is kept; the title still changes" {
        $greg = Get-Item $titleRun.record 'Gone, Greg'
        (Get-Change $greg 'title').new | Should -Be 'Electrician'
        Get-Change $greg 'description' | Should -BeNullOrEmpty
    }

    It "with no Company column, the site comes from the account's OU" {
        Set-Sheet 'nocompanytitle' "Employee,Job Title`n`"Doe, John`",lube tech"
        $run = Invoke-Update '-sheet nocompanytitle -noCreate'
        (Get-Change $run.record.items[0] 'title').new | Should -Be 'Technician, Lubrication'
    }

    It "onUnknown 'write' writes the title as sent, without a description, and flags it" {
        Set-Sheet 'wizard' "Employee,Job Title,Company`n`"Doe, Johnny`",Wizard,HQ01" -root $writeSandbox
        $run = Invoke-Update '-sheet wizard -noCreate' -root $writeSandbox
        $run.record.items[0].outcome | Should -Be 'updated'
        (Get-Change $run.record.items[0] 'title').new | Should -Be 'Wizard'
        Get-Change $run.record.items[0] 'description' | Should -BeNullOrEmpty
        $run.text | Should -Match 'Written as sent'
    }

    It 'a new person with no job title is held, not offered for creation; an existing account with a blank title is untouched' {
        $run = Invoke-Update '-sheet blanks' 'U', ''
        (Get-Item $run.record 'Brand, Blank').detail | Should -Be 'held: new account with no job title'
        @($run.calls -like 'New-ADUser *') | Should -HaveCount 0
        $run.text | Should -Match 'held\s+Brand, Blank\s+new account with no job title'
        (Get-Item $run.record 'Doe, John').outcome | Should -BeIn @('noChange', 'updated')
        $run.text | Should -Not -Match 'Further Actions'
    }

    It "with onUnknown 'write' the new person is created without a title, and flagged" {
        $run = Invoke-Update '-sheet blanks' 'U', '' -root $writeSandbox
        @($run.calls -like 'New-ADUser *') | Should -HaveCount 1
        @($run.record.warnings | Where-Object { $_.item -eq 'Brand, Blank' -and $_.category -eq 'jobTitle' }) | Should -HaveCount 1
    }

    It 'a new person with no company code (blank, or no Company column) or an unknown one is held in the update pass, not offered for creation' {
        Set-Sheet 'nocompany' "Employee,Job Title,Company`n`"Account, Test`",jask,`n`"Code, Bad`",Shift Leader,ZZ99"
        Set-Sheet 'nocompanycolumn' "Employee,Job Title`n`"Account, Test`",jask"
        $run = Invoke-Update '-sheet nocompany' 'U', ''
        $noColumn = Invoke-Update '-sheet nocompanycolumn' 'U', ''
        $run.text | Should -Match 'held\s+Account, Test\s+no company code, so no site or OU'
        $run.text | Should -Match "held\s+Code, Bad\s+company code 'ZZ99' has no OU in environment.json"
        (Get-Item $run.record 'Account, Test').detail | Should -BeLike 'held: no company code*'
        $run.text | Should -Not -Match 'Create \(U\)ser'
        @($run.calls -like 'New-*') | Should -HaveCount 0
        $noColumn.text | Should -Match 'held\s+Account, Test\s+no company code'
        $noColumn.text | Should -Not -Match 'Create \(U\)ser'
    }

    It '-ignoreStandards writes titles as sent with no description, creates the unknown title in the company OU, and says nothing about it' {
        $doe = Get-Item $switchRun.record 'Doe, John'
        $switchRun.exit | Should -Be 0 -Because $switchRun.text
        (Get-Change $doe 'title').new | Should -Be 'Lube Tech'
        Get-Change $doe 'description' | Should -BeNullOrEmpty
        @($switchRun.calls -like "New-ADUser CN=Brand\, New,$hq01 *") | Should -HaveCount 1
        $switchRun.text | Should -Not -Match "employeeStandardizations|Job title '|held"
        @($switchRun.record.warnings | Where-Object { $_.category -in @('employeeStandardizations', 'jobTitle') }) | Should -HaveCount 0
    }

    It 'the run record says how standardizations were set: on, off by environment.json, or off by the switch' {
        $offSandbox = New-ToolkitSandbox -path $TestDrive -configEdits @{ 'ActiveDirectory/environment.json' = '"employeeStandardizations": true', '"employeeStandardizations": false' }
        Set-Sheet 'nostandards' "Employee,Job Title,Company,DEPT`n`"Doe, John`",Lube Tech,HQ01,`n`"Brand, New`",Wizard,HQ01,`"production, line 1`"" -root $offSandbox
        $toggleRun = Invoke-Update '-sheet nostandards' 'U', '' -root $offSandbox
        $titleRun.record.inputs.standardizations | Should -Be 'on'
        $switchRun.record.inputs.standardizations | Should -Be 'off (-ignoreStandards)'
        $toggleRun.exit | Should -Be 0 -Because $toggleRun.text
        $toggleRun.record.inputs.standardizations | Should -Be 'off (environment.json)'
        @($toggleRun.calls -like "New-ADUser CN=Brand\, New,$hq01 *") | Should -HaveCount 1
    }

    It 'switched on with no employeeStandardizations.json, the run stops (exit 1) before anything changes, and says how to proceed' {
        $noFileSandbox = New-ToolkitSandbox -path $TestDrive
        Remove-Item -LiteralPath (Join-Path $noFileSandbox 'Configurations/ActiveDirectory/employeeStandardizations.json')
        Set-Sheet 'nofile' "Employee,Job Title,Company`n`"Doe, John`",Lube Tech,HQ01" -root $noFileSandbox
        $noFileRun = Invoke-Update '-sheet nofile' 'U', '' -root $noFileSandbox
        $noFileRun.exit | Should -Be 1
        $noFileRun.calls -match '^(Set|New|Move|Rename)-AD' | Should -BeNullOrEmpty
        $noFileRun.text | Should -Match 'no employeeStandardizations.json was found. Turn them off to proceed'
    }

    It "an account holding 'technician, lubrication' gets the standard 'Technician, Lubrication' written (a change of case only)" {
        Set-Sheet 'case' "Employee,Job Title,Company`n`"Case, Cal`",Lube Tech,HQ01"
        $run = Invoke-Update '-sheet case' -extra @(New-Person 'Case, Cal' 'ccal' 'technician, lubrication')
        $cal = Get-Item $run.record 'Case, Cal'
        $run.exit | Should -Be 0 -Because $run.text
        $cal.outcome | Should -Be 'updated'
        (Get-Change $cal 'title').new | Should -BeExactly 'Technician, Lubrication'
    }
}

Describe 'Update-ADEmployee: department OUs and moves on update' {
    It 'a new account goes to its department OU (DEPT read as Department, any case); no department keeps the company OU with a warning; an unknown department holds the row' {
        Set-Sheet 'places' "Employee,Job Title,Company,DEPT`n`"Placed, Paula`",Shift Leader,HQ01,`"production,  line 1`"`n`"Stray, Sam`",Shift Leader,HQ01,Maint`n`"Plain, Pat`",Shift Leader,HQ01,"
        $run = Invoke-Update '-sheet places' 'U', '', ''
        $run.exit | Should -Be 0 -Because $run.text
        @($run.calls -like "New-ADUser CN=Placed\, Paula,$lineOne *") | Should -HaveCount 1
        @($run.calls -like "New-ADUser CN=Plain\, Pat,$hq01 *") | Should -HaveCount 1
        @($run.calls -like 'New-ADUser *') | Should -HaveCount 2
        (Get-Item $run.record 'Stray, Sam').detail | Should -Match "held: department 'Maint' isn't in employeeStandardizations.json"
        @($run.record.warnings | Where-Object { $_.item -eq 'Plain, Pat' -and $_.category -eq 'placement' }) | Should -HaveCount 1
        $run.text | Should -Match "Not in employeeStandardizations.json: department HQ 'Maint' \(1 row\)"
    }

    It 'an updated account outside its department OU is moved there and recorded; disabled, already placed and no-department rows stay; placeUpdatedAccounts false moves nobody' {
        $people = @(
            New-Person 'Mover, Max' 'mover1' 'Shift Leader'
            New-Person 'Off, Olive' 'off1' 'Shift Leader' -more @{ Enabled = $false }
            New-Person 'Fixed, Fay' 'fixed1' 'Shift Leader' $lineOne
            New-Person 'Still, Stan' 'still1' 'Shift Leader'
        )
        Set-Sheet 'moves' "Employee,Company,DEPT`n`"Mover, Max`",HQ01,`"Production, Line 1`"`n`"Off, Olive`",HQ01,`"Production, Line 1`"`n`"Fixed, Fay`",HQ01,`"Production, Line 1`"`n`"Still, Stan`",HQ01,"
        $run = Invoke-Update '-sheet moves -noCreate' -extra $people
        $noMoveSandbox = New-ToolkitSandbox -path $TestDrive -configEdits @{ 'ActiveDirectory/employeeStandardizations.json' = '"placeUpdatedAccounts": true', '"placeUpdatedAccounts": false' }
        Set-Sheet 'moves' "Employee,Company,DEPT`n`"Mover, Max`",HQ01,`"Production, Line 1`"" -root $noMoveSandbox
        $noMoveRun = Invoke-Update '-sheet moves -noCreate' -extra $people -root $noMoveSandbox
        $max = Get-Item $run.record 'Mover, Max'
        $run.exit | Should -Be 0 -Because $run.text
        @($run.calls -like 'Move-ADObject *') | Should -Be @("Move-ADObject CN=Mover\, Max,$hq01 -> $lineOne")
        $max.placement.outcome | Should -Be 'done'
        $max.placement.to | Should -Be $lineOne
        $run.record.counts.moved | Should -Be 1
        $run.text | Should -Match 'Mover, Max[^\n]*\n\s+moved\s+line 1 > production > HQ01 > users'
        $run.text | Should -Match 'Moved 1'
        $noMoveRun.exit | Should -Be 0 -Because $noMoveRun.text
        @($noMoveRun.calls -like 'Move-ADObject *') | Should -HaveCount 0
        $noMoveRun.record.counts.moved | Should -Be 0
    }
}

Describe 'Update-ADEmployee: mailboxes from the update script' {
    BeforeAll {
        # New-UserMailbox is swapped for a stand-in that logs what it was given, writes a record and exits with
        # the code asked for, so the hand-off is tested without Exchange. Its record's name ends in the username, as the
        # real one's does: Update finds it by that, and an empty USERNAME (Linux) would match any name
        $mailSandbox = New-ToolkitSandbox -path $TestDrive
        $mailboxLog = Join-Path $TestDrive 'mailbox-calls.txt'
        function Set-MailboxStandIn([int]$exitCode) {
            Remove-Item -LiteralPath $mailboxLog -ErrorAction SilentlyContinue
            Set-Content -LiteralPath (Join-Path $mailSandbox 'Scripts/ActiveDirectory/New-UserMailbox.ps1') @"
param([string[]]`$username, [string]`$site, [string]`$domainController, [switch]`$quiet)
Add-Content -LiteralPath '$mailboxLog' "count=`$(@(`$username).Count) names=`$(`$username -join '|') quiet=`$quiet dc=`$domainController"
`$folder = Join-Path (Split-Path -Parent (Split-Path -Parent `$PSScriptRoot)) 'Logs/ActiveDirectory/New-UserMailbox'
New-Item -ItemType Directory -Path `$folder -Force | Out-Null
Set-Content -LiteralPath (Join-Path `$folder "Mailbox Creation fake - `$env:USERNAME.json") '{}'
Write-Host 'FAKE MAILBOX RUN'
exit $exitCode
"@
        }
        function Invoke-MailboxUpdate([string]$arguments, [string[]]$answers, [int]$mailboxExit = 0) {
            Set-MailboxStandIn $mailboxExit
            $run = Invoke-Update $arguments $answers -root $mailSandbox
            $run | Add-Member -NotePropertyName mailboxCalls -NotePropertyValue @(Get-Content -LiteralPath $mailboxLog -ErrorAction SilentlyContinue) -PassThru
        }
        Set-Sheet 'hires' "Employee,Job Title,Company,DEPT`n`"Hire, Hank`",Shift Leader,HQ01,`"Production, Line 1`"`n`"Hire, Hope`",Shift Leader,HQ01,`"Production, Line 1`"" -root $mailSandbox
        $mailRun = Invoke-MailboxUpdate '-sheet hires -mail' @('U', '', '')
        $plainRun = Invoke-MailboxUpdate '-sheet hires' @('U', '', '')
        $contactRun = Invoke-MailboxUpdate '-sheet hires' @('C -mail', 'C')
    }

    It '-mail (alias of -createMailbox) runs New-UserMailbox once, after creation, for every user created, as one -username value, with -quiet and the run''s domain controller; the record keeps the exit code and its record' {
        $created = @('Hire, Hank', 'Hire, Hope' | ForEach-Object { (Get-Created $mailRun $_).SamAccountName })
        $mailRun.exit | Should -Be 0 -Because $mailRun.text
        $created | Should -HaveCount 2
        $mailRun.mailboxCalls | Should -Be @("count=1 names=$($created -join ',') quiet=True dc=127.0.0.1")
        $mailRun.text | Should -Match 'Creating Mailboxes[\s\S]*FAKE MAILBOX RUN[\s\S]*Summary'
        $mailRun.text | Should -Not -Match 'U -mail for mailboxes'
        $mailRun.record.inputs.createMailbox | Should -BeTrue
        @($mailRun.record.inputs.mailboxRun.usernames) -join ',' | Should -Be ($created -join ',')
        $mailRun.record.inputs.mailboxRun.exitCode | Should -Be 0
        $mailRun.record.inputs.mailboxRun.record | Should -BeLike "*Mailbox Creation fake - $env:USERNAME.json"
    }

    It "'U -mail' at the prompt (any case) does the same; plain U makes no mailboxes and records createMailbox false; the prompt shows the hint" {
        $promptRun = Invoke-MailboxUpdate '-sheet hires' @('u -MAIL', '', '')
        $promptRun.exit | Should -Be 0 -Because $promptRun.text
        $promptRun.mailboxCalls | Should -HaveCount 1
        $promptRun.record.inputs.createMailbox | Should -BeTrue
        $promptRun.text | Should -Match 'U -mail for mailboxes'
        $plainRun.exit | Should -Be 0 -Because $plainRun.text
        $plainRun.mailboxCalls | Should -HaveCount 0
        $plainRun.text | Should -Not -Match 'Creating Mailboxes'
        $plainRun.record.inputs.createMailbox | Should -BeFalse
        $plainRun.record.inputs.mailboxRun | Should -BeNullOrEmpty
    }

    It "'C -mail' is refused with a hint and asked again (C then makes contacts, no mailbox); 'S -mail' skips without asking again; an unknown option is refused and asked again" {
        $skipRun = Invoke-MailboxUpdate '-sheet hires' @('S -mail')
        $unknownRun = Invoke-MailboxUpdate '-sheet hires' @('U -mial', 'U -mail', '', '')
        $contactRun.exit | Should -Be 0 -Because $contactRun.text
        $contactRun.text | Should -Match 'Contacts get no mailbox'
        @($contactRun.calls -like 'New-ADObject *') | Should -HaveCount 2
        $contactRun.mailboxCalls | Should -HaveCount 0
        $contactRun.text | Should -Not -Match 'PROMPTED'
        $skipRun.exit | Should -Be 0 -Because $skipRun.text
        $skipRun.text | Should -Match 'Skipping account creation'
        $skipRun.text | Should -Not -Match 'PROMPTED'
        $skipRun.mailboxCalls | Should -HaveCount 0
        @($skipRun.calls -like 'New-*') | Should -HaveCount 0
        $unknownRun.text | Should -Match "Unknown option '-mial'"
        $unknownRun.mailboxCalls | Should -HaveCount 1
    }

    It 'a mailbox run that exits 1 is a warning (console and record, with its record path) and exit 1; the users stay created and the result is unchanged' {
        $failRun = Invoke-MailboxUpdate '-sheet hires -createMailbox' @('U', '', '') 1
        $failRun.exit | Should -Be 1
        # The run's console text on a failure: the stand-in's own errors show there (seen once on 5.1, 12-03)
        $failRun.mailboxCalls | Should -HaveCount 1 -Because $failRun.text
        @($failRun.calls -like 'New-ADUser *') | Should -HaveCount 2
        $failRun.text | Should -Match 'Mailbox creation finished with exit code 1'
        $failRun.record.result | Should -Be 'success'
        @($failRun.record.warnings | Where-Object { $_.category -eq 'mailbox' -and $_.message -like "*Mailbox Creation fake - $env:USERNAME.json" }) | Should -HaveCount 1
        $failRun.record.inputs.mailboxRun.exitCode | Should -Be 1
    }

    It '-mail with C makes contacts and says no mailbox will be made; -WhatIf lists who would get one and runs nothing' {
        $contactParamRun = Invoke-MailboxUpdate '-sheet hires -mail' @('C')
        $whatIfRun = Invoke-MailboxUpdate '-sheet hires -mail -WhatIf' @('U', '', '')
        $contactParamRun.exit | Should -Be 0 -Because $contactParamRun.text
        $contactParamRun.mailboxCalls | Should -HaveCount 0
        $contactParamRun.text | Should -Match 'contacts get no mailbox, so none will be made'
        $whatIfRun.exit | Should -Be 0 -Because $whatIfRun.text
        $whatIfRun.mailboxCalls | Should -HaveCount 0
        $whatIfRun.text | Should -Match 'WhatIf: mailboxes would be created for [^,\r\n]+, [^\r\n]+\.'
        @($whatIfRun.record.inputs.mailboxRun.usernames) | Should -HaveCount 2
        $whatIfRun.record.inputs.mailboxRun.exitCode | Should -BeNullOrEmpty
    }

    It 'the record: a created account keeps the OU it was created in' {
        $createdItems = @($mailRun.record.items | Where-Object outcome -eq 'created')
        $createdItems | Should -HaveCount 2
        @($createdItems | Where-Object { $_.ou -eq $lineOne }) | Should -HaveCount 2
    }

    It 'the clear token: new accounts from a sheet with no clear token get no note (@($null) counted as one)' {
        foreach ($run in $mailRun, $plainRun, $contactRun) { $run.text | Should -Not -Match 'ignored for new account' }
    }
}

Describe 'Update-ADEmployee: the clear token in update sheets' {
    BeforeAll {
        $people = @(
            New-Person 'Clear, Carl' 'clear1' 'Shift Leader' -more @{ mobile = '555-555-0100'; ipPhone = ''; description = 'Lead the shift' }
            New-Person 'Title, Tia' 'title1' 'Shift Leader' -more @{ mobile = ''; ipPhone = ''; description = 'Lead the shift' }
            New-Person 'Same, Sam' 'same1' 'Shift Leader' -more @{ mobile = ''; ipPhone = ''; description = 'Lead the shift' }
        )
        $sheet = "Employee,Mobile,Extension,Job Title,Company`n`"Clear, Carl`",<CLEAR>, <clear> ,,`n`"Title, Tia`",,,<clear>,`n`"Same, Sam`",<clear>,,,`n`"New, Nora`",<clear>,,Shift Leader,HQ01"
        Set-Sheet 'clears' $sheet
        $clearRun = Invoke-Update '-sheet clears' 'U', '' -extra $people
    }

    It 'the clear token: the attribute is cleared with -Clear and stamped; the record marks it cleared; already blank is no change; Job Title is refused by default and holds the row; a new account ignores it with a note' {
        $carl = Get-Item $clearRun.record 'Clear, Carl'
        $tia = Get-Item $clearRun.record 'Title, Tia'
        $clearRun.exit | Should -Be 0 -Because $clearRun.text
        @($clearRun.calls -like 'Set-ADUser *') | Should -Be @("Set-ADUser CN=Clear\, Carl,$hq01 replace=comment clear=ipPhone,mobile")
        $carl.outcome | Should -Be 'updated'
        @($carl.changes) | Should -HaveCount 1
        $carl.changes[0].attribute | Should -Be 'mobile'
        $carl.changes[0].old | Should -Be '555-555-0100'
        $carl.changes[0].new | Should -Be ''
        $carl.changes[0].cleared | Should -BeTrue
        $tia.outcome | Should -Be 'skipped'
        $tia.detail | Should -Match "held: <clear> isn't allowed for Job Title \(accounts.json input.clearRefused\)"
        (Get-Item $clearRun.record 'Same, Sam').outcome | Should -Be 'noChange'
        $nora = Get-Created $clearRun 'New, Nora'
        $nora | Should -Not -BeNullOrEmpty
        $nora.mobile | Should -BeNullOrEmpty
        $clearRun.text | Should -Match "<clear> ignored for new account 'New, Nora'"
    }

    It 'the clear token: with clearRefused empty, a cleared Job Title clears the description with it' {
        $openSandbox = New-ToolkitSandbox -path $TestDrive -configEdits @{ 'ActiveDirectory/accounts.json' = '"clearRefused": \[[^\]]*\]', '"clearRefused": []' }
        Set-Sheet 'clears' $sheet -root $openSandbox
        $openRun = Invoke-Update '-sheet clears -noCreate' -extra $people -root $openSandbox
        $tia = Get-Item $openRun.record 'Title, Tia'
        $openRun.exit | Should -Be 0 -Because $openRun.text
        $tia.outcome | Should -Be 'updated'
        (@($tia.changes | ForEach-Object { $_.attribute } | Sort-Object) -join ',') | Should -Be 'description,title'
        @($tia.changes | Where-Object { $_.cleared }) | Should -HaveCount 2
    }

    It 'the clear token: a clearRefused key that is not an update entry stops the run before any change' {
        $badSandbox = New-ToolkitSandbox -path $TestDrive -configEdits @{ 'ActiveDirectory/accounts.json' = '"clearRefused": \[[^\]]*\]', '"clearRefused": ["jobTitel"]' }
        Set-Sheet 'clears' $sheet -root $badSandbox
        $badRun = Invoke-Update '-sheet clears -noCreate' -extra $people -root $badSandbox
        $badRun.exit | Should -Be 1
        $badRun.text | Should -Match "clearRefused names 'jobTitel'"
        @($badRun.calls -like 'Set-*') | Should -HaveCount 0
    }

    It 'a sheet with existing accounts prints the Updating Accounts header' {
        $clearRun.text | Should -Match 'Updating Accounts'
    }
}

Describe 'Update-ADEmployee: the LTO password and the deferred section header' {
    BeforeAll {
        # HQ's made-up titles hold no LTO, so this sandbox adds two
        $ltoSandbox = New-ToolkitSandbox -path $TestDrive -configEdits @{ 'ActiveDirectory/employeeStandardizations.json' = '"titles": \{', '"titles": { "LTO, Finishing": { "description": "Run the finishing yard", "aliases": [] }, "LTO, Laminates": { "description": "Run the laminates yard", "aliases": [] },' }
        Set-Sheet 'ltos' "Employee,Job Title,Company`n`"Wms, Walt`",`"LTO, Finishing`",HQ01`n`"Norm, Nell`",Shift Leader,HQ01`n`"Wms, Wanda`",`"LTO, Laminates`",HQ01" -root $ltoSandbox
        $ltoRun = Invoke-Update '-sheet ltos' 'U', '', 'Yard#Pass26', '', '' -root $ltoSandbox
    }

    It 'the LTO password is asked once and used for both LTOs; the other user gets a generated one; the console says (as typed) and never shows it; the record never holds it' {
        $created = @($ltoRun.objects | Where-Object { $_.Name -in 'Wms, Walt', 'Norm, Nell', 'Wms, Wanda' })
        $ltoRun.exit | Should -Be 0 -Because $ltoRun.text
        @($ltoRun.calls -like 'New-ADUser *') | Should -HaveCount 3
        @($created | Where-Object { $_.SamAccountName -like 'hq-lto-*' -and $_.StubPassword -eq 'Yard#Pass26' }) | Should -HaveCount 2
        (Get-Created $ltoRun 'Norm, Nell').StubPassword | Should -Not -Be 'Yard#Pass26'
        [regex]::Matches($ltoRun.text, 'Password for every LTO account in this run').Count | Should -Be 1
        [regex]::Matches($ltoRun.text, 'Password: LTO \(as typed\)').Count | Should -Be 2
        $ltoRun.text | Should -Not -Match 'Yard#Pass26'
        $ltoRun.recordText.Contains('Yard#Pass26') | Should -BeFalse
    }

    It 'a sheet of only new people prints no Updating Accounts header' {
        $ltoRun.text | Should -Not -Match 'Updating Accounts'
        $ltoRun.text | Should -Match 'Further Actions'
    }

    It '-WhatIf asks for no LTO password; an unknown passwordPrompt on an account type stops the run at the start' {
        $whatIfRun = Invoke-Update '-sheet ltos -WhatIf' 'U', '', '', '' -root $ltoSandbox
        $badSandbox = New-ToolkitSandbox -path $TestDrive -configEdits @{ 'ActiveDirectory/accounts.json' = '"passwordPrompt": "batch"', '"passwordPrompt": "batchy"' }
        Set-Sheet 'ltos' "Employee,Job Title,Company`n`"Wms, Walt`",`"LTO, Finishing`",HQ01" -root $badSandbox
        $badRun = Invoke-Update '-sheet ltos -WhatIf' -root $badSandbox
        $whatIfRun.exit | Should -Be 0 -Because $whatIfRun.text
        $whatIfRun.text | Should -Not -Match 'Password for every'
        $whatIfRun.text | Should -Not -Match 'PROMPTED'
        $badRun.exit | Should -Be 1
        $badRun.text | Should -Match "accountTypes 'LTO' passwordPrompt is 'batchy'"
    }
}

Describe 'Update-ADEmployee: sheet intake' {
    BeforeAll {
        # 'Starter, Sam.' is 'Starter, Sam' once periods go
        Set-Sheet 'twice' "Employee,Job Title,Company`n`"Starter, Sam`",Shift Leader,HQ01`n`"Starter, Sam.`",Shift Leader,HQ02`n`"Second, Sue`",Shift Leader,HQ01`n`"Doe, John`",Shift Leader,HQ01`n`"doe, john`",Shift Leader,HQ01"
        $run = Invoke-Update '-sheet twice' 'U', ''
    }

    It 'a name on two rows (a new person, and an existing one in another case) is held on every row; the other new person is still created' {
        @($run.calls -like 'New-ADUser CN=Starter*') | Should -HaveCount 0
        @($run.calls -like 'New-ADUser CN=Second\, Sue,*') | Should -HaveCount 1
        @($run.calls -like 'Set-ADUser *') | Should -HaveCount 0
        @($run.record.items | Where-Object { $_.detail -like 'held: on 2 rows*' }) | Should -HaveCount 4
        [regex]::Matches($run.text, 'held\s+\S.*\s+on 2 rows of the sheet').Count | Should -Be 4
    }

    It 'shown as an error: in the Errors list once per name, exit 1, the record completed with errors' {
        $run.exit | Should -Be 1
        $run.text | Should -Match 'Starter, Sam: on 2 rows of the sheet, so none was applied'
        $run.text | Should -Match '(?i)Doe, John: on 2 rows'
        $run.record.result | Should -Be 'completed with errors'
        $run.record.counts.failed | Should -Be 2
    }
}

Describe 'Update-ADEmployee: a domain controller that goes away, or never answers' {
    It "the domain controller going away on row 2 of 5 stops the run there: 2 rows recorded, result failed, exit 1, rows after it untouched" {
        $names = 'Before, Bo', 'Down, Dan', 'After, Al', 'After, Amy', 'After, Ann'
        Set-Sheet 'down' ("Employee,Job Title,Company`n" + (($names | ForEach-Object { "`"$_`",Shift Leader,HQ01" }) -join "`n"))
        $people = @($names | ForEach-Object { New-Person $_ ($_ -replace '\W').ToLower() 'Operator' })
        $run = Invoke-Update '-sheet down' -extra $people -more @{ fail = @(@{ command = 'Set-ADUser'; match = '*Down\, Dan*'; error = 'ADServerDownException' }) }
        $run.exit | Should -Be 1
        $run.record.result | Should -Be 'failed'
        @($run.record.items) | Should -HaveCount 2
        $run.record.items[1].outcome | Should -Be 'failed'
        # The stub logs the failing call too
        @($run.calls -like 'Set-ADUser *' | ForEach-Object { ($_ -split ' replace=')[0] }) | Should -Be @("Set-ADUser CN=Before\, Bo,$hq01", "Set-ADUser CN=Down\, Dan,$hq01")
        $run.text | Should -Match "stopped answering at 'Down, Dan'"
        $run.text | Should -Not -Match 'After, A'
    }

    It "AD Web Services' timeout (System.TimeoutException) stops the run the same way" {
        $names = 'First, Fay', 'Slow, Sal', 'Never, Ned'
        Set-Sheet 'slow' ("Employee,Job Title,Company`n" + (($names | ForEach-Object { "`"$_`",Shift Leader,HQ01" }) -join "`n"))
        $people = @($names | ForEach-Object { New-Person $_ ($_ -replace '\W').ToLower() 'Operator' })
        $run = Invoke-Update '-sheet slow' -extra $people -more @{ fail = @(@{ command = 'Set-ADUser'; match = '*Slow\, Sal*'; error = 'TimeoutException' }) }
        $run.exit | Should -Be 1
        $run.record.result | Should -Be 'failed'
        @($run.record.items) | Should -HaveCount 2
        $run.text | Should -Match "stopped answering at 'Slow, Sal'"
        $run.text | Should -Not -Match 'Never, Ned'
    }

    It 'in the creation pass too: the first new account hits it and the second is never asked about' {
        Set-Sheet 'downnew' "Employee,Job Title,Company`n`"Down, Dan`",Shift Leader,HQ01`n`"Later, Lou`",Shift Leader,HQ01"
        $run = Invoke-Update '-sheet downnew' 'U', '', '' -more @{ fail = @(@{ command = 'New-ADUser'; match = '*Down\, Dan*'; error = 'ADServerDownException' }) }
        $run.exit | Should -Be 1
        $run.record.result | Should -Be 'failed'
        $run.text | Should -Match "stopped answering at 'Down, Dan'"
        $run.text | Should -Not -Match "Username for 'Later, Lou'"
        @($run.calls -like 'New-ADUser CN=Later*') | Should -HaveCount 0
        @($run.objects | Where-Object { $_.Name -eq 'Down, Dan' }) | Should -HaveCount 0
    }

    It 'no domain controller answering ends the run (exit 1) before AD is read or written; a normal run shows and records the one it used' {
        Set-Sheet 'new' "Employee,Job Title,Company`n`"Starter, Sam`",Shift Leader,HQ01"
        # Only 127.0.0.1 answers on 9389 while a child runs
        $silentSandbox = New-ToolkitSandbox -path $TestDrive -configEdits @{ 'ActiveDirectory/environment.json' = '"domainControllers": \[\]', '"domainControllers": [ "127.0.0.2" ]' }
        Set-Sheet 'new' "Employee,Job Title,Company`n`"Starter, Sam`",Shift Leader,HQ01" -root $silentSandbox
        $run = Invoke-Update '-sheet new' -root $silentSandbox
        $okRun = Invoke-Update '-sheet new -noCreate'
        $run.exit | Should -Be 1
        $run.text | Should -Match 'No domain controller answered'
        $run.text | Should -Not -Match 'AD index'
        $run.calls | Should -HaveCount 0
        $run.reads | Should -HaveCount 0
        $okRun.exit | Should -Be 0 -Because $okRun.text
        $okRun.text | Should -Match 'Domain controller: 127\.0\.0\.1'
        $okRun.record.domainController | Should -Be '127.0.0.1'
    }
}

Describe 'Update-ADEmployee: managers' {
    It "'Boss Jr., Bob' (periods dropped at import) is found in the run's index with no AD query, and written as the manager" {
        $people = @((New-Person 'Boss Jr., Bob' 'bossjr' 'Shift Leader'), (New-Person 'Worker, Wes' 'workerw' 'Operator'))
        Set-Sheet 'jr' "Employee,Manager,Company`n`"Worker, Wes`",`"Boss Jr., Bob`",HQ01"
        $run = Invoke-Update '-sheet jr' -extra $people
        $run.exit | Should -Be 0 -Because $run.text
        (Get-Change (Get-Item $run.record 'Worker, Wes') 'manager').new | Should -BeLike 'CN=Boss Jr.\, Bob,*'
        @($run.reads -like 'Get-ADUser -Filter displayname*') | Should -HaveCount 0
        @($run.calls -like 'Set-ADUser *replace=*manager*') | Should -HaveCount 1
    }

    It 'a manager not in the index (outside baseOU) is still searched for in the whole domain' {
        Set-Sheet 'corporate' "Employee,Manager,Company`n`"Doe, John`",`"Corporate, Carl`",HQ01"
        $run = Invoke-Update '-sheet corporate'
        $run.exit | Should -Be 0 -Because $run.text
        @($run.reads -like "Get-ADUser -Filter displayname -eq 'Corporate, Carl'") | Should -HaveCount 1
    }

    It 'a manager name shared by two people is matched to the one nearest the employee by OU, with no prompt (existing row and new account)' {
        $bosses = @(
            (New-Person 'Boss, Bob' 'bossbr' 'Shift Leader' -ou "OU=users,OU=br,$base"),
            (New-Person 'Boss, Bob' 'bosshq' 'Shift Leader')
        )
        # The example environment.json leaves the pick to the operator: this site turns it on
        $nearestSandbox = New-ToolkitSandbox -path $TestDrive -configEdits @{ 'ActiveDirectory/environment.json' = '"matchNearestManager": false', '"matchNearestManager": true' }
        Set-Sheet 'twoboss' "Employee,Job Title,Manager,Company`n`"Doe, John`",Shift Leader,`"Boss, Bob`",HQ01`n`"Starter, Sam`",Shift Leader,`"Boss, Bob`",HQ01" -root $nearestSandbox
        $run = Invoke-Update '-sheet twoboss' 'U', '' -extra $bosses -root $nearestSandbox
        $run.exit | Should -Be 0 -Because $run.text
        $run.text | Should -Not -Match 'PROMPTED|Multiple managers'
        (Get-Change (Get-Item $run.record 'Doe, John') 'manager').new | Should -Be $bosses[1].DistinguishedName -Because $run.text
        (Get-Created $run 'Starter, Sam').manager | Should -Be $bosses[1].DistinguishedName
    }

    It "the manager search by name doubles an apostrophe, so O'Brien is found" {
        Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
        Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
        $obrien = New-Person "O'Brien, Pat" 'obrien' 'Shift Leader'
        $global:stub = @{ objects = @($objects + $obrien) }
        try {
            Resolve-ManagerDN -managerName "O'Brien, Pat" | Should -Be $obrien.DistinguishedName
            $global:stub.reads | Should -Contain "Get-ADUser -Filter displayname -eq 'O''Brien, Pat'"
        } finally {
            Remove-Module ITAT.ActiveDirectory.Core, ITAT.Global.Core -Force -ErrorAction SilentlyContinue
        }
    }
}

Describe 'Update-ADEmployee: the update stamp and names with periods' {
    BeforeAll {
        $senior = New-Person 'Doe Sr., John' 'jdoesr' 'Operator'
        # Already holds what the sheet and the HQ standards give a Shift Leader
        $same = New-Person 'Same, Sid' 'ssame' 'Shift Leader' -more @{ description = 'Lead the shift' }
        Set-Sheet 'periods' "Employee,Job Title,Company`n`"Doe Sr., John`",Shift Leader,HQ01`n`"Same, Sid`",Shift Leader,"
        $run = Invoke-Update '-sheet periods' -extra @($senior, $same)
    }

    It "a sheet name with periods updates the account whose AD name has them; the change carries the update stamp, which isn't listed as a change" {
        $run.exit | Should -Be 0 -Because $run.text
        @($run.calls -like 'Set-ADUser *') | Should -HaveCount 1
        @($run.calls -like 'Set-ADUser *') | Should -BeLike "Set-ADUser CN=Doe Sr.\, John,$hq01 *"
        $updated = @($run.objects | Where-Object { $_.SamAccountName -eq 'jdoesr' })[0]
        $updated.title | Should -Be 'Shift Leader'
        $updated.comment | Should -Match '^Scripted Modification - Update by '
        $item = Get-Item $run.record 'Doe Sr, John'
        $item.outcome | Should -Be 'updated'
        @($item.changes.attribute) | Should -Not -Contain 'comment'
    }

    It 'a row with no change gets no write and no stamp; the counts say one updated, one unchanged' {
        (Get-Item $run.record 'Same, Sid').outcome | Should -Be 'noChange'
        @($run.objects | Where-Object { $_.SamAccountName -eq 'ssame' })[0].comment | Should -BeNullOrEmpty
        $run.record.counts.updated | Should -Be 1
        $run.record.counts.noChange | Should -Be 1
    }

    It 'the summary is the grid by default (accounts.json), not a long table in the console' {
        $run.record.inputs.changeSummary | Should -Be 'grid'
        $run.text | Should -Not -Match 'Job Title\s+: Operator'
    }

    It "a manager not in the index is searched for without the periods: 'Corporate Jr., Carl' as 'Corporate Jr, Carl'" {
        Set-Sheet 'juniors' "Employee,Manager,Company`n`"Doe, John`",`"Corporate Jr., Carl`",HQ01"
        $managerRun = Invoke-Update '-sheet juniors'
        @($managerRun.reads -like "Get-ADUser -Filter displayname -eq 'Corporate Jr, Carl'") | Should -HaveCount 1
    }
}

Describe 'Update-ADEmployee: an empty Updates folder' {
    BeforeAll {
        Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
        . (Get-ScriptFunction -path $updateScript -name 'Select-UpdateSheet')
        $emptyFolder = Join-Path $TestDrive 'EmptyUpdates'
        New-Item -ItemType Directory -Path $emptyFolder | Out-Null
        # R puts a sheet in the folder before it's looked at again, as someone saving one would
        function Read-Host { $answer = $script:sheetAnswers.Dequeue(); if ($answer -eq 'R') { Set-Content (Join-Path $emptyFolder 'new.csv') 'Employee' }; $answer }
    }

    AfterAll {
        Remove-Module ITAT.Global.Core -Force -ErrorAction SilentlyContinue
    }

    It 'R refreshes and finds the new sheet' {
        $script:sheetAnswers = [System.Collections.Queue]::new(@('R', ''))
        & { Select-UpdateSheet -folder $emptyFolder -extensions '.csv', '.xlsx' } 6>$null | Should -Be (Join-Path $emptyFolder 'new.csv')
        Remove-Item (Join-Path $emptyFolder 'new.csv')
    }

    It 'Enter stops with a clear message' {
        $script:sheetAnswers = [System.Collections.Queue]::new(@(''))
        { & { Select-UpdateSheet -folder $emptyFolder -extensions '.csv' } 6>$null } | Should -Throw '*nothing to update*'
    }
}

Describe 'Update-ADEmployee: a sheet or folder name holding brackets' {
    It "-sheet finds a sheet named with brackets ('[!] Example') instead of reading them as a wildcard" {
        Set-Sheet '[!] Example' "Employee,Job Title`n`"Doe, John`",lube tech"
        $run = Invoke-Update "-sheet '[!] Example' -noCreate"
        $run.exit | Should -Be 0 -Because $run.text
        (Get-Change $run.record.items[0] 'title').new | Should -Be 'Technician, Lubrication'
    }

    It 'an Updates folder named with brackets is listed; a typed name holding brackets picks its sheet' {
        Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
        . (Get-ScriptFunction -path $updateScript -name 'Select-UpdateSheet')
        function Read-Host { $script:sheetAnswers.Dequeue() }
        $bracketFolder = Join-Path $TestDrive '[HR] Updates'
        New-Item -ItemType Directory -Path $bracketFolder | Out-Null
        Set-Content -LiteralPath (Join-Path $bracketFolder '[!] March.csv') 'Employee'
        Set-Content -LiteralPath (Join-Path $bracketFolder 'April.csv') 'Employee'
        try {
            $script:sheetAnswers = [System.Collections.Queue]::new(@('[!] Mar'))
            & { Select-UpdateSheet -folder $bracketFolder -extensions '.csv' } 6>$null | Should -Be (Join-Path $bracketFolder '[!] March.csv')
        } finally {
            Remove-Module ITAT.Global.Core -Force -ErrorAction SilentlyContinue
        }
    }
}

Describe 'Update-ADEmployee: run records' {
    It 'a run killed on its second new account still records the first as created' {
        Set-Sheet 'killed' "Employee,Job Title,Company`n`"First, Fred`",Shift Leader,HQ01`n`"Killed, Kim`",Shift Leader,HQ01"
        $run = Invoke-Update '-sheet killed' 'U', '', '' -more @{ exitOn = @(@{ command = 'New-ADUser'; count = 2 }) }
        $run.exit | Should -Be 9
        $run.record.result | Should -Be 'incomplete'
        $run.record.counts.created | Should -Be 1
        @($run.record.items | Where-Object { $_.employee -eq 'First, Fred' -and $_.outcome -eq 'created' }) | Should -HaveCount 1
    }

    It "with no runRecords path for Update-ADEmployee in toolkit.json the run stops (exit 1), naming it, before AD is read or written" {
        $noPathSandbox = New-ToolkitSandbox -path $TestDrive -configEdits @{ 'Global/toolkit.json' = '"Update-ADEmployee": "[^"]*",', '' }
        Set-Sheet 'new' "Employee,Job Title,Company`n`"Starter, Sam`",Shift Leader,HQ01" -root $noPathSandbox
        $run = Invoke-Update '-sheet new -noCreate' -root $noPathSandbox
        $run.exit | Should -Be 1
        $run.text | Should -Match "toolkit\.json's runRecords has no path for Update-ADEmployee"
        $run.calls | Should -HaveCount 0
        $run.text | Should -Not -Match 'AD index'
    }
}

Describe 'Update-ADEmployee: matching by a configured key' {
    BeforeAll {
        $idSandbox = New-ToolkitSandbox -path $TestDrive -configEdits @{ 'ActiveDirectory/accounts.json' = '"matchKey": "displayName"', '"matchKey": "employeeID"' }
        $guid = [guid]'3f2504e0-4f89-11d3-9a0c-0305e82c3301'
        $keyed = @(
            New-Person 'Wed, Wendy' 'wwed' 'Operator' -more @{ employeeID = '00777' }
            New-Person 'Twin, One' 'twin1' 'Operator' -more @{ employeeID = '900' }
            New-Person 'Twin, Two' 'twin2' 'Operator' -more @{ employeeID = '900' }
            New-Person 'Guid, Gus' 'ggus' 'Operator' -more @{ ObjectGUID = $guid }
            New-StubADObject -class contact -name 'Contact, Cal' -ou $hq01 -properties @{ employeeID = 'C55'; title = 'Operator'; company = 'Example Fiber LLC' }
        )
        # One row per case: renamed in HR (Wendy), a contact, a duplicate ID in AD, an existing name with no ID
        # (Doe, John), no ID, an ID on two rows, a clear, and a new person whose ID only differs by leading zeros
        Set-Sheet 'byid' ("Employee,Employee ID,Job Title,Company`n" +
            "`"Single, Wendy`",00777,Shift Leader,HQ01`n`"Contact, Cal`",c55,Shift Leader,HQ01`n`"Twin, One`",900,Shift Leader,HQ01`n" +
            "`"Doe, John`",123,Shift Leader,HQ01`n`"Blank, Bo`",,Shift Leader,HQ01`n`"Dup, Ann`",555,Shift Leader,HQ01`n`"Dup, Ben`",555,Shift Leader,HQ01`n" +
            "`"Clear, Cy`",<clear>,Shift Leader,HQ01`n`"Zero, Zed`",777,Shift Leader,HQ01") -root $idSandbox
        $run = Invoke-Update '-sheet byid' 'U', '', '' -extra $keyed -root $idSandbox
    }

    It 'a user is found by Employee ID; a different name is a warning, never a rename; the ID itself is never written on an update' {
        $setCall = @($run.calls -like 'Set-ADUser CN=Wed\, Wendy,*')[0]
        $setCall | Should -Match '\btitle\b'
        $setCall | Should -Not -Match 'employeeID|displayName'
        @($run.calls -match '^Rename-AD') | Should -HaveCount 0
        $run.text | Should -Match "'Single, Wendy' is 'Wed, Wendy' in AD \(matched by Employee ID\)"
        @($run.record.warnings | Where-Object { $_.item -eq 'Single, Wendy' -and $_.category -eq 'name' }) | Should -HaveCount 1
        $run.record.inputs.matchKey | Should -Be 'employeeID'
    }

    It 'a contact is found by its Employee ID too, case ignored' {
        @($run.calls -like 'Set-ADObject CN=Contact\, Cal,*') | Should -HaveCount 1
        (Get-Item $run.record 'Contact, Cal').outcome | Should -Be 'updated'
    }

    It 'an ID on two accounts is skipped; an ID no account has, on a name one has, is held and not created' {
        (Get-Item $run.record 'Twin, One').detail | Should -Be 'duplicate Employee ID in AD'
        @($run.record.warnings | Where-Object { $_.category -eq 'duplicateKey' }) | Should -HaveCount 1
        (Get-Item $run.record 'Doe, John').detail | Should -BeLike "held: no account has Employee ID '123', but * jdoe1 has this name*"
        @($run.calls -like 'New-ADUser CN=Doe\, John,*') | Should -HaveCount 0
        @($run.calls -like 'Set-ADUser CN=Doe\, John,*') | Should -HaveCount 0
    }

    It 'no ID skips the row; <clear> in the ID column holds it; an ID on two sheet rows holds both (exit 1)' {
        (Get-Item $run.record 'Blank, Bo').detail | Should -Be "blank 'Employee ID' cell"
        (Get-Item $run.record 'Clear, Cy').detail | Should -BeLike "held: * isn't allowed in 'Employee ID'*"
        @($run.record.items | Where-Object { $_.employee -like 'Dup, *' -and $_.detail -like "held: Employee ID '555' on 2 rows*" }) | Should -HaveCount 2
        $run.text | Should -Match "Employee ID '555': on 2 rows of the sheet, so none was applied"
        $run.exit | Should -Be 1
        @($run.calls -like 'New-ADUser CN=Blank*') + @($run.calls -like 'New-ADUser CN=Dup*') + @($run.calls -like 'New-ADUser CN=Clear*') | Should -HaveCount 0
    }

    It 'an ID that differs only by leading zeros is another ID: that new person is created, with the ID' {
        @($run.calls -like 'New-ADUser CN=Zero\, Zed,*') | Should -HaveCount 1
        (Get-Created $run 'Zero, Zed').employeeID | Should -Be '777'
        (Get-Created $run 'Wed, Wendy').employeeID | Should -Be '00777'
    }

    It 'with no Employee ID column the run stops (exit 1) before anything changes' {
        Set-Sheet 'noid' "Employee,Job Title,Company`n`"Wed, Wendy`",Shift Leader,HQ01" -root $idSandbox
        $noColumn = Invoke-Update '-sheet noid' 'U', '' -extra $keyed -root $idSandbox
        $noColumn.exit | Should -Be 1
        $noColumn.text | Should -Match "'Employee ID' column is missing"
        $noColumn.calls -match '^(Set|New|Move|Rename)-AD' | Should -BeNullOrEmpty
    }

    It 'by Employee ID the Employee column is optional: a row is updated and labelled with AD''s name; an unknown ID with no name is held, never created' {
        Set-Sheet 'idonly' "Employee ID,Job Title,Company`n00777,Shift Leader,HQ01`n4242,Shift Leader,HQ01" -root $idSandbox
        $idOnly = Invoke-Update '-sheet idonly' 'U', '', '' -extra $keyed -root $idSandbox
        @($idOnly.calls -like 'Set-ADUser CN=Wed\, Wendy,*') | Should -HaveCount 1
        (Get-Item $idOnly.record 'Wed, Wendy').outcome | Should -Be 'updated'
        @($idOnly.record.warnings | Where-Object { $_.category -eq 'name' }) | Should -HaveCount 0
        (Get-Item $idOnly.record "Employee ID '4242'").detail | Should -BeLike "held: no account has Employee ID '4242', and the row has no Employee, so it can't be created"
        @($idOnly.calls -like 'New-ADUser *') | Should -HaveCount 0
        $idOnly.text | Should -Not -Match 'Not in AD'
    }

    It 'by Object GUID a row is found with braces and any case; a GUID no account has is an error and never creates' {
        $guidSandbox = New-ToolkitSandbox -path $TestDrive -configEdits @{ 'ActiveDirectory/accounts.json' = '"matchKey": "displayName"', '"matchKey": "objectGUID"' }
        Set-Sheet 'byguid' ("Employee,Object GUID,Job Title,Company`n`"Guid, Gus`",{$($guid.ToString().ToUpper())},Shift Leader,HQ01`n" +
            "`"Lost, Lou`",$([guid]::NewGuid()),Shift Leader,HQ01") -root $guidSandbox
        $guidRun = Invoke-Update '-sheet byguid' 'U', '', '' -extra $keyed -root $guidSandbox
        @($guidRun.calls -like 'Set-ADUser CN=Guid\, Gus,*') | Should -HaveCount 1
        @($guidRun.calls -like 'New-ADUser *') | Should -HaveCount 0
        (Get-Item $guidRun.record 'Lost, Lou').detail | Should -BeLike "held: no account has Object GUID '*'"
        $guidRun.exit | Should -Be 1

        # No Employee column needed either
        Set-Sheet 'guidonly' "Object GUID,Job Title,Company`n$guid,Shift Leader,HQ01" -root $guidSandbox
        $guidOnly = Invoke-Update '-sheet guidonly' -extra $keyed -root $guidSandbox
        (Get-Item $guidOnly.record 'Guid, Gus').outcome | Should -Be 'updated'
        $guidOnly.exit | Should -Be 0
    }

    It 'an unknown input.matchKey stops the run (exit 1) before AD is read' {
        $badSandbox = New-ToolkitSandbox -path $TestDrive -configEdits @{ 'ActiveDirectory/accounts.json' = '"matchKey": "displayName"', '"matchKey": "mail"' }
        Set-Sheet 'new' "Employee,Job Title,Company`n`"Starter, Sam`",Shift Leader,HQ01" -root $badSandbox
        $badRun = Invoke-Update '-sheet new' -root $badSandbox
        $badRun.exit | Should -Be 1
        $badRun.text | Should -Match "accounts.json input.matchKey is 'mail'; use displayName, employeeID or objectGUID"
        $badRun.calls | Should -HaveCount 0
    }
}
