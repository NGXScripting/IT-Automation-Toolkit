# Sync-ADGroups end to end against the stub AD: department and role groups, failures,
# config problems, exclusions and a killed run. Site HQ of the made-up configs
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '../Stubs/ActiveDirectory/ActiveDirectory.psd1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    $base = 'OU=Example,DC=example,DC=test'
    $hqUsers = "OU=users,OU=hq,$base"
    $groupsOU = "OU=groups,OU=hq,$base"
    $dpt = { param($name) "CN=HQ-DPT-$($name -replace ',', '\,'),$groupsOU" }
    $role = { param($name) "CN=HQ-RL-$name,$groupsOU" }

    # A user named 'User {sam}' in the groups given (DNs); the groups' member lists are filled by New-SyncState
    function New-SyncUser([string]$sam, [string]$department, [string[]]$memberOf = @(), [string]$ou = $hqUsers, [string]$title) {
        $properties = @{ Department = $department; memberOf = @($memberOf) }
        if ($title) { $properties.Title = $title }
        New-StubADObject -class user -name "User $sam" -username $sam -ou $ou -properties $properties
    }

    # Stub state: the people, every group they're in plus the groups named, less the missing ones. Each group's
    # member list matches its people's memberOf, since the stub refuses to remove a non-member
    function New-SyncState([object[]]$people, [string[]]$groups = @(), [string[]]$missing = @()) {
        $groupDNs = @(@($groups | ForEach-Object { "CN=$_,$groupsOU" }) + @($people | ForEach-Object { @($_.memberOf) }) | Where-Object { $_ } | Select-Object -Unique)
        $groupObjects = foreach ($dn in $groupDNs) {
            $name, $parent = $dn -split '(?<!\\),', 2
            $name = ($name -replace '^CN=') -replace '\\,', ','
            if ($missing -contains $name) { continue }
            $group = New-StubADObject -class group -name $name -ou $parent
            $group.member = @($people | Where-Object { @($_.memberOf) -contains $dn } | ForEach-Object { $_.DistinguishedName })
            $group
        }
        @{ objects = @(@($people) + @($groupObjects)) }
    }

    # A fresh sandbox with one config changed: $change takes the file's text and returns the new text
    function New-EditedSandbox([string]$file, [scriptblock]$change) {
        $edited = New-ToolkitSandbox -path $TestDrive
        $path = Join-Path $edited "Configurations/ActiveDirectory/$file"
        Set-Content -LiteralPath $path -Value (& $change (Get-Content -LiteralPath $path -Raw -Encoding UTF8)) -NoNewline -Encoding UTF8
        return $edited
    }

    $deptGroups = @('ACCOUNTING', 'IT', 'UNGROUPED') | ForEach-Object { "HQ-DPT-$_" }
    $roleGroups = @('TECHNICIAN', 'ELECTRICIAN', 'UNGROUPED', 'SHIFT_LEADER', 'GLBL-PROD') | ForEach-Object { "HQ-RL-$_" }
}

AfterAll {
    Remove-Module ActiveDirectory -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name stub -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Sync-ADGroups: a normal run' {
    BeforeAll {
        $people = @(
            New-SyncUser 'mover1' 'Accounting' @((& $dpt 'IT'), "CN=Domain Users,CN=Users,DC=example,DC=test")
            New-SyncUser 'adm-hq1' 'Accounting'                                       # admin scope, by name
            New-SyncUser 'gadm-hq1' 'Information Technology' @((& $dpt 'IT'))         # not admin: the patterns are anchored
            New-SyncUser 'hq-svc-x' 'Accounting'                                      # service scope, by name
            New-SyncUser 'nodept1' 'Made Up Dept'                                     # no rule: ungrouped
            New-SyncUser 'svcou1' 'Accounting' @() "OU=svc,OU=IT,$hqUsers"            # service scope, by OU
            New-SyncUser 'prefix1' 'Accounting' @((& $dpt 'ACCOUNTING'), (& $dpt 'ACCOUNTING2'))
            New-SyncUser 'comma1' 'Accounting' @((& $dpt 'ACCOUNTING'), (& $dpt 'OLD, GROUP'))
        )
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADGroups' -arguments '-site HQ -scope all' -state (New-SyncState $people $deptGroups)
        $record = $run.records[0]
    }

    It 'exits 0 with no errors, and writes one JSON record (no CSV, no .txt log)' {
        $run.exit | Should -Be 0 -Because $run.text
        $run.text | Should -Not -Match 'not recognized'
        $run.records | Should -HaveCount 1
        $folder = Join-Path $sandbox 'Logs/ActiveDirectory/Sync-ADGroups'
        # Not -Exclude: 5.1 ignores it with -LiteralPath
        @(Get-ChildItem -LiteralPath $folder -File | Where-Object { $_.Extension -ne '.json' }) | Should -HaveCount 0
        @(Get-ChildItem -LiteralPath $folder -Filter '*.json')[-1].Name | Should -BeLike 'Grouping Record *_?????? - HQ - *.json'
    }

    It 'counts users, exclusions, adds and removes' {
        $record.result | Should -Be 'success'
        $record.counts.users | Should -Be 8
        $record.counts.excluded | Should -Be 3
        $record.counts.added | Should -Be 2
        $record.counts.removed | Should -Be 3
    }

    It 'adds to the new group before removing the old' {
        $run.calls[0] | Should -Be 'Add-ADGroupMember HQ-DPT-ACCOUNTING add=mover1'
        $run.calls[1] | Should -Be 'Remove-ADGroupMember HQ-DPT-IT remove=mover1'
    }

    It 'gadm-hq1 is not excluded by the adm pattern, and needs no change' {
        $run.calls -match 'gadm-hq1' | Should -BeNullOrEmpty
        $run.text | Should -Not -Match 'gadm-hq1.*exclu'
    }

    It 'a group whose name starts with the target group is still left' {
        $run.calls | Should -Contain 'Remove-ADGroupMember HQ-DPT-ACCOUNTING2 remove=prefix1'
        $run.calls | Should -Not -Contain 'Remove-ADGroupMember HQ-DPT-ACCOUNTING remove=prefix1'
    }

    It 'an escaped comma in a group DN gives the right group name' {
        $run.calls | Should -Contain 'Remove-ADGroupMember HQ-DPT-OLD, GROUP remove=comma1'
        @($record.items | Where-Object { $_.username -eq 'comma1' }).group | Should -Be 'HQ-DPT-OLD, GROUP'
    }

    It 'members go to AD by ObjectGUID, and MemberOf read as AD hands it over still finds the old groups' {
        @($run.calls -match '^(Add|Remove)-ADGroupMember ').Count | Should -Be 5
        $run.calls -match 'object:' | Should -BeNullOrEmpty
    }

    It 'leaves groups outside the prefix alone' {
        $run.calls -match 'Domain Users' | Should -BeNullOrEmpty
    }

    It 'an unmapped department goes to the ungrouped group' {
        $run.calls | Should -Contain 'Add-ADGroupMember HQ-DPT-UNGROUPED add=nodept1'
    }

    It 'a change item holds employee, username, department, action, group and outcome' {
        $item = $record.items[0]
        $item.employee | Should -Be 'User mover1'
        $item.username | Should -Be 'mover1'
        $item.department | Should -Be 'Accounting'
        $item.action | Should -Be 'add'
        $item.group | Should -Be 'HQ-DPT-ACCOUNTING'
        $item.outcome | Should -Be 'done'
    }

    It 'the record has the shared layout, the inputs and who ran it' {
        ($record.PSObject.Properties.Name -join ',') | Should -Be 'script,version,timestamp,executedBy,domainController,sites,result,whatIf,inputs,counts,items,warnings,error'
        $record.script | Should -Be 'Sync-ADGroups'
        $record.sites[0] | Should -Be 'HQ'
        $record.inputs.site | Should -Be 'HQ'
        (@($record.inputs.searchBase) -join '|') | Should -Be $hqUsers
        $record.executedBy | Should -Not -BeNullOrEmpty
        $record.error | Should -BeNullOrEmpty
    }
}

Describe 'Sync-ADGroups: -WhatIf' {
    It '-WhatIf session-wide (powershell -File, VS Code): exit 0, nothing changed, says what it would do; the record is still written, marked WhatIf' {
        $people = @(New-SyncUser 'mover1' 'Accounting' @((& $dpt 'IT')))
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADGroups' -arguments '-site HQ -scope departments -WhatIf' -state (New-SyncState $people $deptGroups) -sessionWhatIf
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -HaveCount 0
        $run.text | Should -Match 'What if: .*Add to HQ-DPT-ACCOUNTING'
        $run.text | Should -Match 'What if: .*Remove from HQ-DPT-IT'
        $run.text | Should -Match 'WhatIf: nothing will be changed'
        $run.records | Should -HaveCount 1
        $run.records[0].whatIf | Should -BeTrue
        $run.records[0].counts.added | Should -Be 1
        $run.records[0].counts.removed | Should -Be 1
        @(Get-ChildItem -LiteralPath (Join-Path $sandbox 'Logs/ActiveDirectory/Sync-ADGroups') -Filter '* (WhatIf).json') | Should -Not -BeNullOrEmpty
    }
}

Describe 'Sync-ADGroups: a failed change stops the run' {
    BeforeAll {
        $people = @(
            New-SyncUser 'first1' 'Information Technology' @((& $dpt 'ACCOUNTING'))
            New-SyncUser 'mover1' 'Accounting' @((& $dpt 'IT'))
            New-SyncUser 'never1' 'Accounting'
        )
        $state = New-SyncState $people $deptGroups
    }

    It 'a failed add: exit 1, the old group kept, later users untouched, earlier changes and the failure recorded' {
        $state.fail = @(@{ command = 'Add-ADGroupMember'; match = '*add=mover1*'; error = 'Insufficient access rights to perform the operation' })
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADGroups' -arguments '-site HQ' -state $state
        $run.exit | Should -Be 1
        $run.calls -match 'remove=mover1' | Should -BeNullOrEmpty
        $run.calls -match 'never1' | Should -BeNullOrEmpty
        $record = $run.records[0]
        $record.result | Should -Be 'failed'
        @($record.items | Where-Object { $_.outcome -eq 'done' }) | Should -HaveCount 2
        $record.counts.added | Should -Be 1
        $record.counts.removed | Should -Be 1
        $failed = @($record.items | Where-Object { $_.outcome -eq 'failed' })
        $failed | Should -HaveCount 1
        $failed[0].username | Should -Be 'mover1'
        $failed[0].action | Should -Be 'add'
        $failed[0].group | Should -Be 'HQ-DPT-ACCOUNTING'
        $record.error.message | Should -Match 'Insufficient access rights'
        $run.text | Should -Match 'GROUP SYNC FAILED'
        $run.text | Should -Match "Stopped while adding 'mover1'"
    }

    It 'a failed remove: exit 1, the add done, the remove the failed item' {
        $state.fail = @(@{ command = 'Remove-ADGroupMember'; match = '*remove=mover1*'; error = 'Insufficient access rights to perform the operation' })
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADGroups' -arguments '-site HQ' -state $state
        $run.exit | Should -Be 1
        $items = @($run.records[0].items | Where-Object { $_.username -eq 'mover1' })
        $items | Should -HaveCount 2
        $items[0].action | Should -Be 'add'
        $items[0].outcome | Should -Be 'done'
        $items[1].action | Should -Be 'remove'
        $items[1].outcome | Should -Be 'failed'
        $items[1].group | Should -Be 'HQ-DPT-IT'
    }

    It 'a run killed after its first change (finally never runs) leaves a record holding that change' {
        $fresh = @(New-SyncUser 'acct1' 'Accounting'; New-SyncUser 'acct2' 'Accounting'; New-SyncUser 'acct3' 'Accounting')
        $killState = New-SyncState $fresh $deptGroups
        $killState.exitOn = @(@{ command = 'Add-ADGroupMember'; count = 2 })
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADGroups' -arguments '-site HQ -scope departments' -state $killState
        $run.exit | Should -Be 9
        $record = $run.records[0]
        $record.result | Should -Be 'incomplete'
        @($record.items) | Should -HaveCount 1
        $record.items[0].action | Should -Be 'add'
        $record.items[0].outcome | Should -Be 'done'
        $record.counts.added | Should -Be 1
    }
}

Describe 'Sync-ADGroups: problems before any change' {
    BeforeAll {
        $state = New-SyncState @(New-SyncUser 'acct1' 'Accounting') $deptGroups
    }

    It 'an unknown site: exit 1, no record, a clear message' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADGroups' -arguments '-site ZZ' -state $state
        $run.exit | Should -Be 1
        $run.records | Should -HaveCount 0
        $run.text | Should -Match "Site code 'ZZ' is not defined"
    }

    It 'two sites at once: exit 1' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADGroups' -arguments "-site 'HQ,BR'" -state $state
        $run.exit | Should -Be 1
        $run.text | Should -Match 'Only one site code'
    }

    It 'a group lookup error other than not-found stops before any change' {
        $failState = $state.Clone()
        $failState.fail = @(@{ command = 'Get-ADGroup'; match = '*'; error = 'ADServerDownException' })
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADGroups' -arguments '-site HQ' -state $failState
        $run.exit | Should -Be 1
        $run.calls | Should -HaveCount 0
        $run.records[0].result | Should -Be 'failed'
    }

    It 'a missing group is a warning, and its people are skipped' {
        $people = @(New-SyncUser 'acct1' 'Accounting'; New-SyncUser 'nodept1' 'Made Up Dept')
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADGroups' -arguments '-site HQ' -state (New-SyncState $people $deptGroups -missing 'HQ-DPT-UNGROUPED')
        $run.exit | Should -Be 0
        $run.calls -match 'nodept1' | Should -BeNullOrEmpty
        $run.calls | Should -Contain 'Add-ADGroupMember HQ-DPT-ACCOUNTING add=acct1'
        @($run.records[0].warnings | Where-Object { $_.item -eq 'nodept1' }) | Should -HaveCount 1
        @($run.records[0].warnings | Where-Object { $_.message -match "'HQ-DPT-UNGROUPED' does not exist" }).Count | Should -BeGreaterOrEqual 1
    }

    It 'a config that fails to load stops the run' {
        $edited = New-EditedSandbox 'rbacGroupings.json' { param($text) '{ not json' }
        $run = Invoke-ToolkitScript -sandbox $edited -script 'Sync-ADGroups' -arguments '-site HQ' -state $state
        $run.exit | Should -Be 1
        $run.text | Should -Match "Failed to parse 'rbacGroupings.json'"
        $run.calls | Should -HaveCount 0
    }

    It 'an empty departmentPrefix stops the run before any change' {
        $edited = New-EditedSandbox 'rbacGroupings.json' { param($text) $text -replace '"departmentPrefix": "HQ-DPT-"', '"departmentPrefix": ""' }
        $run = Invoke-ToolkitScript -sandbox $edited -script 'Sync-ADGroups' -arguments '-site HQ' -state $state
        $run.exit | Should -Be 1
        $run.text | Should -Match 'no departmentPrefix'
        $run.calls | Should -HaveCount 0
    }

    It 'a misspelled departments key stops the run: exit 1, no change, no record' {
        $edited = New-EditedSandbox 'rbacGroupings.json' { param($text) $text -replace '"departments": \[', '"departmnets": [' }
        $run = Invoke-ToolkitScript -sandbox $edited -script 'Sync-ADGroups' -arguments '-site HQ' -state $state
        $run.exit | Should -Be 1
        $run.text | Should -Match "no 'departments' rules"
        $run.calls | Should -HaveCount 0
        $run.records | Should -HaveCount 0
    }

    It 'a rule with no targetGroup stops the run' {
        $edited = New-EditedSandbox 'rbacGroupings.json' { param($text) [regex]::new('"targetGroup": "[^"]+"').Replace($text, '"targetGroup": ""', 1) }
        $run = Invoke-ToolkitScript -sandbox $edited -script 'Sync-ADGroups' -arguments '-site HQ -scope departments' -state $state
        $run.exit | Should -Be 1
        $run.text | Should -Match 'a departments rule needs departmentName and targetGroup'
        $run.calls | Should -HaveCount 0
    }

    It 'a misspelled roles key (with a rolePrefix) stops the run' {
        $edited = New-EditedSandbox 'rbacGroupings.json' { param($text) $text -replace '"roles": \[', '"rolez": [' }
        $run = Invoke-ToolkitScript -sandbox $edited -script 'Sync-ADGroups' -arguments '-site HQ' -state $state
        $run.exit | Should -Be 1
        $run.text | Should -Match "no 'roles' rules"
        $run.calls | Should -HaveCount 0
    }
}

Describe 'Sync-ADGroups: role groups' {
    BeforeAll {
        $people = @(
            New-SyncUser 'tech1' 'Accounting' @((& $dpt 'ACCOUNTING'), (& $role 'OP_PAPER'), (& $role 'GLBL-PROD')) -title 'Technician, Maintenance'
            New-SyncUser 'odd1' 'Accounting' @((& $dpt 'ACCOUNTING')) -title 'Wizard'
            New-SyncUser 'svc1' 'Accounting' @((& $dpt 'ACCOUNTING'), (& $role 'OP_PAPER')) -title 'Service Account, Printers'
            New-SyncUser 'blank1' 'Accounting' @((& $dpt 'ACCOUNTING'), (& $role 'OP_PAPER'))
            New-SyncUser 'elec1' 'Accounting' @((& $dpt 'ACCOUNTING')) -title 'Electrician'
        )
        $state = New-SyncState $people ($deptGroups + $roleGroups) -missing 'HQ-RL-ELECTRICIAN'
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADGroups' -arguments '-site HQ' -state $state
    }

    It 'a title gets its role group and leaves its old one; the GLBL group it shares is never touched' {
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -Contain 'Add-ADGroupMember HQ-RL-TECHNICIAN add=tech1'
        $run.calls | Should -Contain 'Remove-ADGroupMember HQ-RL-OP_PAPER remove=tech1'
        $run.calls -match 'GLBL' | Should -BeNullOrEmpty
        @($run.records[0].items | Where-Object { $_.username -eq 'tech1' -and $_.scope -eq 'roles' -and $_.title -eq 'Technician, Maintenance' }) | Should -HaveCount 2
    }

    It 'a title with no rule goes to the ungrouped role group' {
        $run.calls | Should -Contain 'Add-ADGroupMember HQ-RL-UNGROUPED add=odd1'
    }

    It 'a blank or ignored title (service account) is left alone, its role groups untouched' {
        $run.calls -match 'svc1|blank1' | Should -BeNullOrEmpty
    }

    It 'a missing role group is warned and its people skipped; their department grouping still runs' {
        $run.calls -match 'elec1' | Should -BeNullOrEmpty
        @($run.records[0].warnings | Where-Object { $_.message -match "'HQ-RL-ELECTRICIAN' does not exist" }).Count | Should -BeGreaterOrEqual 1
        $run.records[0].inputs.scope | Should -Be 'all'
    }

    It '-scope departments touches no role group; -scope roles touches no department group' {
        $departments = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADGroups' -arguments '-site HQ -scope departments' -state $state
        $roles = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADGroups' -arguments '-site HQ -scope roles' -state $state
        $departments.calls -match 'HQ-RL-' | Should -BeNullOrEmpty
        $roles.calls | Should -HaveCount 3
        $roles.calls -match 'HQ-DPT-' | Should -BeNullOrEmpty
        $roles.records[0].inputs.scope | Should -Be 'roles'
    }

    It 'a site with departments and no roles runs under the default scope all' {
        $edited = New-EditedSandbox 'rbacGroupings.json' {
            param($text)
            $groupings = $text | ConvertFrom-Json
            foreach ($key in 'roles', 'rolePrefix', 'ungroupedRoleGroup', 'unmanagedRoleGroups') { $groupings.sites.HQ.PSObject.Properties.Remove($key) }
            ConvertTo-Json -InputObject $groupings -Depth 10
        }
        $fresh = @(New-SyncUser 'acct1' 'Accounting'; New-SyncUser 'acct2' 'Accounting'; New-SyncUser 'acct3' 'Accounting')
        $run = Invoke-ToolkitScript -sandbox $edited -script 'Sync-ADGroups' -arguments '-site HQ' -state (New-SyncState $fresh $deptGroups)
        $run.exit | Should -Be 0 -Because $run.text
        $run.records[0].inputs.scope | Should -Be 'all'
        @($run.calls -like 'Add-ADGroupMember *') | Should -HaveCount 3
        @($run.records[0].items | Where-Object { $_.scope -eq 'roles' }) | Should -HaveCount 0
    }

    It 'with employee standardizations switched off, a role rule for a non-standard title is not warned (it is when on), and ignoreTitles no longer applies' {
        $wizard = { param($text) $text -replace '"title": "Electrician",', '"title": "Wizard",' }
        $on = Invoke-ToolkitScript -sandbox (New-EditedSandbox 'rbacGroupings.json' $wizard) -script 'Sync-ADGroups' -arguments '-site HQ' -state $state
        @($on.records[0].warnings | Where-Object { $_.message -match 'role rules for titles not in employeeStandardizations.json: Wizard' }) | Should -HaveCount 1

        $offSandbox = New-EditedSandbox 'rbacGroupings.json' $wizard
        $environmentFile = Join-Path $offSandbox 'Configurations/ActiveDirectory/environment.json'
        Set-Content -LiteralPath $environmentFile -Value ((Get-Content -LiteralPath $environmentFile -Raw -Encoding UTF8) -replace '"employeeStandardizations": true', '"employeeStandardizations": false') -NoNewline -Encoding UTF8
        $off = Invoke-ToolkitScript -sandbox $offSandbox -script 'Sync-ADGroups' -arguments '-site HQ' -state $state
        $off.exit | Should -Be 0 -Because $off.text
        @($off.records[0].warnings | Where-Object { $_.message -match 'not in employeeStandardizations.json' }) | Should -HaveCount 0
        $off.text | Should -Not -Match 'not in employeeStandardizations.json'
        $off.calls -match 'blank1' | Should -BeNullOrEmpty -Because 'a blank title is still left alone'
        $off.calls -match 'svc1' | Should -Not -BeNullOrEmpty -Because 'the file is not read, so its ignoreTitles no longer keeps svc1 out'
        $off.calls | Should -Contain 'Add-ADGroupMember HQ-RL-TECHNICIAN add=tech1'
    }

    It 'switched on with no employeeStandardizations.json, a roles run stops (exit 1) before any change; a departments run goes ahead' {
        $noFileSandbox = New-ToolkitSandbox -path $TestDrive
        Remove-Item -LiteralPath (Join-Path $noFileSandbox 'Configurations/ActiveDirectory/employeeStandardizations.json')
        $roles = Invoke-ToolkitScript -sandbox $noFileSandbox -script 'Sync-ADGroups' -arguments '-site HQ' -state $state
        $roles.exit | Should -Be 1
        $roles.calls -like '*-ADGroupMember *' | Should -BeNullOrEmpty
        $roles.text | Should -Match 'no employeeStandardizations.json was found. Turn them off to proceed'
        $departments = Invoke-ToolkitScript -sandbox $noFileSandbox -script 'Sync-ADGroups' -arguments '-site HQ -scope departments' -state $state
        $departments.exit | Should -Be 0 -Because $departments.text
    }
}

Describe 'Sync-ADGroups: contacts' {
    BeforeAll {
        $contact = New-StubADObject -class contact -name 'Desk, Front' -ou $hqUsers -properties @{ Department = 'Accounting'; Title = 'Shift Leader'; memberOf = @(& $dpt 'IT') }
        $state = New-SyncState @($contact) ($deptGroups + $roleGroups)
    }

    It 'contacts are not grouped by default (groupContacts false)' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADGroups' -arguments '-site HQ' -state $state
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -HaveCount 0
        $run.records[0].counts.contacts | Should -Be 0
    }

    It 'groupContacts true: a contact joins its department and role groups and leaves its old one, through the member list by GUID' {
        $edited = New-EditedSandbox 'rbacGroupings.json' { param($text) $text -replace '"groupContacts": false', '"groupContacts": true' }
        $run = Invoke-ToolkitScript -sandbox $edited -script 'Sync-ADGroups' -arguments '-site HQ' -state $state
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -Contain 'Set-ADGroup HQ-DPT-ACCOUNTING add=Desk, Front'
        $run.calls | Should -Contain 'Set-ADGroup HQ-RL-SHIFT_LEADER add=Desk, Front'
        $run.calls | Should -Contain 'Set-ADGroup HQ-DPT-IT remove=Desk, Front'
        $run.calls -match 'object:' | Should -BeNullOrEmpty
        $run.records[0].counts.contacts | Should -Be 1
    }
}

Describe 'Sync-ADGroups: search scopes' {
    It 'skips rbacGroupings.json''s exclude scopes only: a contractor is grouped, admin and terminated accounts are not' {
        $people = @(
            New-SyncUser 'kmoss' 'Accounting'                                      # contractors scope: grouped
            New-SyncUser 'admjoe' 'Accounting'                                     # admin scope
            New-SyncUser 'termed1' 'Accounting' @() "OU=terminated,OU=IT,$hqUsers" # terminated scope
        )
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADGroups' -arguments '-site HQ' -state (New-SyncState $people $deptGroups)
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -Contain 'Add-ADGroupMember HQ-DPT-ACCOUNTING add=kmoss'
        $run.calls -match 'admjoe|termed1' | Should -BeNullOrEmpty
        $run.records[0].counts.excluded | Should -Be 2
        ($run.records[0].inputs.exclude -join ',') | Should -Be 'service,admin,test,ras,terminated'
    }
}
