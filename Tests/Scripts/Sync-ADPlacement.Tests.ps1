# Sync-ADPlacement end to end against the stub AD: accounts moved into their
# department OUs, the ones left in place, -WhatIf, a failed and a killed run. Site HQ of the made-up configs
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '../Stubs/ActiveDirectory/ActiveDirectory.psd1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    $hqUsers = 'OU=users,OU=hq,OU=Example,DC=example,DC=test'
    $hq01 = "OU=HQ01,$hqUsers"
    $lineOU = "OU=line 1,OU=production,$hq01"

    function New-PlacedUser([string]$sam, [string]$department, [string]$company, [string]$ou, [bool]$enabled = $true) {
        $user = New-StubADObject -class user -name "User $sam" -username $sam -ou $ou -properties @{ Department = $department; Company = $company }
        $user.Enabled = $enabled
        $user
    }

    $objects = @(
        # The department OUs that exist; HQ02's leadership training OU doesn't
        New-StubADObject -class organizationalUnit -name 'line 1' -ou "OU=production,$hq01"
        New-StubADObject -class organizationalUnit -name 'it' -ou $hqUsers
        New-StubADObject -class organizationalUnit -name 'accounting' -ou $hq01
        New-StubADObject -class organizationalUnit -name 'shipping' -ou $hq01
        New-PlacedUser 'p1' 'Production, Line 1' 'Example Fiber LLC' "OU=hq01,$hqUsers"        # a stray in the company OU: moved
        New-PlacedUser 'p2' 'production,  line 1' 'Example Fiber LLC' $lineOU                   # already there (any case): left
        New-PlacedUser 'p3' 'IT' 'Example Fiber LLC' "OU=hq01,$hqUsers"                         # alias of Information Technology
        New-PlacedUser 'p4' 'Maint' 'Example Fiber LLC' "OU=hq01,$hqUsers"                      # not a standard department
        New-PlacedUser 'p5' 'Accounting' 'Example Fiber LLC' "OU=hq01,$hqUsers" $false          # disabled: never moved
        New-PlacedUser 'hq-svc-x' 'Accounting' 'Example Fiber LLC' "OU=hq01,$hqUsers"           # service scope
        New-PlacedUser 'kmoss' 'Accounting' 'Example Fiber LLC' "OU=hq01,$hqUsers"              # contractor: placed
        New-PlacedUser 'p8' 'Leadership Training' 'Example Chem LLC' "OU=hq02,$hqUsers"         # its OU doesn't exist
        New-PlacedUser 'p9' 'Shipping' '' "OU=hq01,$hqUsers"                                    # no company for {company}
        New-StubADObject -class contact -name 'Desk, Weigh' -ou "OU=hq01,$hqUsers" -properties @{ Department = 'Shipping'; Company = 'Example Fiber LLC' }
    )
}

AfterAll {
    Remove-Module ActiveDirectory -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name stub -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Sync-ADPlacement: a normal run' {
    BeforeAll {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADPlacement' -arguments '-site HQ' -state @{ objects = $objects }
        $record = $run.records[0]
    }

    It 'strays move to their department OU ({company} from the AD company; an alias is read as its department), contacts too' {
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -Contain "Move-ADObject CN=User p1,OU=hq01,$hqUsers -> $lineOU"
        $run.calls | Should -Contain "Move-ADObject CN=User p3,OU=hq01,$hqUsers -> OU=it,$hqUsers"
        $run.calls | Should -Contain "Move-ADObject CN=Desk\, Weigh,OU=hq01,$hqUsers -> OU=shipping,$hq01"
    }

    It 'already placed, disabled and service accounts are left; a contractor is placed' {
        $run.calls -match 'User p2,|User p5,|User hq-svc-x,' | Should -BeNullOrEmpty
        $run.calls | Should -Contain "Move-ADObject CN=User kmoss,OU=hq01,$hqUsers -> OU=accounting,$hq01"
        $record.counts.placed | Should -Be 1
        $record.counts.excluded | Should -Be 2
        $record.counts.moved | Should -Be 4
    }

    It 'an unknown department, a missing OU and no company are left in place, each listed once in the warnings' {
        $run.calls -match 'User p4,|User p8,|User p9,' | Should -BeNullOrEmpty
        $record.counts.skipped | Should -Be 3
        @($record.warnings | Where-Object { $_.message -match "department 'Maint' isn't in employeeStandardizations.json \(1 account\)" }) | Should -HaveCount 1
        @($record.warnings | Where-Object { $_.message -match "OU=leadership training,OU=HQ02.* doesn't exist" }) | Should -HaveCount 1
        @($record.warnings | Where-Object { $_.message -match 'no company OU' }) | Should -HaveCount 1
    }

    It 'the record holds each move (from, to, department), the scopes it skipped, and its name' {
        $move = @($record.items | Where-Object { $_.username -eq 'p1' })[0]
        $move.from | Should -Be "OU=hq01,$hqUsers"
        $move.to | Should -Be $lineOU
        $move.department | Should -Be 'Production, Line 1'
        $move.outcome | Should -Be 'done'
        ($record.inputs.exclude -join ',') | Should -Be 'service,admin,test,ras,terminated'
        @(Get-ChildItem -LiteralPath (Join-Path $sandbox 'Logs/ActiveDirectory/Sync-ADPlacement') -Filter '*.json')[-1].Name | Should -BeLike 'Placement Record *_?????? - HQ - *.json'
    }

    It 'each account left in place is a record item naming it, its OU and the reason, and a console line' {
        $left = @($record.items | Where-Object { $_.outcome -eq 'leftInPlace' })
        $left | Should -HaveCount 3
        $p8 = @($left | Where-Object { $_.username -eq 'p8' })[0]
        $p8.department | Should -Be 'Leadership Training'
        $p8.from | Should -Be "OU=hq02,$hqUsers"
        $p8.reason | Should -Match "OU=leadership training,OU=HQ02.*doesn't exist"
        @($left | Where-Object { $_.username -eq 'p4' })[0].reason | Should -Match "department 'Maint'"
        $run.text | Should -Match 'left\s+User p9\s+no company OU'
    }
}

Describe 'Sync-ADPlacement: -WhatIf, failures and standardizations off' {
    It '-WhatIf: nothing moved, every move recorded as what would happen' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADPlacement' -arguments '-site HQ -WhatIf' -state @{ objects = $objects }
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -HaveCount 0
        $run.records[0].whatIf | Should -BeTrue
        $run.records[0].counts.moved | Should -Be 4
    }

    It 'a failed move stops the run (exit 1), earlier moves recorded, the failed one too' {
        $state = @{ objects = $objects; fail = @(@{ command = 'Move-ADObject'; match = '*User p3,*'; error = 'Access is denied' }) }
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADPlacement' -arguments '-site HQ' -state $state
        $run.exit | Should -Be 1
        $run.records[0].result | Should -Be 'failed'
        @($run.records[0].items | Where-Object { $_.outcome -eq 'failed' })[0].username | Should -Be 'p3'
        @($run.records[0].items | Where-Object { $_.outcome -eq 'done' })[0].username | Should -Be 'p1'
        $run.calls -match 'kmoss' | Should -BeNullOrEmpty
    }

    It 'killed at its second move, it leaves a record holding the first move' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADPlacement' -arguments '-site HQ' -state @{ objects = $objects; exitOn = @(@{ command = 'Move-ADObject'; count = 2 }) }
        $run.exit | Should -Be 9
        $run.records[0].result | Should -Be 'incomplete'
        @($run.records[0].items | Where-Object { $_.outcome -eq 'done' }) | Should -HaveCount 1
        $run.records[0].counts.moved | Should -Be 1
    }

    It 'with employee standardizations switched off it stops (exit 1) before any move, and says why' {
        $offSandbox = New-ToolkitSandbox -path $TestDrive -configEdits @{ 'ActiveDirectory/environment.json' = '"employeeStandardizations": true', '"employeeStandardizations": false' }
        $run = Invoke-ToolkitScript -sandbox $offSandbox -script 'Sync-ADPlacement' -arguments '-site HQ' -state @{ objects = $objects }
        $run.exit | Should -Be 1
        $run.calls | Should -HaveCount 0
        $run.text | Should -Match "Employee standardizations are off \(employeeStandardizations in environment.json\), so there's nothing to place by"
    }

    It 'switched on with no employeeStandardizations.json it stops (exit 1) before any move, and says how to proceed' {
        $noFileSandbox = New-ToolkitSandbox -path $TestDrive
        Remove-Item -LiteralPath (Join-Path $noFileSandbox 'Configurations/ActiveDirectory/employeeStandardizations.json')
        $run = Invoke-ToolkitScript -sandbox $noFileSandbox -script 'Sync-ADPlacement' -arguments '-site HQ' -state @{ objects = $objects }
        $run.exit | Should -Be 1
        $run.calls | Should -HaveCount 0
        $run.text | Should -Match 'no employeeStandardizations.json was found. Turn them off to proceed'
    }
}
