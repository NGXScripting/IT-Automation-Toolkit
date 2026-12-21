# Show-ChangeSummary (Update-ADEmployee.ps1): the end-of-run summary of what changed, as a grid or a table
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
    . (Get-ScriptFunction -path (Join-Path $sandbox 'Scripts/ActiveDirectory/Update-ADEmployee.ps1') -name 'Show-ChangeSummary')
    $attributeMap = Get-AttributeMap -config (Get-ToolkitConfig -system 'ActiveDirectory' -configs 'attributes')
    # Stand-ins that keep what they're handed: the grid's rows, and the table's text (Out-Host prints blanks when output is redirected)
    function Out-GridView { param($Title) $script:gridRows = @($input) }
    function Out-Host { $script:hostText = $input | Out-String }

    $hqUsers = 'OU=users,OU=hq,OU=Example,DC=example,DC=test'
    $change = { param($attribute, $old, $new) [PSCustomObject]@{ attribute = $attribute; old = $old; new = $new } }
    $items = @(
        [PSCustomObject]@{ employee = 'Hire, Hank'; type = 'user'; outcome = 'created'; username = 'hire1'; detail = ''; ou = "OU=line 1,OU=production,OU=HQ01,$hqUsers"; changes = @(
                & $change 'displayName' '' 'Hire, Hank'
                & $change 'givenName' '' 'Hank'
                & $change 'title' '' 'Shift Leader'
                & $change 'department' '' 'Production, Line 1'
                & $change 'description' '' 'Lead the shift'
                & $change 'manager' '' "CN=Boss\, Big,OU=HQ01,$hqUsers"
                & $change 'comment' '' 'Scripted Modification - Creation'
                & $change 'streetAddress' '' '1 Example Way'
                & $change 'company' '' 'Example Fiber LLC'
            )
        }
        [PSCustomObject]@{ employee = 'Doe, John'; type = 'user'; outcome = 'updated'; username = ''; detail = ''; changes = @(
                & $change 'title' 'Operator' 'Technician'
                & $change 'manager' "CN=Old\, Boss,OU=HQ01,$hqUsers" "CN=New\, Boss,OU=HQ01,$hqUsers"
                & $change 'extensionAttribute6' '' 'B'
                & $change 'someOddAttribute' 'x' 'y'
            ); placement = [PSCustomObject]@{ from = "CN=Doe\, John,OU=HQ01,$hqUsers"; to = "OU=line 1,OU=production,OU=HQ01,$hqUsers"; outcome = 'done'; reason = '' }
        }
        [PSCustomObject]@{ employee = 'Still, Stan'; type = 'user'; outcome = 'noChange'; username = ''; detail = ''; changes = @()
            placement = [PSCustomObject]@{ from = "CN=Still\, Stan,OU=HQ01,$hqUsers"; to = "OU=shipping,OU=HQ01,$hqUsers"; outcome = 'done'; reason = '' }
        }
        [PSCustomObject]@{ employee = 'Left, Lou'; type = 'user'; outcome = 'noChange'; username = ''; detail = ''; changes = @()
            placement = [PSCustomObject]@{ from = $null; to = $null; outcome = 'leftInPlace'; reason = 'no OU' }
        }
        [PSCustomObject]@{ employee = 'Same, Sue'; type = 'user'; outcome = 'noChange'; username = ''; detail = ''; changes = @() }
        [PSCustomObject]@{ employee = 'Held, Hal'; type = ''; outcome = 'skipped'; username = ''; detail = 'held'; changes = @() }
        [PSCustomObject]@{ employee = 'Card, Cal'; type = 'contact'; outcome = 'created'; username = ''; detail = ''; ou = "OU=HQ01,$hqUsers"; changes = @(& $change 'title' '' 'Shift Leader') }
    )
}

Describe 'Show-ChangeSummary' {
    BeforeAll {
        $script:gridRows = @()
        Show-ChangeSummary -items $items -attributeMap $attributeMap -view 'grid'
        $grid = @{}
        foreach ($row in $script:gridRows) { $grid[$row.Employee] = $row }
    }

    It 'grid: one row per person with a change or a move (no-change, left-in-place and held rows left out), sorted by name; created and updated actions' {
        @($script:gridRows.Employee) -join '|' | Should -Be 'Card, Cal|Doe, John|Hire, Hank|Still, Stan'
        $grid['Hire, Hank'].Action | Should -Be 'created user hire1'
        $grid['Card, Cal'].Action | Should -Be 'created contact'
        $grid['Doe, John'].Action | Should -Be 'updated'
        $grid['Still, Stan'].Action | Should -Be 'moved'
    }

    It 'grid: columns are attributes.json headers in its order, unknown attributes after them by AD name, OU last; summary false entries left out' {
        @($script:gridRows[0].PSObject.Properties.Name) -join '|' | Should -Be 'Employee|Action|Company|Department|Job Title|Description|Manager|Shift Grade|someOddAttribute|OU'
    }

    It "grid: updates read 'old → new' ((blank) for an empty old value), new accounts their values, managers as names; OU is where a new account went or an update's move, nearest four OUs first" {
        $arrow = [char]0x2192
        $grid['Doe, John'].'Job Title' | Should -Be "Operator $arrow Technician"
        $grid['Doe, John'].Manager | Should -Be "Old, Boss $arrow New, Boss"
        $grid['Doe, John'].'Shift Grade' | Should -Be "(blank) $arrow B"
        $grid['Hire, Hank'].Manager | Should -Be 'Boss, Big'
        $grid['Hire, Hank'].Company | Should -Be 'Example Fiber LLC'
        $grid['Hire, Hank'].'Job Title' | Should -Be 'Shift Leader'
        $grid['Hire, Hank'].OU | Should -Be 'line 1 > production > HQ01 > users'
        $grid['Doe, John'].OU | Should -Be "HQ01 > users > hq > Example $arrow line 1 > production > HQ01 > users"
        $grid['Still, Stan'].OU | Should -Be "HQ01 > users > hq > Example $arrow shipping > HQ01 > users > hq"
        $grid['Still, Stan'].'Job Title' | Should -Be ''
    }

    It 'table: one block per person with only the filled cells; nothing to show says so' {
        Show-ChangeSummary -items $items -attributeMap $attributeMap -view 'table'
        $script:hostText | Should -Match "Job Title\s+: Operator $([char]0x2192) Technician"
        $stanBlock = ($script:hostText -split 'Employee\s+:') | Where-Object { $_ -match '^\s*Still, Stan' }
        $stanBlock | Should -Not -BeNullOrEmpty
        $stanBlock | Should -Not -Match 'Job Title'
        $stanBlock | Should -Match 'OU\s+: HQ01'
        (& { Show-ChangeSummary -items @($items[4]) -attributeMap $attributeMap -view 'grid' } 6>&1 | Out-String) | Should -Match 'No attribute changes were made'
    }

    It 'a grid that cannot open (no desktop session) is a warning that points to the run record' {
        function Out-GridView { param($Title) throw 'Out-GridView needs a desktop session' }
        $text = & { Show-ChangeSummary -items $items -attributeMap $attributeMap -view 'grid' } 6>&1 | Out-String
        $text | Should -Match 'The change grid could not open \(Out-GridView needs a desktop session\)\. Every change is in the run record\.'
    }

    It "a cleared attribute reads 'old → (cleared)'" {
        $cleared = [PSCustomObject]@{ employee = 'Clear, Carl'; type = 'user'; outcome = 'updated'; username = ''; detail = ''; changes = @(
                (& $change 'mobile' '555-555-0100' '') | Add-Member -PassThru -NotePropertyName cleared -NotePropertyValue $true)
        }
        Show-ChangeSummary -items @($cleared) -attributeMap $attributeMap -view 'grid'
        $script:gridRows[0].Mobile | Should -Be "555-555-0100 $([char]0x2192) (cleared)"
    }
}
