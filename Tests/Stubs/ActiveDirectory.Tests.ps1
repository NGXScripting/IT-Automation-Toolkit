<#
    The stub AD and the harness themselves. The stub must fail the way AD fails (the table in the stub's
    header), or a test passes against kindness the real cmdlets don't show (a past bug hid in that gap).
#>

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot 'ActiveDirectory/ActiveDirectory.psd1') -Force
    $base = 'OU=Example,DC=example,DC=test'
    $hqUsers = "OU=users,OU=hq,$base"
    $newState = {
        $global:stub = @{
            objects = @(
                New-StubADObject -class organizationalUnit -name 'HQ01' -ou $hqUsers
                New-StubADObject -class user -name 'Doe, John' -username 'jdoe1' -ou "OU=HQ01,$hqUsers" -properties @{ title = 'Electrician' }
                New-StubADObject -class contact -name 'Vendor, Vic' -ou "OU=HQ01,$hqUsers"
                New-StubADObject -class group -name 'HQ-DPT-IT' -ou "OU=groups,OU=hq,$base"
            )
        }
    }
}

AfterAll {
    Remove-Module ActiveDirectory -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name stub -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Stub AD: fails the way AD fails' {
    BeforeEach { & $newState }

    It '-Identity for a missing object throws ADIdentityNotFoundException, even with -ErrorAction SilentlyContinue' {
        # In a runspace of its own: inside Pester's try any error is caught, so a swallowed one couldn't show here
        $runspace = [powershell]::Create()
        [void]$runspace.AddScript("Import-Module '$(Join-Path $PSScriptRoot 'ActiveDirectory/ActiveDirectory.psd1')'; `$global:stub = @{ objects = @() }; Get-ADUser -Identity 'nobody' -ErrorAction SilentlyContinue")
        [void]$runspace.Invoke()
        $errors = @($runspace.Streams.Error)
        $runspace.Dispose()
        $errors | Should -HaveCount 1
        $errors[0].Exception.GetType().Name | Should -Be 'ADIdentityNotFoundException'
        $caught = $null
        try { Get-ADUser -Identity 'nobody' -ErrorAction SilentlyContinue } catch { $caught = $_ }
        $caught.Exception.GetType().Name | Should -Be 'ADIdentityNotFoundException' -Because 'the toolkit catches it by type name'
        { Get-ADGroup -Identity 'HQ-DPT-NONE' } | Should -Throw '*Cannot find an object*'
        { Get-ADObject -Identity 'jdoe1' } | Should -Throw -Because 'Get-ADObject takes a DN or GUID, not a username'
    }

    It 'finds by username, DN, GUID (bare or AD''s GUID= form) or the object itself' {
        $user = Get-ADUser -Identity 'jdoe1'
        (Get-ADUser -Identity $user.DistinguishedName).SamAccountName | Should -Be 'jdoe1'
        (Get-ADUser -Identity $user.ObjectGUID).SamAccountName | Should -Be 'jdoe1'
        (Get-ADObject -Identity $user).SamAccountName | Should -Be 'jdoe1'
        (Get-ADObject -Identity "<GUID=$($user.ObjectGUID)>").SamAccountName | Should -Be 'jdoe1'
    }

    It 'a -Filter or -LDAPFilter that finds nothing returns nothing, no error' {
        @(Get-ADUser -Filter "displayname -eq 'Nobody, None'") | Should -HaveCount 0
        @(Get-ADObject -LDAPFilter '(sAMAccountName=nobody)') | Should -HaveCount 0
    }

    It 'reads the filters the toolkit uses' {
        @(Get-ADUser -SearchBase $hqUsers -Filter *) | Should -HaveCount 1
        @(Get-ADUser -Filter "displayname -eq 'Doe, John'").SamAccountName | Should -Be 'jdoe1'
        @(Get-ADObject -SearchBase $hqUsers -LDAPFilter '(&(objectCategory=person)(objectClass=contact))').Name | Should -Be 'Vendor, Vic'
        @(Get-ADObject -SearchBase $base -LDAPFilter '(&(|(objectClass=user)(objectClass=contact))(displayName=*doe*))').Name | Should -Be 'Doe, John'
        [bool](Get-ADObject -LDAPFilter '(sAMAccountName=jdoe1)') | Should -BeTrue
    }

    It 'a filter it can''t read throws, rather than finding nothing' {
        { Get-ADUser -Filter 'title -ne "x" -and enabled -eq $true' } | Should -Throw "*can't read the filter*"
    }

    It 'a -SearchBase that doesn''t exist throws' {
        { Get-ADUser -SearchBase "OU=nowhere,$base" -Filter * } | Should -Throw '*Directory object not found*'
    }

    It '-Properties naming no attribute throws; Get-ADObject refuses user-only properties' {
        { Get-ADUser -Identity 'jdoe1' -Properties 'titel' } | Should -Throw '*properties are invalid*'
        { Get-ADObject -Identity (Get-ADUser -Identity 'jdoe1') -Properties 'Enabled' } | Should -Throw '*properties are invalid*'
    }

    It 'a multi-valued attribute comes back as a collection, and an empty one as null' {
        (Get-ADUser -Identity 'jdoe1' -Properties memberOf).memberOf | Should -BeNullOrEmpty
        Add-ADGroupMember -Identity 'HQ-DPT-IT' -Members (Get-ADUser -Identity 'jdoe1').ObjectGUID
        (Get-ADUser -Identity 'jdoe1' -Properties memberOf).memberOf.GetType().Name | Should -Be 'ADPropertyValueCollection'
    }

    It 'adding an existing member throws, and so does removing a non-member' {
        $guid = (Get-ADUser -Identity 'jdoe1').ObjectGUID
        Add-ADGroupMember -Identity 'HQ-DPT-IT' -Members $guid
        { Add-ADGroupMember -Identity 'HQ-DPT-IT' -Members $guid } | Should -Throw '*already a member*'
        Remove-ADGroupMember -Identity 'HQ-DPT-IT' -Members $guid -Confirm:$false
        { Set-ADGroup -Identity 'HQ-DPT-IT' -Remove @{ member = $guid } } | Should -Throw '*not a member*'
    }

    It 'a name taken in the target OU throws for New-ADUser and Rename-ADObject; a missing OU throws for New-ADObject' {
        { New-ADUser -Name 'Doe, John' -Path "OU=HQ01,$hqUsers" -SamAccountName 'jdoe9' } | Should -Throw '*already in use*'
        { Rename-ADObject -Identity (Get-ADUser -Identity 'jdoe1').DistinguishedName -NewName 'Vendor, Vic' } | Should -Throw '*already in use*'
        { New-ADObject -Type contact -Name 'New, Ned' -Path "OU=nowhere,$base" } | Should -Throw '*Directory object not found*'
    }

    It 'a move or rename updates the DN, and every manager and membership pointing at it' {
        $global:stub.objects += New-StubADObject -class user -name 'Report, Rae' -username 'rrae' -ou "OU=HQ01,$hqUsers" -properties @{ manager = "CN=Doe\, John,OU=HQ01,$hqUsers" }
        Add-ADGroupMember -Identity 'HQ-DPT-IT' -Members 'jdoe1'
        Move-ADObject -Identity "CN=Doe\, John,OU=HQ01,$hqUsers" -TargetPath $hqUsers
        (Get-ADUser -Identity 'rrae' -Properties manager).manager | Should -Be "CN=Doe\, John,$hqUsers"
        (Get-ADGroup -Identity 'HQ-DPT-IT' -Properties member).member | Should -Be "CN=Doe\, John,$hqUsers"
        @(Get-ADUser -Filter 'DirectReports -like "*"').SamAccountName | Should -Be 'jdoe1'
    }

    It 'logs each write once it happens, and none under -WhatIf' {
        # In a runspace of its own, on the same state: "What if:" goes straight to the console, no redirect catches it,
        # and a runspace with no host has no console to print it on
        $runspace = [powershell]::Create()
        [void]$runspace.AddScript("param(`$state) `$global:stub = `$state; Import-Module '$(Join-Path $PSScriptRoot 'ActiveDirectory/ActiveDirectory.psd1')'; Set-ADUser -Identity 'jdoe1' -Replace @{ title = 'Shift Leader' } -WhatIf").AddArgument($global:stub)
        [void]$runspace.Invoke()
        $errors = @($runspace.Streams.Error)
        $runspace.Dispose()
        $errors | Should -HaveCount 0
        $global:stub.calls | Should -BeNullOrEmpty
        (Get-ADUser -Identity 'jdoe1' -Properties title).title | Should -Be 'Electrician'
        Set-ADUser -Identity 'jdoe1' -Replace @{ title = 'Shift Leader' }
        $global:stub.calls | Should -Be "Set-ADUser CN=Doe\, John,OU=HQ01,$hqUsers replace=title clear="
        (Get-ADUser -Identity 'jdoe1' -Properties title).title | Should -Be 'Shift Leader'
    }

    It 'a fail rule throws the named exception type for the matching call only' {
        $global:stub.fail = @(@{ command = 'New-ADUser'; match = '*Down\, Dan*'; error = 'ADServerDownException' })
        $caught = $null
        try { New-ADUser -Name 'Down, Dan' -Path "OU=HQ01,$hqUsers" -SamAccountName 'ddan' -ErrorAction SilentlyContinue } catch { $caught = $_ }
        $caught.Exception.GetType().Name | Should -Be 'ADServerDownException'
        { New-ADUser -Name 'Up, Una' -Path "OU=HQ01,$hqUsers" -SamAccountName 'uuna' } | Should -Not -Throw
    }
}

Describe 'Harness: New-ToolkitSandbox' {
    It 'Find-TestModule takes the newest copy in Dependencies, else the newest installed one at the minimum version' {
        . (Join-Path $PSScriptRoot '../Helpers/Find-TestModule.ps1')
        $fakeRoot = Join-Path $TestDrive 'find-root'
        foreach ($version in '1.0', '2.0') {
            $folder = New-Item -ItemType Directory -Path (Join-Path $fakeRoot "Dependencies/FakeModule/$version") -Force
            Set-Content -LiteralPath (Join-Path $folder.FullName 'FakeModule.psd1') -Value "@{ ModuleVersion = '$version' }"
        }
        (Find-TestModule -name 'FakeModule' -root $fakeRoot).Directory.Name | Should -Be '2.0'

        # Not bundled: an installed module is used, unless it is older than the minimum
        $installed = Find-TestModule -name 'Microsoft.PowerShell.Utility' -root $fakeRoot
        $installed.Name | Should -Be 'Microsoft.PowerShell.Utility.psd1'
        Find-TestModule -name 'Microsoft.PowerShell.Utility' -root $fakeRoot -minimumVersion '999.0' | Should -BeNullOrEmpty
        Find-TestModule -name 'NoSuchModule' -root $fakeRoot | Should -BeNullOrEmpty
    }

    It '-realExcel holds the bundled ImportExcel, the stub otherwise; several config edits to one file apply in turn' {
        $stubbed = New-ToolkitSandbox -path $TestDrive
        $real = New-ToolkitSandbox -path $TestDrive -realExcel -configEdits @{ 'ActiveDirectory/reports.json' = @('"defaultProfile": "hr"', '"defaultProfile": "it"', '"sortDescending": false', '"sortDescending": true') }
        Test-Path -LiteralPath (Join-Path $stubbed 'Dependencies/ImportExcel/ImportExcel.psm1') | Should -BeTrue
        @(Get-ChildItem -LiteralPath (Join-Path $real 'Dependencies/ImportExcel') -Filter 'EPPlus.dll' -File -Recurse) | Should -HaveCount 1
        $reports = Get-Content -LiteralPath (Join-Path $real 'Configurations/ActiveDirectory/reports.json') -Raw | ConvertFrom-Json
        $reports.defaults.defaultProfile | Should -Be 'it'
        $reports.defaults.sortDescending | Should -BeTrue
        # Autofit needs GDI+, which isn't there off Windows
        $reports.defaults.excel.autoSize | Should -Be ([Environment]::OSVersion.Platform -eq 'Win32NT')
    }

    It 'no test loads ImportExcel into the test process from a sandbox: Windows keeps a loaded EPPlus.dll locked, so its TestDrive could not be deleted' {
        # Every in-process import goes through Find-TestModule on the repo (its Dependencies, or the installed module)
        $testFiles = @(Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot '..') -Recurse -File -Filter '*.Tests.ps1')
        $testFiles | Should -Not -BeNullOrEmpty
        $fromSandbox = foreach ($file in $testFiles) {
            @([IO.File]::ReadAllLines($file.FullName) | Where-Object { $_ -match '^\s*Import-Module .*ImportExcel' -and $_ -notmatch "Find-TestModule -name 'ImportExcel' -root \(Join-Path \`$PSScriptRoot" }) | ForEach-Object { "$($file.Name): $($_.Trim())" }
        }
        @($fromSandbox) | Should -BeNullOrEmpty
    }
}

Describe 'Harness: Get-ScriptFunction' {
    It 'takes a function out of a script into the caller''s scope, and a missing name throws' {
        $repoScript = Join-Path $PSScriptRoot '../../Scripts/ActiveDirectory/Update-ADEmployee.ps1'
        . (Get-ScriptFunction -path $repoScript -name 'Compare-Properties')
        Get-Command Compare-Properties -CommandType Function | Should -Not -BeNullOrEmpty
        { Get-ScriptFunction -path $repoScript -name 'Compare-Nothing' } | Should -Throw '*Compare-Nothing*'
    }
}

Describe 'Harness: ConvertFrom-ChildErrorText' {
    It 'drops 5.1''s CLIXML copy of the console and progress, keeps the text before it and the error records' {
        # Shaped like a real Windows PowerShell 5.1 run of Convert-ADAccount: progress, a Write-Host line, then errors
        $block = '<Objs Version="1.1.0.1" xmlns="http://schemas.microsoft.com/powershell/2004/04">' +
            '<Obj S="progress" RefId="0"><TN RefId="0"><T>System.Management.Automation.PSCustomObject</T></TN><MS><I64 N="SourceId">1</I64></MS></Obj>' +
            '<Obj S="information" RefId="1"><ToString>_x000A_CONVERSION FAILED</ToString><Props><Obj N="MessageData" RefId="2"><ToString>_x000A_CONVERSION FAILED</ToString><Props><S N="Message">_x000A_CONVERSION FAILED</S></Props></Obj></Props></Obj>' +
            '<S S="Error">a real error_x000D__x000A_</S><Obj S="Error" RefId="3"><ToString>another error</ToString></Obj></Objs>'
        $text = ConvertFrom-ChildErrorText -text ("written before`r`n#< CLIXML`r`n" + $block)
        $text | Should -Match 'written before'
        $text | Should -Match 'a real error'
        $text | Should -Match 'another error'
        $text | Should -Not -Match 'CONVERSION FAILED|CLIXML|Objs'
    }

    It 'leaves text with no block, or a block it can''t read, as it is' {
        ConvertFrom-ChildErrorText -text 'plain error' | Should -Be 'plain error'
        ConvertFrom-ChildErrorText -text 'x #< CLIXML <broken' | Should -Be 'x #< CLIXML <broken'
        ConvertFrom-ChildErrorText -text '' | Should -Be ''
    }
}

Describe 'Harness: Invoke-Tests' {
    It 'a -Path that finds no tests fails the run, never passes it' {
        $shell = [Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
        $shellName = if ($PSVersionTable.PSEdition -eq 'Core') { 'pwsh' } else { 'powershell' }
        # A process of its own with no window, as Invoke-ToolkitScript starts scripts: a 5.1 child sharing the console
        # prints the inner run's "No test files were found" on screen however its output is captured
        $startInfo = [System.Diagnostics.ProcessStartInfo]::new($shell)
        $startInfo.Arguments = "-NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$(Join-Path $PSScriptRoot '../Invoke-Tests.ps1')`" -Shell $shellName -Path NoSuch.Tests.ps1 -Output None"
        $startInfo.UseShellExecute = $false
        $startInfo.CreateNoWindow = $true
        $startInfo.RedirectStandardOutput = $true
        $startInfo.RedirectStandardError = $true
        $process = [System.Diagnostics.Process]::Start($startInfo)
        # Both read at once, so a full error pipe can't stall it
        $outputRead = $process.StandardOutput.ReadToEndAsync()
        $errorRead = $process.StandardError.ReadToEndAsync()
        $process.WaitForExit()
        $exitCode = $process.ExitCode
        $process.Dispose()
        $exitCode | Should -Be 1 -Because ($outputRead.Result + $errorRead.Result)
    }
}

Describe 'Harness: a script end to end against the stub (Sync-ADPlacement)' {
    BeforeAll {
        $sandbox = New-ToolkitSandbox -path $TestDrive
        $objects = @(
            New-StubADObject -class organizationalUnit -name 'shipping' -ou "OU=HQ01,$hqUsers"
            New-StubADObject -class user -name 'Mover, Max' -username 'mmax' -ou "OU=HQ01,$hqUsers" -properties @{ Department = 'Shipping'; Company = 'Example Fiber LLC' }
            New-StubADObject -class user -name 'Placed, Pia' -username 'ppia' -ou "OU=shipping,OU=HQ01,$hqUsers" -properties @{ Department = 'Shipping'; Company = 'Example Fiber LLC' }
        )
    }

    It 'loads the stub from the sandbox''s Dependencies, moves the one account out of place, and records it' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADPlacement' -arguments '-site HQ' -state @{ objects = $objects }
        $run.exit | Should -Be 0 -Because $run.text
        $run.calls | Should -Be "Move-ADObject CN=Mover\, Max,OU=HQ01,$hqUsers -> OU=shipping,OU=HQ01,$hqUsers"
        $run.records | Should -HaveCount 1
        $run.records[0].counts.moved | Should -Be 1
    }

    It 'the console text is captured, not shown: the banner, the move and the summary' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADPlacement' -arguments '-site HQ' -state @{ objects = $objects }
        $run.text | Should -Match 'Sync-ADPlacement \d+\.\d+\.\d+'
        $run.text | Should -Match 'moved\s+Mover, Max'
        $run.text | Should -Match 'Moved 1'
    }

    It 'a killed run (exitOn) ends the process mid-run, and its calls are still reported' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADPlacement' -arguments '-site HQ' -state @{ objects = $objects; exitOn = @(@{ command = 'Move-ADObject'; count = 1 }) }
        $run.exit | Should -Be 9
        $run.calls | Should -HaveCount 1
        $run.records[0].counts.moved | Should -Be 0 -Because 'the record is rewritten after each move, and the process ended first'
    }

    It 'a prompt with no answer left stops the run as PROMPTED' {
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADPlacement' -state @{ objects = $objects }
        $run.exit | Should -Not -Be 0
        $run.text | Should -Match 'PROMPTED|No site code'
    }

    It 'a script''s console lines come back once and its errors are kept, in 5.1 and 7' {
        Set-Content -LiteralPath (Join-Path $sandbox 'Scripts/ActiveDirectory/Write-Both.ps1') -Value "Write-Host 'a host line'; Write-Error 'a real error'; exit 3"
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Write-Both'
        $run.exit | Should -Be 3
        [regex]::Matches($run.text, 'a host line').Count | Should -Be 1 -Because $run.text
        $run.text | Should -Match 'a real error'
        $run.text | Should -Not -Match 'CLIXML'
    }

    It 'a script still running at the time limit is stopped and reported as a timeout, with what it wrote' {
        Set-Content -LiteralPath (Join-Path $sandbox 'Scripts/ActiveDirectory/Wait-Forever.ps1') -Value "'started'; Start-Sleep -Seconds 120"
        $timer = [Diagnostics.Stopwatch]::StartNew()
        $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Wait-Forever' -timeoutSeconds 3
        $timer.Stop()
        $run.exit | Should -Be 'timeout'
        $run.text | Should -Match 'started'
        $timer.Elapsed.TotalSeconds | Should -BeLessThan 60
    }
}
