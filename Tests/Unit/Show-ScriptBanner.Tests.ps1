# Show-ScriptBanner (ITAT.Global.Core): the banner every script starts with.
BeforeDiscovery {
    # The six scripts and their synopses, which the banner prints whole as Purpose
    $scripts = @(
        @{ name = 'Export-ADReport'; synopsis = 'Exports Active Directory users and contacts to a formatted Excel report.' }
        @{ name = 'Update-ADEmployee'; synopsis = 'Updates Active Directory users and contacts from a spreadsheet, and optionally creates accounts for anyone in the sheet who is not yet in AD.' }
        @{ name = 'New-UserMailbox'; synopsis = 'Gives an existing Active Directory user an Exchange mailbox with its standard addresses: SMTP, and X400 when createX400 is on.' }
        @{ name = 'Convert-ADAccount'; synopsis = 'Converts an Active Directory user into a contact, or a contact into a user.' }
        @{ name = 'Sync-ADGroups'; synopsis = 'Puts each user at a site into the department group and the role group that match their AD department and job title.' }
        @{ name = 'Sync-ADPlacement'; synopsis = 'Moves each user and contact at a site into the OU of their department.' }
    )
}

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    # One copy of each module: Mock and InModuleScope refuse to pick between an earlier test file's copy and this one
    Remove-Module ITAT.ActiveDirectory.Core, ITAT.Global.Core -ErrorAction SilentlyContinue
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
}

Describe 'Show-ScriptBanner' {
    It 'carries on when Clear-Host throws (output redirected)' {
        Mock Clear-Host -ModuleName ITAT.Global.Core { throw 'The handle is invalid.' }
        $banner = @(Show-ScriptBanner -scriptPath (Join-Path $sandbox 'Scripts/ActiveDirectory/Sync-ADGroups.ps1') 6>&1 | ForEach-Object { [string]$_ })
        Should -Invoke Clear-Host -ModuleName ITAT.Global.Core -Times 1 -Exactly
        $banner[0] | Should -Match 'Script\s+: Sync-ADGroups \d+\.\d+\.\d+'
    }

    It 'prints nothing with -quiet' {
        $printed = & { Show-ScriptBanner -scriptPath (Join-Path $sandbox 'Scripts/ActiveDirectory/Export-ADReport.ps1') -quiet } 6>&1 | Out-String
        $printed.Trim() | Should -BeNullOrEmpty
    }
}

Describe 'Show-ScriptBanner: <name>' -ForEach $scripts {
    BeforeAll {
        $scriptPath = Join-Path $sandbox "Scripts/ActiveDirectory/$name.ps1"
        $toolkitVersion = (Import-PowerShellDataFile -LiteralPath (Join-Path $sandbox 'Modules/ITAT.Global.Core/ITAT.Global.Core.psd1')).ModuleVersion
        $header = [IO.File]::ReadAllText($scriptPath)
        # Author and contact as the header holds them: the banner shows them as they are
        $author = if ($header -match '(?m)^\.AUTHOR[ \t]+(.+?)\s*$') { $Matches[1] } else { '' }
        $contact = if ($header -match '(?m)^\.CONTACT[ \t]+(.+?)\s*$') { $Matches[1] } else { '' }
    }

    It 'the banner shows its name, the toolkit version, the whole synopsis, the author and the contact' {
        Mock Clear-Host -ModuleName ITAT.Global.Core { }
        $banner = & { Show-ScriptBanner -scriptPath $scriptPath } 6>&1 | Out-String
        $author | Should -Not -BeNullOrEmpty
        $contact | Should -Not -BeNullOrEmpty
        $banner | Should -Match "Script  : $name $([regex]::Escape($toolkitVersion))"
        $banner.Contains("Purpose : $synopsis") | Should -BeTrue -Because $banner
        $banner.Contains("Author  : $author") | Should -BeTrue -Because $banner
        $banner.Contains("Contact : $contact") | Should -BeTrue -Because $banner
    }

    It 'Get-Help reads the synopsis under the PSScriptInfo block' {
        (Get-Help $scriptPath).Synopsis | Should -BeLike ($synopsis.Substring(0, 30) + '*')
    }
}

Describe 'Show-ScriptBanner: the version comes from the manifest' {
    BeforeAll {
        $manifestPath = Join-Path $sandbox 'Modules/ITAT.Global.Core/ITAT.Global.Core.psd1'
        $manifestText = [IO.File]::ReadAllText($manifestPath)
    }

    AfterAll {
        [IO.File]::WriteAllText($manifestPath, $manifestText, (New-Object System.Text.UTF8Encoding($true)))
        Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    }

    It 'shows the manifest version, whatever the script holds' {
        # A version no script could hold: only the manifest can be its source
        [IO.File]::WriteAllText($manifestPath, ($manifestText -replace "ModuleVersion\s*=\s*'[^']*'", "ModuleVersion     = '9.8.7'"), (New-Object System.Text.UTF8Encoding($true)))
        Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
        Mock Clear-Host -ModuleName ITAT.Global.Core { }
        $banner = & { Show-ScriptBanner -scriptPath (Join-Path $sandbox 'Scripts/ActiveDirectory/Sync-ADPlacement.ps1') } 6>&1 | Out-String
        $banner | Should -Match 'Script  : Sync-ADPlacement 9\.8\.7'
    }
}
