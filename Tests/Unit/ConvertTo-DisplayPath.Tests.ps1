# ConvertTo-DisplayPath (ITAT.Global.Core): how a script shows where it wrote its record
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    # A sandbox per toolkit.json setting: the function reads recordPathDisplay from the sandbox it loads from
    function Get-DisplayPath([string]$mode, [string]$path) {
        $edits = if ($mode -eq 'relative') { @{} } else { @{ 'Global/toolkit.json' = '"recordPathDisplay": "relative"', "`"recordPathDisplay`": `"$mode`"" } }
        $sandbox = New-ToolkitSandbox -path $TestDrive -configEdits $edits
        Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
        $shown = ConvertTo-DisplayPath -path ($path -replace '^\{sandbox\}', $sandbox)
        [PSCustomObject]@{ sandbox = $sandbox; shown = $shown }
    }
    # Built with the system's separator, as the scripts' Join-Path does: a '/' on Windows wouldn't be inside the toolkit
    $recordPath = '{sandbox}' + [IO.Path]::DirectorySeparatorChar + [IO.Path]::Combine('Logs', 'ActiveDirectory', 'Update-ADEmployee', 'Update Record.json')
}

Describe 'ConvertTo-DisplayPath' {
    It 'relative (the default): a record inside the toolkit is shown from Logs on' {
        (Get-DisplayPath 'relative' $recordPath).shown | Should -Be ([IO.Path]::Combine('Logs', 'ActiveDirectory', 'Update-ADEmployee', 'Update Record.json'))
    }

    It 'relative: a path outside the toolkit is shown in full' {
        (Get-DisplayPath 'relative' '/somewhere/else/x.json').shown | Should -Be '/somewhere/else/x.json'
    }

    It 'full: the whole path' {
        $result = Get-DisplayPath 'full' $recordPath
        $result.shown | Should -Be ($recordPath -replace '^\{sandbox\}', $result.sandbox)
    }

    It 'none: nothing' {
        (Get-DisplayPath 'none' $recordPath).shown | Should -BeNullOrEmpty
    }
}
