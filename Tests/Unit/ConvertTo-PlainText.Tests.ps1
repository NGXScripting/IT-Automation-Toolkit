# ConvertTo-PlainText (ITAT.Global.Core): one fold for every name leaving AD
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
}

Describe 'ConvertTo-PlainText' {
    It 'spells names in plain letters, lower-cased or with capitals kept' {
        ConvertTo-PlainText -text 'Sæbø-Muñoz' -keepCase | Should -BeExactly 'Saebo-Munoz'
        ConvertTo-PlainText -text 'ÆRØ Łukasz Œuvre Groß' -keepCase | Should -BeExactly 'AERO Lukasz OEuvre Gross'
        ConvertTo-PlainText -text 'ÆRØ Élodie' | Should -BeExactly 'aero elodie'
        ConvertTo-PlainText -text "Mun$([char]0x0303)oz" -keepCase | Should -BeExactly 'Munoz'
        ConvertTo-PlainText -text '' | Should -Be ''
    }
}
