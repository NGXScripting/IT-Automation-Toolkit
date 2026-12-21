@{
    RootModule        = 'ITAT.Global.Core.psm1'
    ModuleVersion     = '1.0.0'
    GUID              = 'a5726141-bf30-4e8d-94f9-dc9378c6f0e5'
    Author            = 'NGX Scripting'
    Copyright         = '(c) 2026 NGX Scripting. MIT License.'
    Description       = 'Shared helpers with no Active Directory or organization knowledge: paths, config, module loading, banner, error reporting, JSON records, Excel export.'
    PowerShellVersion = '5.1'

    # The only export list. A function not named here stays private to the module.
    FunctionsToExport = @(
        'Get-GlobalPaths'
        'Initialize-ExternalModules'
        'Show-ScriptBanner'
        'Write-Console'
        'Wait-BeforeExit'
        'Get-ErrorDetail'
        'Write-ErrorReport'
        'New-RunRecord'
        'Export-JsonRecord'
        'Get-ToolkitConfig'
        'Expand-PathToken'
        'ConvertTo-DisplayPath'
        'ConvertTo-PlainText'
        'New-RandomPassword'
        'Export-ReportExcel'
    )
    CmdletsToExport   = @()
    VariablesToExport = @()
    AliasesToExport   = @()
}
