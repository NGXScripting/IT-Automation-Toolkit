@{
    RootModule        = 'ITAT.ActiveDirectory.Core.psm1'
    ModuleVersion     = '1.0.0'
    GUID              = '88d1259f-8a35-4a85-a103-19f097285544'
    Author            = 'NGX Scripting'
    Copyright         = '(c) 2026 NGX Scripting. MIT License.'
    Description       = 'Active Directory helpers: company and site lookups, account index, manager resolution, report engine, account creation. Import ITAT.Global.Core first.'
    PowerShellVersion = '5.1'

    # The only export list. A function not named here stays private to the module.
    FunctionsToExport = @(
        'Connect-DomainController'
        'Expand-NameTemplate'
        'Get-CompanyLookup'
        'Get-ADAccountIndex'
        'ConvertTo-MatchKey'
        'Resolve-ManagerDN'
        'Get-NameFromDN'
        'Get-OUPath'
        'Get-SiteDetails'
        'Get-AttributeMap'
        'Get-Standardizations'
        'Resolve-Standardization'
        'Resolve-PlacementOU'
        'Resolve-AccountPlacement'
        'Get-ScopeRules'
        'Get-ADReportContext'
        'Get-ADReportData'
        'Resolve-NewUsername'
        'Read-ValidatedPassword'
        'Resolve-NewAccountFlags'
        'Resolve-NewUserPlan'
    )
    CmdletsToExport   = @()
    VariablesToExport = @()
    AliasesToExport   = @()
}
