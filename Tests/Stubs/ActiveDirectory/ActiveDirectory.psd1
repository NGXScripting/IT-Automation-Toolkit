@{
    # Stand-in for the ActiveDirectory module in the toolkit's tests. See ActiveDirectory.psm1
    RootModule        = 'ActiveDirectory.psm1'
    ModuleVersion     = '1.0.0'
    GUID              = '5d0f3c41-7a52-4a8e-9a8e-2b8f1d6c0a26'
    Description       = 'Test stand-in for the ActiveDirectory module'
    PowerShellVersion = '5.1'
    FunctionsToExport = @(
        'Add-ADGroupMember'
        'Get-ADDefaultDomainPasswordPolicy'
        'Get-ADDomainController'
        'Get-ADGroup'
        'Get-ADObject'
        'Get-ADOrganizationalUnit'
        'Get-ADRootDSE'
        'Get-ADUser'
        'Move-ADObject'
        'New-ADObject'
        'New-ADUser'
        'New-StubADObject'
        'Remove-ADGroupMember'
        'Remove-ADObject'
        'Rename-ADObject'
        'Set-ADGroup'
        'Set-ADObject'
        'Set-ADUser'
    )
}
