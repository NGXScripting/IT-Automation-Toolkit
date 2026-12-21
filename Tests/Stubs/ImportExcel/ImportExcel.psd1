@{
    # Stand-in for ImportExcel in the toolkit's tests. See ImportExcel.psm1
    RootModule        = 'ImportExcel.psm1'
    ModuleVersion     = '7.8.10'
    GUID              = '9b1c6a52-3e47-4f0e-b2a1-6c5d8e7f9a03'
    Description       = 'Test stand-in for ImportExcel'
    PowerShellVersion = '5.1'
    FunctionsToExport = @('Import-Excel')
}
