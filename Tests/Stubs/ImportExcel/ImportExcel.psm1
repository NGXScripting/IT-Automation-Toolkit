<#
    Stand-in for ImportExcel: lets a script load "ImportExcel" in a test that reads only CSV sheets and writes
    no report. Import-Excel hands back $global:stub.excelRows. Anything
    about what a workbook really holds (reading an .xlsx, writing a report) uses the bundled ImportExcel instead.
#>

function Import-Excel {
    param([string]$Path, [string]$WorksheetName, [switch]$NoHeader, [int]$StartRow, [string[]]$HeaderName)
    @($global:stub.excelRows | Where-Object { $_ })
}
