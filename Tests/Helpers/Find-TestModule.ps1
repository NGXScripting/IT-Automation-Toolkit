<#
.SYNOPSIS
    Finds the module manifest the tests use: the newest copy in Dependencies\{name}, or else the newest installed one.
.DESCRIPTION
    Dot-sourced by Invoke-Tests.ps1 (Pester) and ToolkitSandbox.psm1 (ImportExcel for -realExcel), so the suite runs
    from a copy that bundles its modules and from one that installed them from the PowerShell Gallery.
    A version folder wins over a flat copy, as in Initialize-ExternalModules. Returns $null when neither has it.
.PARAMETER name
    The module's name.
.PARAMETER root
    The toolkit folder, whose Dependencies\ is searched first.
.PARAMETER minimumVersion
    An installed copy older than this is passed over (Windows ships Pester 3.4). A bundled copy is always used.
.EXAMPLE
    Find-TestModule -name 'Pester' -root $repoRoot -minimumVersion '6.0'
#>
function Find-TestModule {
    param([Parameter(Mandatory)][string]$name, [Parameter(Mandatory)][string]$root, [version]$minimumVersion = '0.0')

    $bundled = Get-ChildItem -LiteralPath (Join-Path (Join-Path $root 'Dependencies') $name) -Filter "$name.psd1" -File -Recurse -Depth 1 -ErrorAction SilentlyContinue |
        Sort-Object { $_.Directory.Name -as [version] } |
        Select-Object -Last 1
    if ($bundled) { return $bundled }

    $installed = Get-Module -Name $name -ListAvailable -ErrorAction SilentlyContinue |
        Where-Object { $_.Version -ge $minimumVersion } |
        Sort-Object Version |
        Select-Object -Last 1
    if ($installed) { return Get-Item -LiteralPath (Join-Path $installed.ModuleBase "$name.psd1") }
    return $null
}
