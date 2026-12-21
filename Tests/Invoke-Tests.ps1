<#
.SYNOPSIS
    Runs the toolkit's Pester tests in Windows PowerShell 5.1, PowerShell 7, or both.

.DESCRIPTION
    Each shell gets a fresh child process (never this session: VS Code shares one session across scripts),
    which loads Pester from Dependencies\Pester, or else an installed Pester 6, never the Pester 3.4 that ships
    with Windows.
    Pester prints each failure and a summary per shell. The exit code is the number of failed tests over every
    shell run, plus any test file that couldn't run; 0 means all passed.
    Run it from a console window (PowerShell, Windows Terminal, VS Code's terminal). The ISE has no console, so it
    shows each line of the test output twice.

.PARAMETER Shell
    powershell (Windows PowerShell 5.1), pwsh (PowerShell 7) or both (the default).

.PARAMETER Path
    Test files or folders to run, relative to Tests\ or full. Default: every *.Tests.ps1 under Tests\.

.PARAMETER Output
    Pester's verbosity: None, Normal (the default: failures and the summary), Detailed or Diagnostic.

.PARAMETER skipRealConfig
    Leave out Tests\Config, the checks of the site's own Configurations. Everything else runs on
    the made-up configs in Tests\Data, so the rest of the suite passes whatever the real files hold.

.EXAMPLE
    .\Tests\Invoke-Tests.ps1

.EXAMPLE
    .\Tests\Invoke-Tests.ps1 -Shell powershell -Path Unit\Get-ScopeRules.Tests.ps1 -Output Detailed

.EXAMPLE
    .\Tests\Invoke-Tests.ps1 -skipRealConfig
#>
param(
    [ValidateSet('powershell', 'pwsh', 'both')]
    [string]$Shell = 'both',

    [string[]]$Path,

    [ValidateSet('None', 'Normal', 'Detailed', 'Diagnostic')]
    [string]$Output = 'Normal',

    [switch]$skipRealConfig
)

$testsRoot = $PSScriptRoot
. (Join-Path $testsRoot 'Helpers/Find-TestModule.ps1')
# The newest copy in Dependencies\Pester, else the newest installed Pester 6 (never Windows' own 3.4)
$pesterManifest = Find-TestModule -name 'Pester' -root (Split-Path -Parent $testsRoot) -minimumVersion '6.0'
if (-not $pesterManifest) {
    throw "Pester 6 isn't in Dependencies\Pester or installed, so the tests can't run. Save it into the toolkit: Save-Module Pester -RequiredVersion 6.2.0 -Path .\Dependencies (https://www.powershellgallery.com/packages/Pester/6.2.0)"
}

$testPaths = if ($Path) {
    @($Path | ForEach-Object { if ([IO.Path]::IsPathRooted($_)) { $_ } else { Join-Path $testsRoot $_ } })
} else {
    @($testsRoot)
}

$quote = { param($text) "'" + ($text -replace "'", "''") + "'" }
$runner = @"
Import-Module $(& $quote $pesterManifest.FullName) -Force
`$configuration = New-PesterConfiguration
`$configuration.Run.Path = @($((@($testPaths | ForEach-Object { & $quote $_ })) -join ', '))
`$configuration.Run.PassThru = `$true
$(if ($skipRealConfig) { '$configuration.Run.ExcludePath = @(' + (& $quote (Join-Path (Join-Path $testsRoot 'Config') '*')) + ')' })
`$configuration.Output.Verbosity = '$Output'
`$result = Invoke-Pester -Configuration `$configuration
# No result or no tests (a mistyped -Path: Pester throws and nothing runs) is a failure, never a pass
if (-not `$result -or `$result.TotalCount -eq 0) { exit 1 }
exit (`$result.FailedCount + `$result.FailedContainersCount)
"@
# Encoded, so quotes and spaces in the paths reach Windows PowerShell 5.1 intact
$encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($runner))

$shells = if ($Shell -eq 'both') { @('powershell', 'pwsh') } else { @($Shell) }
$failed = 0
$summary = @()
foreach ($shellName in $shells) {
    $command = Get-Command $shellName -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $command) {
        $failed++
        $summary += "${shellName}: not found, so nothing ran in it (-Shell $(if ($shellName -eq 'pwsh') { 'powershell' } else { 'pwsh' }) runs the other one alone)"
        continue
    }
    # Not captured, so Pester writes straight to this console, colours and all
    & $command.Source -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -OutputFormat Text -EncodedCommand $encoded
    $failed += $LASTEXITCODE
    $summary += "${shellName}: $LASTEXITCODE failed"
}

# One line per shell, after Pester's own summaries
Write-Output ($summary -join ' | ')
exit $failed
