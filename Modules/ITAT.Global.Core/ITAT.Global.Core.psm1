<#
    ITAT.Global.Core  (version: see ITAT.Global.Core.psd1)

    Shared helpers that know nothing about Active Directory or this organization:
    paths, config loading, module loading, the script banner, error reporting,
    JSON run records and Excel export. Exports are listed in the .psd1 manifest.
#>

#region [GLOBAL VARIABLES]

<#
.SYNOPSIS
    Returns the toolkit's main folders, worked out from where this module lives.
.DESCRIPTION
    Every path is relative to the toolkit root, so a copy works from any folder or share.
    The names double as the {tokens} Expand-PathToken understands ({Configs}, {Logs}, {Data},
    {Templates} ...).
.EXAMPLE
    (Get-GlobalPaths).Logs
#>
function Get-GlobalPaths {
    # This module sits in <root>\Modules\ITAT.Global.Core, so the root is two levels up.
    $root = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)

    return @{
        Root         = $root
        Configs      = Join-Path $root 'Configurations'
        Scripts      = Join-Path $root 'Scripts'
        Modules      = Join-Path $root 'Modules'
        Dependencies = Join-Path $root 'Dependencies'
        Logs         = Join-Path $root 'Logs'
        Data         = Join-Path $root 'Data'
        # Files other files are built from (the Excel theme a report inherits)
        Templates    = Join-Path $root 'Templates'
    }
}

# One version for the whole toolkit, kept only in this module's manifest: the scripts carry none.
# Read once at import for the banner and the run record
$script:toolkitVersion = [string](Import-PowerShellDataFile -LiteralPath (Join-Path $PSScriptRoot 'ITAT.Global.Core.psd1')).ModuleVersion

#endregion [GLOBAL VARIABLES]

#region [EXIT HANDLING]

<#
.SYNOPSIS
    Keeps a console window readable at the end of a run. Never throws, never exits.
.DESCRIPTION
    In VS Code or the ISE it returns at once (the window stays open anyway). In a console it
    pauses for a key or counts down. With -nonInteractive (scheduled runs) it never waits; with
    input redirected (no keyboard) it doesn't pause for a key either.
    Exit codes stay with the calling script.
.PARAMETER countdownSeconds
    Seconds to count down in a console window. 0 skips the countdown.
.PARAMETER pause
    Wait for a key press instead of counting down.
.PARAMETER nonInteractive
    Skip all waiting. Pass it for scheduled runs.
.EXAMPLE
    Wait-BeforeExit -countdownSeconds 5 -nonInteractive:$quiet
#>
function Wait-BeforeExit {
    param (
        [int]$countdownSeconds = 5,
        [switch]$pause,
        [switch]$nonInteractive
    )

    if ($nonInteractive) { return }

    # Editors keep their console open, so waiting there only wastes time
    $isEditorHost = $host.Name -in @('Windows PowerShell ISE Host', 'Visual Studio Code Host')
    if ($isEditorHost) {
        Write-Host "`nRunning in an editor host - window will stay open." -ForegroundColor DarkGray
        return
    }

    if ($pause) {
        # No keyboard (input redirected, a wrapped or hidden run): nothing to wait for. Checked first, since in 5.1
        # ReadKey ignores redirection and waits on the console itself, forever in a hidden one
        if ([Console]::IsInputRedirected) { return }
        Write-Host "`nPress any key to continue..." -ForegroundColor DarkGray
        # Anything else that can't read a key (a remote run) fails quietly
        try { $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown") } catch { }
        return
    }

    if ($countdownSeconds -gt 0) {
        Write-Host "`nClosing in $countdownSeconds seconds..." -ForegroundColor DarkGray
        Start-Sleep -Seconds $countdownSeconds
    }
}

#endregion [EXIT HANDLING]

#region [MODULES]

<#
.SYNOPSIS
    Imports the external modules a script needs, preferring the copy bundled in Dependencies.
.DESCRIPTION
    A module in Dependencies\<name>\ is imported from there, flat or in a version folder (the
    newest version folder wins), so every copy runs the version it was tested with. Anything not
    bundled (ActiveDirectory comes with RSAT) is imported by name. A module that can't load stops
    the run. Also sets this session's execution policy to Bypass, silently (process scope only).
.PARAMETER modules
    Names of the modules to import.
.EXAMPLE
    Initialize-ExternalModules -modules 'ImportExcel', 'ActiveDirectory'
#>
function Initialize-ExternalModules {
    param (
        [string[]]$modules = @('ImportExcel', 'ActiveDirectory')
    )

    # Best effort: an execution policy set by Group Policy can't be overridden for the process, and the script is
    # already running under it. If it then blocks a module, that import fails below with its own message
    try {
        if ((Get-ExecutionPolicy -Scope Process) -ne 'Bypass') {
            Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -WhatIf:$false -ErrorAction Stop
        }
    } catch {
        Write-Verbose "Execution policy left as it is: $($_.Exception.Message)"
    }

    $dependenciesFolder = (Get-GlobalPaths).Dependencies

    foreach ($moduleName in $modules) {
        if (Get-Module -Name $moduleName) { continue }

        # A flat copy's folder name isn't a version, so it sorts first and any version folder wins over it
        $bundledManifest = Get-ChildItem -LiteralPath (Join-Path $dependenciesFolder $moduleName) -Filter "$moduleName.psd1" -File -Recurse -Depth 1 -ErrorAction SilentlyContinue |
            Sort-Object { $_.Directory.Name -as [version] } |
            Select-Object -Last 1
        $moduleSource = if ($bundledManifest) { $bundledManifest.FullName } else { $moduleName }

        # -Global, or the module lands inside this module's own scope and the calling script can't see it
        try {
            Import-Module $moduleSource -Global -ErrorAction Stop
        } catch {
            throw "Required module '$moduleName' could not be loaded from '$moduleSource': $($_.Exception.Message)"
        }
    }
}

#endregion [MODULES]

#region [SCRIPT BANNER]

<#
.SYNOPSIS
    Clears the console and prints the script's name, the toolkit version, its purpose, author and contact.
.DESCRIPTION
    The version is the toolkit's (ITAT.Global.Core.psd1). The rest comes from the calling script's
    own header: .AUTHOR and .CONTACT in its PSScriptInfo block, and the first paragraph of its .SYNOPSIS.
.PARAMETER scriptPath
    The calling script's full path. Pass $PSCommandPath.
.PARAMETER quiet
    Print nothing. For scheduled runs.
.EXAMPLE
    Show-ScriptBanner -scriptPath $PSCommandPath -quiet:$quiet
#>
function Show-ScriptBanner {
    param(
        [Parameter(Mandatory)][string]$scriptPath,
        [switch]$quiet
    )

    # Every script starts here, so notes held by an earlier run in this window (one that stopped
    # before its next section) never print under this one
    $script:heldConsoleLines.Clear()
    $script:deferredSection = $null

    if ($quiet) { return }

    $scriptText = Get-Content -LiteralPath $scriptPath -Raw -Encoding UTF8

    # Reads one '.KEY value' line from the PSScriptInfo block
    $readHeader = {
        param($key)
        if ($scriptText -match "(?m)^[ \t]*\.$key[ \t]+([^\r\n]+)") { $Matches[1].Trim() } else { 'unknown' }
    }

    # A synopsis can wrap: take everything up to the next blank line or help keyword
    $purpose = ''
    if ($scriptText -match '(?m)^[ \t]*\.SYNOPSIS[ \t]*\r?\n((?:[ \t]*[^\s.#][^\r\n]*\r?\n)+)') {
        $purpose = ($Matches[1] -replace '\s+', ' ').Trim()
    }

    # With no console to clear (output redirected to a file), there is nothing to do and nothing to fail on
    try { Clear-Host } catch { }
    Write-Host "`nScript  : $([IO.Path]::GetFileNameWithoutExtension($scriptPath)) $script:toolkitVersion" -ForegroundColor Magenta
    Write-Host "Purpose : $purpose" -ForegroundColor Magenta
    Write-Host "Author  : $(& $readHeader 'AUTHOR')" -ForegroundColor Magenta
    Write-Host "Contact : $(& $readHeader 'CONTACT') `n" -ForegroundColor Magenta
}

#endregion [SCRIPT BANNER]

#region [CONSOLE]

# One meaning per color, the same in every script. Info has none, so a color always means
# something. The banner (Magenta) and Write-ErrorReport (Red, DarkGray) already follow it
$script:consoleColors = @{
    section = 'DarkCyan'
    prompt  = 'Cyan'
    detail  = 'DarkGray'
    success = 'Green'
    warning = 'Yellow'
    error   = 'Red'
}

# Notes and warnings held for their labelled block, printed by the next section header
$script:heldConsoleLines = New-Object System.Collections.Generic.List[object]
# A -deferred section header, waiting for its first line
$script:deferredSection = $null

<#
.SYNOPSIS
    Writes a console line in the toolkit's one layout and color scheme.
.DESCRIPTION
    Kinds and colors: section (DarkCyan, '--------- Text ---------' with a blank line either side),
    prompt (Cyan: the script waits on you), info (no color), detail (DarkGray: notes, paths),
    success (Green), warning (Yellow: held, left in place, WhatIf), error (Red).
    -verb makes an action line: two spaces, the verb padded to 10, then the text (a name), then
    -reason after the name padded to 24.
    -hold keeps a detail or warning line for its block instead of printing it: the next section
    header first prints the held lines as 'Notes' (detail) and 'Warnings' (warning), each line
    indented under its label. So a script reads its sheet and settings quietly, then shows
    everything worth knowing in two labelled groups.
    -deferred keeps a section header until a line is written under it, so a step with nothing to
    show prints no empty section; another section header first drops it.
.PARAMETER text
    The line, the section's name, or the name on an action line.
.PARAMETER kind
    section, prompt, info (default), detail, success, warning or error.
.PARAMETER verb
    Makes an action line: updated, held, moved, failed ...
.PARAMETER reason
    What follows the name on an action line.
.PARAMETER hold
    Keep a detail or warning line for the Notes or Warnings block.
.PARAMETER noNewline
    Leave the cursor on the line, as for a prompt answered on the same line.
.PARAMETER deferred
    With -kind section: print the header only once a line is written under it.
.EXAMPLE
    Write-Console 'Updating Accounts' -kind section
.EXAMPLE
    Write-Console 'Updating Accounts' -kind section -deferred
.EXAMPLE
    Write-Console 'Doe, Jane' -verb 'updated' -reason '3 attributes' -kind success
.EXAMPLE
    Write-Console "Column 'Division' read as 'Company'." -kind detail -hold
#>
function Write-Console {
    param(
        [Parameter(Position = 0)][AllowEmptyString()][string]$text = '',
        [ValidateSet('section', 'prompt', 'info', 'detail', 'success', 'warning', 'error')][string]$kind = 'info',
        [string]$verb,
        [string]$reason,
        [switch]$hold,
        [switch]$noNewline,
        [switch]$deferred
    )

    if ($kind -eq 'section' -and $deferred) {
        $script:deferredSection = $text
        return
    }

    if ($hold) {
        $script:heldConsoleLines.Add([PSCustomObject]@{ kind = $kind; text = $text })
        return
    }

    $write = {
        param($line, $lineKind)
        $color = $script:consoleColors[$lineKind]
        if ($color) { Write-Host $line -ForegroundColor $color -NoNewline:$noNewline } else { Write-Host $line -NoNewline:$noNewline }
    }

    # A waiting header prints before the first line under it, or is dropped by the next header
    if ($script:deferredSection) {
        $waitingSection = $script:deferredSection
        $script:deferredSection = $null
        if ($kind -ne 'section') { Write-Console $waitingSection -kind section }
    }

    if ($kind -eq 'section') {
        # The held notes and warnings close the step before this one
        foreach ($block in @(@{ kind = 'detail'; label = 'Notes' }, @{ kind = 'warning'; label = 'Warnings' })) {
            $blockLines = @($script:heldConsoleLines | Where-Object { $_.kind -eq $block.kind })
            if (-not $blockLines) { continue }
            & $write "`n  $($block.label)" $block.kind
            foreach ($held in $blockLines) { & $write "    $($held.text)" $block.kind }
        }
        $script:heldConsoleLines.Clear()
        & $write "`n--------- $text ---------`n" 'section'
        return
    }

    if ($verb) {
        # At least one space after the verb, so a ten-letter verb ('x400 added') still reads apart
        $text = '  ' + $verb.PadRight(9) + ' ' + $(if ($reason) { $text.PadRight(24) + '  ' + $reason } else { $text })
    }
    & $write $text $kind
}

#endregion [CONSOLE]

#region [LOGGING & ERROR REPORTING]

<#
.SYNOPSIS
    Turns a caught error into a flat record of what failed and where. Data only, no output.
.DESCRIPTION
    Write-ErrorReport prints these fields and JSON records store them, so both always agree.
    Fields: message, cause (the inner exception, where AD puts its own wording), type, target,
    scriptName, line, statement, stackTrace (one frame per item, innermost first).
.PARAMETER errorRecord
    The $_ from a catch block.
.EXAMPLE
    $logRecord.error = Get-ErrorDetail -errorRecord $_
#>
function Get-ErrorDetail {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [System.Management.Automation.ErrorRecord]$errorRecord
    )

    $failedAt = $errorRecord.InvocationInfo
    $message = [string]$errorRecord.Exception.Message

    $causeMessage = if ($errorRecord.Exception.InnerException) {
        [string]$errorRecord.Exception.InnerException.Message
    } else {
        $null
    }

    # throw "text" makes the target the message itself; keep it only when it adds something (a DN, a GUID)
    $targetText = [string]$errorRecord.TargetObject
    if ([string]::IsNullOrWhiteSpace($targetText) -or $targetText -eq $message) { $targetText = $null }

    # ScriptName is empty for anything typed at the prompt
    $scriptName = if ($failedAt -and $failedAt.ScriptName) { Split-Path -Leaf $failedAt.ScriptName } else { $null }

    $lineNumber = if ($failedAt) { $failedAt.ScriptLineNumber } else { $null }

    $statement = if ($failedAt -and $failedAt.Line) { ([string]$failedAt.Line).Trim() } else { $null }

    # One frame per item, readable in JSON; the launcher's '<No file>' frame says nothing, so it's dropped
    $stackFrames = @()
    foreach ($frame in @([string]$errorRecord.ScriptStackTrace -split '\r?\n')) {
        $trimmedFrame = $frame.Trim()
        if ($trimmedFrame -and $trimmedFrame -notmatch ',\s*<No file>:') { $stackFrames += $trimmedFrame }
    }

    return [PSCustomObject]@{
        message    = $message
        cause      = $causeMessage
        type       = $errorRecord.Exception.GetType().FullName
        target     = $targetText
        scriptName = $scriptName
        line       = $lineNumber
        statement  = $statement
        stackTrace = $stackFrames
    }
}

<#
.SYNOPSIS
    Prints one report for a caught error: the main message, or the full detail.
.DESCRIPTION
    Reads Get-ErrorDetail, so the console and any JSON record say the same thing. Empty fields
    are skipped. Presentation only: no throw, no exit, no Write-Error, and the exit code stays
    with the caller.

    toolkit.json's consoleErrorDetail picks how much is shown. 'short': the heading, the context,
    the main message and a line saying the full detail is in the run record. 'full': also
    the inner exception, the target, the line and statement, and the error type. Full detail is
    shown anyway with -Verbose, when no record file exists yet to hold it, or when the setting can't
    be read or holds another value. The stack trace goes to Write-Verbose; -Verbose on the script
    doesn't reach a module, so callers forward it (see the example).
.PARAMETER errorRecord
    The $_ from a catch block.
.PARAMETER heading
    Banner line, such as 'UPDATE FAILED'.
.PARAMETER context
    Optional. What was being processed: the employee, the site, the sheet.
.PARAMETER recordPath
    Optional. The run record this failure goes into. Without it, or before that file exists, the
    full detail is shown, since the record can't hold it.
.EXAMPLE
    Write-ErrorReport -errorRecord $_ -heading 'UPDATE FAILED' -context $who -recordPath $recordPath -Verbose:$verboseRequested
#>
function Write-ErrorReport {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [System.Management.Automation.ErrorRecord]$errorRecord,

        [ValidateNotNullOrEmpty()]
        [string]$heading = 'FAILED',

        [string]$context,

        [string]$recordPath
    )

    $detail = Get-ErrorDetail -errorRecord $errorRecord

    # Short only when the setting asks for it, -Verbose doesn't, and a record exists to hold the rest.
    # Anything that fails while deciding means full: this function must never fail
    $showFull = $true
    try {
        $detailSetting = [string](Get-ToolkitConfig -system 'Global' -configs 'toolkit')['toolkit'].consoleErrorDetail
        $recordExists = [bool]$recordPath -and (Test-Path -LiteralPath $recordPath)
        $showFull = $detailSetting -ne 'short' -or $VerbosePreference -ne 'SilentlyContinue' -or -not $recordExists
    } catch { }

    Write-Host "`n$heading" -ForegroundColor Red

    if ($context) { Write-Host "  $context" -ForegroundColor Red }

    Write-Host "  $($detail.message)" -ForegroundColor Red

    # The record's path is printed by the script itself, so it isn't repeated here
    if (-not $showFull) {
        Write-Host "  The full error detail is in the run record." -ForegroundColor DarkGray
        Write-Host ""
        return
    }

    if ($detail.cause) { Write-Host "    cause (inner exception) : $($detail.cause)" -ForegroundColor Red }

    if ($detail.target) { Write-Host "    target (failing object) : $($detail.target)" -ForegroundColor DarkGray }

    if ($detail.line) {
        $inFile = if ($detail.scriptName) { " of $($detail.scriptName)" } else { '' }

        Write-Host "  at line $($detail.line)$inFile" -ForegroundColor DarkGray

        if ($detail.statement) { Write-Host "    $($detail.statement)" -ForegroundColor DarkGray }
    }

    Write-Host "  $($detail.type)" -ForegroundColor DarkGray
    Write-Host ""

    # Write-Verbose takes one string, so print one frame per line
    foreach ($frame in $detail.stackTrace) { Write-Verbose $frame }
}

<#
.SYNOPSIS
    Starts a run record with the top level every script's record shares.
.DESCRIPTION
    script, version (the toolkit version), timestamp, executedBy, sites, result
    ('incomplete' until the script finishes it), whatIf, inputs, counts, items, warnings and
    error. Every property exists from the start, because a [PSCustomObject] can't gain properties
    later. The script fills in items (one per row, account or change, each with an outcome),
    warnings ({ item; category; message }), counts and the final result.

    First, when toolkit.json sets recordRetentionDays, deletes the .json files under the Logs folder
    last written more than that many days ago (not for -WhatIf). Silent unless a file can't be deleted.
.PARAMETER scriptPath
    The calling script. Pass $PSCommandPath.
.PARAMETER sites
    Site codes the run covers. The script can update them as it goes.
.PARAMETER domainController
    The domain controller the run used (Connect-DomainController).
.PARAMETER inputs
    What the run was given (parameters, sheet, answers), as a [PSCustomObject].
.PARAMETER counts
    The script's counters, as a [PSCustomObject].
.PARAMETER isWhatIf
    Marks a -WhatIf run, so the record reads as what would have happened. Old records are kept.
.EXAMPLE
    $runRecord = New-RunRecord -scriptPath $PSCommandPath -sites @('HQ') -inputs $inputs -counts $counts
#>
function New-RunRecord {
    param(
        [Parameter(Mandatory)][string]$scriptPath,
        [string[]]$sites = @(),
        [string]$domainController,
        $inputs = $null,
        $counts = $null,
        [switch]$isWhatIf
    )

    # Record retention: every script starts a record here, so old ones are cleared in one place.
    # Only .json under Logs: sheets, reports and anything kept elsewhere are never touched
    $retentionSetting = [string](Get-ToolkitConfig -system 'Global' -configs 'toolkit')['toolkit'].recordRetentionDays
    if ($retentionSetting.Trim()) {
        $retentionDays = 0
        if (-not [int]::TryParse($retentionSetting.Trim(), [ref]$retentionDays) -or $retentionDays -lt 1) {
            throw "toolkit.json's recordRetentionDays is '$retentionSetting'. Use a whole number of days (1 or more), or leave it empty to keep every record."
        }

        $logsFolder = (Get-GlobalPaths).Logs
        if (-not $isWhatIf -and (Test-Path -LiteralPath $logsFolder)) {
            $cutoff = (Get-Date).AddDays(-$retentionDays)
            $undeleted = @()
            foreach ($oldRecord in @(Get-ChildItem -LiteralPath $logsFolder -Filter '*.json' -File -Recurse | Where-Object { $_.LastWriteTime -lt $cutoff })) {
                try {
                    Remove-Item -LiteralPath $oldRecord.FullName -Force -ErrorAction Stop -WhatIf:$false
                } catch {
                    $undeleted += "$($oldRecord.Name): $($_.Exception.Message)"
                }
            }
            # Never fatal: the run itself is fine, the old files just stay
            if ($undeleted) {
                Write-Console "$($undeleted.Count) record(s) older than $retentionDays day(s) could not be deleted. First: $($undeleted[0])" -kind warning
            }
        }
    }

    return [PSCustomObject]@{
        script     = [IO.Path]::GetFileNameWithoutExtension($scriptPath)
        version    = $script:toolkitVersion
        timestamp  = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        executedBy = "$env:USERDOMAIN\$env:USERNAME"
        # The DC every AD command in the run used (Connect-DomainController); empty for a run that touches no AD
        domainController = $domainController
        sites      = @($sites | Where-Object { $_ })
        result     = 'incomplete'
        whatIf     = [bool]$isWhatIf
        inputs     = $inputs
        counts     = $counts
        items      = @()
        warnings   = @()
        error      = $null
    }
}

<#
.SYNOPSIS
    Private. Makes sure a folder exists before something is written there; only creates it inside the toolkit.
.DESCRIPTION
    A missing folder inside the toolkit's own folders (Logs, Data ...) is created. Anything else,
    such as a share, is the operator's to fix, so it throws instead of creating it.
.PARAMETER folder
    The folder about to be written to.
.EXAMPLE
    Resolve-ToolkitFolder -folder (Split-Path -Parent $path)
#>
function Resolve-ToolkitFolder {
    param([Parameter(Mandatory)][string]$folder)

    if (Test-Path -LiteralPath $folder) { return }

    $toolkitRoot = [IO.Path]::GetFullPath((Get-GlobalPaths).Root).TrimEnd('\', '/')
    $fullFolder = [IO.Path]::GetFullPath($folder)
    $isInsideToolkit = $fullFolder.StartsWith($toolkitRoot + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)

    if (-not $isInsideToolkit) {
        throw "The folder '$folder' does not exist. It is outside the toolkit's folders, so it isn't created automatically: create it, or fix the path."
    }

    # -WhatIf:$false here and in Export-JsonRecord: a -WhatIf run still writes its record
    New-Item -ItemType Directory -Path $folder -Force -WhatIf:$false | Out-Null
}

<#
.SYNOPSIS
    Writes one record object to disk as readable JSON and returns the path.
.DESCRIPTION
    Tries the write first, because the folder is nearly always there. Only when that fails and the
    folder is missing is the folder created (inside the toolkit only) and the write tried again.
    Windows PowerShell 5.1 escapes ' < > & as \u0027 and so on; only those four are turned back,
    because other escapes are needed for valid JSON.
.PARAMETER record
    The record. Untyped on purpose: a [PSCustomObject] isn't an IDictionary.
.PARAMETER path
    Full destination path, with any {tokens} already expanded.
.EXAMPLE
    Export-JsonRecord -record $runRecord -path (Expand-PathToken -text $configuredPath) | Out-Null
#>
function Export-JsonRecord {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$record,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$path
    )

    # Depth 6 covers record -> array -> object -> values
    $json = ConvertTo-Json -InputObject $record -Depth 6

    foreach ($unescape in @(
            @{ escaped = '\u0027'; character = "'" }
            @{ escaped = '\u003c'; character = '<' }
            @{ escaped = '\u003e'; character = '>' }
            @{ escaped = '\u0026'; character = '&' }
        )) {
        # [regex]::Escape so the backslash matches literally; case-insensitive for upper-case hex. Not after a
        # backslash: there the text itself held the escape sequence, and must stay escaped to stay valid JSON
        $json = [regex]::Replace($json, '(?<!\\)' + [regex]::Escape($unescape.escaped), $unescape.character, 'IgnoreCase')
    }

    # Written beside the record and moved over it, so a run killed mid-write never leaves half a file
    $tempPath = "$path.tmp"
    try {
        Set-Content -LiteralPath $tempPath -Value $json -Encoding UTF8 -ErrorAction Stop -WhatIf:$false
    } catch {
        # Only a missing folder earns a second try; any other failure is reported as it is
        $folder = Split-Path -Parent $path
        if (-not $folder -or (Test-Path -LiteralPath $folder)) { throw }

        Resolve-ToolkitFolder -folder $folder
        Set-Content -LiteralPath $tempPath -Value $json -Encoding UTF8 -ErrorAction Stop -WhatIf:$false
    }
    Move-Item -LiteralPath $tempPath -Destination $path -Force -ErrorAction Stop -WhatIf:$false

    return $path
}

#endregion [LOGGING & ERROR REPORTING]

#region [CONFIGURATION]

<#
.SYNOPSIS
    Loads a system's JSON config files into a hashtable keyed on file name, every string trimmed.
.PARAMETER system
    Subfolder of Configurations to read, such as 'ActiveDirectory' or 'Global'.
.PARAMETER configs
    Config names (without .json) to load. Omit to load every file in the folder.
.PARAMETER optional
    Config names (without .json) loaded when their file exists and skipped without an error when it
    doesn't, such as 'employeeStandardizations'. Only used with -configs.
.EXAMPLE
    $config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment', 'reports'
    $config['reports'].profiles.hr
.EXAMPLE
    $config = Get-ToolkitConfig -system 'ActiveDirectory' -configs 'environment' -optional 'employeeStandardizations'
#>
function Get-ToolkitConfig {
    param(
        [Parameter(Mandatory = $true)]
        [string]$system,

        [string[]]$configs,

        [string[]]$optional
    )

    $paths = Get-GlobalPaths
    $systemPath = Join-Path $paths.Configs $system
    $result = @{}

    if (-not (Test-Path $systemPath)) { throw "Configuration folder '$system' does not exist at '$systemPath'." }

    if ($configs) {
        $configFiles = @($configs) + @($optional | Where-Object { $_ }) | ForEach-Object {
            # This folder only: a backup copy in a subfolder must never replace the real file
            Get-ChildItem -LiteralPath $systemPath -Filter "$_.json" -File -ErrorAction SilentlyContinue
        }
    } else {
        $configFiles = Get-ChildItem -LiteralPath $systemPath -Filter "*.json" -File
    }

    if (-not $configFiles) { throw "No configuration files found in '$systemPath'." }

    foreach ($file in $configFiles) {
        try {
            # Named, so a config with an accent reads the same on 5.1 (which would assume ANSI) and 7
            $result[$file.BaseName] = Get-Content $file.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
        } catch {
            throw "Failed to parse '$($file.Name)': $($_.Exception.Message)"
        }
    }

    # Every string from the JSON loses stray spaces at either end, once, here, so a slip in a config
    # can't break a match. In place: objects and arrays are walked, values inside strings are kept
    $trimStrings = {
        param($node)
        if ($null -eq $node) { return }
        if ($node.GetType().FullName -eq 'System.Management.Automation.PSCustomObject') {
            foreach ($property in $node.PSObject.Properties) {
                if ($property.Value -is [string]) { $property.Value = $property.Value.Trim() } else { & $trimStrings $property.Value }
            }
        } elseif ($node -is [object[]]) {
            for ($i = 0; $i -lt $node.Count; $i++) {
                if ($node[$i] -is [string]) { $node[$i] = $node[$i].Trim() } else { & $trimStrings $node[$i] }
            }
        }
    }
    foreach ($configName in @($result.Keys)) { & $trimStrings $result[$configName] }

    # Surface a missing-but-requested config now rather than as a null reference later
    if ($configs) {
        $missing = $configs | Where-Object { -not $result.ContainsKey($_) }
        if ($missing) {
            throw "Requested configuration file(s) not found in '$systemPath': $($missing -join ', ')"
        }
    }

    return $result
}

<#
.SYNOPSIS
    Replaces {Token} placeholders in a string with real values.
.DESCRIPTION
    Every Get-GlobalPaths name is a token ({Configs}, {Logs}, {Data} ...), plus {date}, {time} and
    {username} (who is running it). {date} and {time} use toolkit.json's tokenFormats, or the format
    written in the token itself: {date:MM-dd-yy}, {time:HH-mm}. '/' and ':' in a format stay as typed.
    Matching is literal and ignores case, so paths containing '$' pass through untouched.
.PARAMETER text
    The text holding {tokens}.
.PARAMETER tokens
    Extra tokens for this call, such as @{ site = 'HQ' }. They win over the built-in ones.
.EXAMPLE
    Expand-PathToken -text '{Data}\ActiveDirectory\{site} Report.xlsx' -tokens @{ site = 'HQ' }
.EXAMPLE
    Expand-PathToken -text 'Updated on {date:MM/dd/yyyy} by {username}'
#>
function Expand-PathToken {
    param(
        [Parameter(Mandatory)][AllowEmptyString()][string]$text,
        [hashtable]$tokens = @{}
    )

    if ([string]::IsNullOrWhiteSpace($text)) { return $text }

    # Built-in tokens first, then caller tokens so callers can override.
    $allTokens = @{}
    $paths = Get-GlobalPaths
    foreach ($key in $paths.Keys) { $allTokens[$key] = $paths[$key] }
    $allTokens['username'] = $env:USERNAME
    foreach ($key in $tokens.Keys) { $allTokens[$key] = $tokens[$key] }

    $result = $text

    # {date} and {time}: the format written in the token, or toolkit.json's tokenFormats. Nothing is fixed in code
    $now = Get-Date
    foreach ($dateToken in @([regex]::Matches($result, '\{(date|time)(?::([^{}]+))?\}', 'IgnoreCase'))) {
        $format = $dateToken.Groups[2].Value
        if (-not $format) {
            $tokenName = $dateToken.Groups[1].Value.ToLower()
            $format = [string](Get-ToolkitConfig -system 'Global' -configs 'toolkit')['toolkit'].tokenFormats.$tokenName
            if (-not $format) { throw "toolkit.json has no tokenFormats.$tokenName, so {$tokenName} has no format. Add it, or write one in the token: {${tokenName}:yyyy-MM-dd}." }
        }
        # An unescaped '/' or ':' is the culture's separator, not always the character typed
        $result = $result.Replace($dateToken.Value, $now.ToString(($format -replace '([/:])', '\$1')))
    }

    foreach ($tokenName in $allTokens.Keys) {
        $placeholder = '{' + $tokenName + '}'
        $tokenValue = [string]$allTokens[$tokenName]

        $index = $result.IndexOf($placeholder, [System.StringComparison]::OrdinalIgnoreCase)
        while ($index -ge 0) {
            $result = $result.Substring(0, $index) + $tokenValue + $result.Substring($index + $placeholder.Length)
            # Search on from after the inserted value: a value holding its own placeholder would otherwise never end
            $index = $result.IndexOf($placeholder, $index + $tokenValue.Length, [System.StringComparison]::OrdinalIgnoreCase)
        }
    }

    return $result
}

<#
.SYNOPSIS
    Shortens a path for display, so the console shows 'Logs\...' instead of the full share path.
.DESCRIPTION
    Controlled by recordPathDisplay in Configurations\Global\toolkit.json:
      relative  a path inside the toolkit folder is shown relative to it (the default)
      full      the whole path
      none      returns $null, so the caller prints nothing
.PARAMETER path
    The full path to show.
.EXAMPLE
    $shownPath = ConvertTo-DisplayPath -path $recordPath
    if ($shownPath) { Write-Console "Run record: $shownPath" -kind detail }
#>
function ConvertTo-DisplayPath {
    param(
        [Parameter(Mandatory)][string]$path
    )

    $displayMode = [string](Get-ToolkitConfig -system 'Global' -configs 'toolkit')['toolkit'].recordPathDisplay

    if ($displayMode -eq 'none') { return $null }
    if ($displayMode -eq 'full') { return $path }

    $rootPrefix = (Get-GlobalPaths).Root.TrimEnd('\', '/') + [IO.Path]::DirectorySeparatorChar
    if ($path.StartsWith($rootPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $path.Substring($rootPrefix.Length)
    }
    return $path
}

<#
.SYNOPSIS
    Spells text in plain letters, for names leaving AD for a system that has no accents.
.DESCRIPTION
    An accent is split from its letter and dropped ('Muñoz' -> munoz, 'Élodie' -> elodie); the few letters
    that don't split are spelled out (ß -> ss, æ -> ae, ø -> o, œ -> oe, ł -> l, capitals as capitals).
    Lower-cased unless -keepCase. Used for logon names and SMTP prefixes (lower case) and X400 addresses
    (capitals kept). Anything else is left for the caller to strip by its own rules.
.PARAMETER text
    The text to spell out.
.PARAMETER keepCase
    Keep capitals as they are.
.EXAMPLE
    ConvertTo-PlainText -text 'Sæbø-Muñoz' -keepCase   # Saebo-Munoz
#>
function ConvertTo-PlainText {
    param(
        [string]$text,
        [switch]$keepCase
    )

    if (-not $text) { return '' }

    $plain = $text.Normalize([System.Text.NormalizationForm]::FormD) -replace '\p{Mn}', ''
    foreach ($spelling in @(@('ß', 'ss'), @('æ', 'ae'), @('Æ', 'AE'), @('ø', 'o'), @('Ø', 'O'), @('œ', 'oe'), @('Œ', 'OE'), @('ł', 'l'), @('Ł', 'L'))) {
        $plain = $plain.Replace($spelling[0], $spelling[1])
    }

    if ($keepCase) { return $plain }
    return $plain.ToLower()
}

#endregion [CONFIGURATION]

#region [PASSWORDS]

<#
.SYNOPSIS
    Generates a random password from a password profile in toolkit.json.
.DESCRIPTION
    A profile names its length, its character sets and how many characters each set must give.
    The minimum is taken from every set, the rest is filled from all the sets together, and the
    result is shuffled. Every pick uses the cryptographic random generator, never Get-Random,
    with rejection sampling so no character is likelier than another.
    A profile's optional firstCharacterFrom lists the sets the first character must come from
    (activeDirectory: upper and lower, so a pasted password never starts like an Excel formula).
    One of those characters, picked at random, is swapped to the front, so every minimum still holds.
    Returns plain text for the caller to show once and convert; never log or record it.
.PARAMETER profileName
    The profile under passwordProfiles in Configurations\Global\toolkit.json, such as
    'activeDirectory'. Also -profile (not the parameter name: $profile is an automatic variable).
.EXAMPLE
    $plainPassword = New-RandomPassword -profile 'activeDirectory'
#>
function New-RandomPassword {
    param(
        [Parameter(Mandatory)][Alias('profile')][string]$profileName
    )

    $profiles = (Get-ToolkitConfig -system 'Global' -configs 'toolkit')['toolkit'].passwordProfiles
    $passwordProfile = if ($profiles -and $profileName -notlike '_*') { $profiles.$profileName }
    if (-not $passwordProfile) {
        throw "toolkit.json has no password profile '$profileName' under passwordProfiles."
    }

    $length = [int]$passwordProfile.length
    $minimumFromEach = [int]$passwordProfile.minimumFromEach
    # Distinct characters per set; '_' names are comments, as elsewhere in the configs
    $characterSets = @($passwordProfile.characterSets.PSObject.Properties | Where-Object { $_.Name -notlike '_*' } |
        ForEach-Object { , ([char[]]([string]$_.Value) | Select-Object -Unique) })

    if ($characterSets.Count -eq 0 -or @($characterSets | Where-Object { $_.Count -eq 0 }).Count) {
        throw "Password profile '$profileName' needs at least one character set, and no empty ones."
    }
    if ($length -lt 1 -or $length -lt $characterSets.Count * $minimumFromEach) {
        throw "Password profile '$profileName': length $length is too short for $minimumFromEach from each of $($characterSets.Count) character sets."
    }

    # The characters a password may start with: every character of the named sets, or any when none are named
    $firstSetNames = @($passwordProfile.firstCharacterFrom | Where-Object { $_ })
    $firstCharacters = @()
    foreach ($setName in $firstSetNames) {
        $setValue = $passwordProfile.characterSets.$setName
        if (-not $setValue) { throw "Password profile '$profileName': firstCharacterFrom names '$setName', which is not one of its characterSets." }
        $firstCharacters += [char[]]([string]$setValue)
    }

    # Unbiased index below $count: a 32-bit value from the range's even part, so every index is equally likely.
    # RandomNumberGenerator.GetInt32 would do this, but Windows PowerShell 5.1's .NET doesn't have it
    $random = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    $bytes = New-Object byte[] 4
    $nextIndex = {
        param([int]$count)
        $limit = [uint64]4294967296 - ([uint64]4294967296 % [uint64]$count)
        do {
            $random.GetBytes($bytes)
            $value = [uint64][BitConverter]::ToUInt32($bytes, 0)
        } while ($value -ge $limit)
        [int]($value % [uint64]$count)
    }

    try {
        $allCharacters = @($characterSets | ForEach-Object { $_ } | Select-Object -Unique)
        $picked = New-Object System.Collections.Generic.List[char]
        foreach ($set in $characterSets) {
            for ($i = 0; $i -lt $minimumFromEach; $i++) { $picked.Add($set[(& $nextIndex $set.Count)]) }
        }
        while ($picked.Count -lt $length) { $picked.Add($allCharacters[(& $nextIndex $allCharacters.Count)]) }

        # Fisher-Yates, so the guaranteed characters don't sit at the front
        for ($i = $picked.Count - 1; $i -gt 0; $i--) {
            $j = & $nextIndex ($i + 1)
            $swap = $picked[$i]; $picked[$i] = $picked[$j]; $picked[$j] = $swap
        }

        # A required first character: one already in the password is swapped to the front, so the counts
        # don't change. With none there (only possible with minimumFromEach 0), the first is replaced
        if ($firstCharacters.Count -gt 0) {
            $allowedFirst = @(for ($i = 0; $i -lt $picked.Count; $i++) { if ($firstCharacters -ccontains $picked[$i]) { $i } })
            if ($allowedFirst.Count -gt 0) {
                $j = $allowedFirst[(& $nextIndex $allowedFirst.Count)]
                $swap = $picked[0]; $picked[0] = $picked[$j]; $picked[$j] = $swap
            } else {
                $picked[0] = $firstCharacters[(& $nextIndex $firstCharacters.Count)]
            }
        }

        return -join $picked
    } finally {
        $random.Dispose()
    }
}

#endregion [PASSWORDS]

#region [EXCEL EXPORT]

<#
.SYNOPSIS
    Private. Turns a column number into Excel letters: 1 -> A, 27 -> AA.
.PARAMETER columnIndex
    The 1-based column number.
.EXAMPLE
    ConvertTo-ExcelColumnLetter 28
#>
function ConvertTo-ExcelColumnLetter {
    param([Parameter(Mandatory)][int]$columnIndex)

    $letters = ''
    $remaining = $columnIndex

    while ($remaining -gt 0) {
        $remainder = ($remaining - 1) % 26
        # [string] first, or PowerShell adds the char codes instead of joining them
        $letters = [string][char](65 + $remainder) + $letters
        $remaining = [int](($remaining - $remainder - 1) / 26)
    }

    return $letters
}

<#
.SYNOPSIS
    Writes one or more worksheets to an .xlsx file and formats them from a column spec.
.DESCRIPTION
    EPPlus only, so it runs on servers without Office. The workbook is written to a temp file
    beside the destination and then moved into place, so an open report is never left half-written.
.PARAMETER sheets
    One hashtable per worksheet: @{ name = 'Headquarters'; tableName = 'HQ_DATA'; data = $rows }
.PARAMETER path
    Final .xlsx destination.
.PARAMETER columnSpecs
    One definition per column, in data order. Keys: header, format (an Excel number format,
    for date columns; every other value is written as text), align ('left', 'center', 'right'), width, conditionalFormat (list of
    @{ rule; value; background; font }).
.PARAMETER excelOptions
    Workbook settings: headerBold, headerFontSize, headerCenter, autoSize, freezeTopRow,
    fontSize (data cells; the header keeps headerFontSize), boldColumns (column keys whose data
    cells are bold), and template (an .xlsx whose theme the report inherits; {tokens} are expanded).
.PARAMETER readOnly
    Sets the read-only attribute after writing: people can open and save a copy, not overwrite it.
.EXAMPLE
    Export-ReportExcel -sheets $sheets -path $reportPath -columnSpecs $context.columns -excelOptions $context.excelOptions -readOnly
#>
function Export-ReportExcel {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable[]]$sheets,
        [Parameter(Mandatory)][string]$path,
        [hashtable[]]$columnSpecs,
        $excelOptions,
        [switch]$readOnly
    )

    # Conditional formatting colours are System.Drawing types; load them rather than rely on ImportExcel doing it
    Add-Type -AssemblyName System.Drawing -ErrorAction SilentlyContinue

    # --- Workbook-level options with sane fallbacks --------------------------
    $headerBold = if ($null -ne $excelOptions.headerBold) { [bool]$excelOptions.headerBold } else { $true }
    $headerFontSize = if ($excelOptions.headerFontSize) { [int]$excelOptions.headerFontSize } else { 11 }
    $headerCenter = if ($null -ne $excelOptions.headerCenter) { [bool]$excelOptions.headerCenter } else { $true }
    $autoSize = if ($null -ne $excelOptions.autoSize) { [bool]$excelOptions.autoSize } else { $true }
    $freezeTopRow = if ($null -ne $excelOptions.freezeTopRow) { [bool]$excelOptions.freezeTopRow } else { $true }
    $boldColumns = @($excelOptions.boldColumns | Where-Object { $_ })
    $dataFontSize = if ($excelOptions.fontSize) { [int]$excelOptions.fontSize } else { $null }

    # --- Make sure the destination folder exists -----------------------------
    $directory = Split-Path -Parent $path
    if (-not $directory) {
        # A bare file name: resolve it here so the temp file and the destination share a folder
        $directory = (Get-Location).ProviderPath
        $path = Join-Path $directory $path
    }
    # Checked once up front, because ImportExcel writes in several steps. Created only inside the toolkit
    Resolve-ToolkitFolder -folder $directory

    # Temp file lives beside the destination so the final move is a rename, not a copy.
    $tempPath = Join-Path $directory ('~' + [System.IO.Path]::GetFileNameWithoutExtension($path) + '.tmp.xlsx')
    Remove-Item -Path $tempPath -Force -ErrorAction SilentlyContinue

    # EPPlus writes no theme, so Excel would use the viewer's default; a template carries the right one. Missing = warning only
    $templatePath = if ($excelOptions.template) {
        Expand-PathToken -text ([string]$excelOptions.template)
    } else {
        $null
    }

    if ($templatePath) {
        if (Test-Path -LiteralPath $templatePath) {
            Copy-Item -LiteralPath $templatePath -Destination $tempPath -Force
            # Copy-Item keeps the read-only flag, which would stop EPPlus saving
            Set-ItemProperty -Path $tempPath -Name IsReadOnly -Value $false
        } else {
            Write-Console "Excel template '$templatePath' was not found. The report will use the viewer's default Excel theme." -kind warning
            $templatePath = $null
        }
    }

    $excelPackage = $null

    try {
        # --- Write every worksheet into a single package ---------------------
        foreach ($sheet in $sheets) {

            if (-not $sheet.data -or @($sheet.data).Count -eq 0) {
                Write-Console "Worksheet '$($sheet.name)' has no rows and was skipped." -kind warning
                continue
            }

            $exportParams = @{
                WorksheetName         = $sheet.name
                AutoSize              = $autoSize
                PassThru              = $true
                # A web address in AD stays text, not a link someone can be sent through
                NoHyperLinkConversion = '*'
                # AD values are text: '00123' and '374.4900' stay as written, not 123 and 374.49
                NoNumberConversion    = '*'
            }
            if ($sheet.tableName) { $exportParams.TableName = $sheet.tableName }

            # First sheet opens the package; the rest are added to it.
            if ($excelPackage) {
                $exportParams.ExcelPackage = $excelPackage
            } else {
                $exportParams.Path = $tempPath
            }

            $excelPackage = $sheet.data | Export-Excel @exportParams
        }

        if (-not $excelPackage) { throw "No data was written - every worksheet was empty." }

        # Drop the template's own sheets: anything that isn't one of ours
        if ($templatePath) {
            $reportSheetNames = @($sheets | ForEach-Object { $_.name })
            $placeholderNames = @($excelPackage.Workbook.Worksheets | Where-Object { $reportSheetNames -notcontains $_.Name } | ForEach-Object { $_.Name })

            foreach ($placeholderName in $placeholderNames) {
                $excelPackage.Workbook.Worksheets.Delete($placeholderName)
            }
        }

        # --- Format each worksheet -------------------------------------------
        foreach ($sheet in $sheets) {

            $worksheet = $excelPackage.Workbook.Worksheets[$sheet.name]
            if (-not $worksheet -or -not $worksheet.Dimension) { continue }

            $lastRow = $worksheet.Dimension.End.Row
            $lastColumn = $worksheet.Dimension.End.Column
            $lastColumnLetter = ConvertTo-ExcelColumnLetter $lastColumn

            # A report writes no formulas of its own, so any formula is AD text that began with '=' (anyone can set
            # their own phone or notes): put it back as the text it was, so Excel never runs it
            foreach ($cell in $worksheet.Cells[$worksheet.Dimension.Address]) {
                if ($cell.Formula) {
                    $formulaText = '=' + $cell.Formula
                    $cell.Formula = $null
                    $cell.Value = $formulaText
                }
            }

            $headerParams = @{
                Worksheet = $worksheet
                Range     = "A1:${lastColumnLetter}1"
                Bold      = $headerBold
                FontSize  = $headerFontSize
            }
            if ($headerCenter) { $headerParams.HorizontalAlignment = 'Center' }
            Set-ExcelRange @headerParams

            if ($freezeTopRow) {
                # Freeze above row 2, left of column 1 - i.e. lock the header row.
                $worksheet.View.FreezePanes(2, 1)
            }

            # Bigger data text is re-fitted, or numbers would show as ### in columns sized for the default
            if ($dataFontSize -and $lastRow -ge 2) {
                Set-ExcelRange -Worksheet $worksheet -Range "A2:${lastColumnLetter}${lastRow}" -FontSize $dataFontSize
                if ($autoSize) { $worksheet.Cells[$worksheet.Dimension.Address].AutoFitColumns() }
            }

            # Per-column formatting. Skipped when the sheet holds headers only.
            if ($columnSpecs -and $lastRow -ge 2) {

                for ($specIndex = 0; $specIndex -lt $columnSpecs.Count; $specIndex++) {

                    $spec = $columnSpecs[$specIndex]
                    $columnNumber = $specIndex + 1
                    if ($columnNumber -gt $lastColumn) { break }

                    $columnLetter = ConvertTo-ExcelColumnLetter $columnNumber
                    $dataRange = "${columnLetter}2:${columnLetter}${lastRow}"

                    $rangeParams = @{ Worksheet = $worksheet; Range = $dataRange }

                    if ($boldColumns -contains [string]$spec.key) { $rangeParams.Bold = $true }

                    switch ([string]$spec.align) {
                        'center' { $rangeParams.HorizontalAlignment = 'Center' }
                        'right' { $rangeParams.HorizontalAlignment = 'Right' }
                        'left' { $rangeParams.HorizontalAlignment = 'Left' }
                    }

                    # A date column's Excel format (attributes.json report.dateFormat), applied as given
                    if ($spec.format) { $rangeParams.NumberFormat = [string]$spec.format }

                    if ($rangeParams.Count -gt 2) { Set-ExcelRange @rangeParams }

                    if ($spec.width) { $worksheet.Column($columnNumber).Width = [double]$spec.width }

                    foreach ($rule in @($spec.conditionalFormat)) {

                        if (-not $rule) { continue }

                        $formatParams = @{
                            Worksheet         = $worksheet
                            Range             = $dataRange
                            BackgroundPattern = 'Solid'
                        }
                        if ($rule.background) {
                            $formatParams.BackgroundColor = [System.Drawing.ColorTranslator]::FromHtml([string]$rule.background)
                        }
                        if ($rule.font) {
                            $formatParams.ForegroundColor = [System.Drawing.ColorTranslator]::FromHtml([string]$rule.font)
                        }

                        switch ([string]$rule.rule) {
                            'contains' {
                                $formatParams.RuleType = 'ContainsText'
                                $formatParams.ConditionValue = [string]$rule.value
                            }
                            'notContains' {
                                $formatParams.RuleType = 'NotContainsText'
                                $formatParams.ConditionValue = [string]$rule.value
                            }
                            'notBlank' { $formatParams.RuleType = 'NotContainsBlanks' }
                            'blank' { $formatParams.RuleType = 'ContainsBlanks' }
                            'equals' {
                                $formatParams.RuleType = 'Equal'
                                $formatParams.ConditionValue = $rule.value
                            }
                            'greaterThan' {
                                $formatParams.RuleType = 'GreaterThan'
                                $formatParams.ConditionValue = $rule.value
                            }
                            'lessThan' {
                                $formatParams.RuleType = 'LessThan'
                                $formatParams.ConditionValue = $rule.value
                            }
                            default {
                                throw "Unknown conditionalFormat rule '$($rule.rule)' on column '$($spec.header)'. Valid rules: contains, notContains, notBlank, blank, equals, greaterThan, lessThan."
                            }
                        }

                        Add-ConditionalFormatting @formatParams
                    }
                }
            }

            # Autofit last, so widths account for the larger header font and number formats.
            if ($autoSize) {
                $worksheet.Cells[$worksheet.Dimension.Address].AutoFitColumns()

                # Re-apply explicit widths, which autofit just overwrote.
                if ($columnSpecs) {
                    for ($specIndex = 0; $specIndex -lt $columnSpecs.Count; $specIndex++) {
                        if ($columnSpecs[$specIndex].width -and ($specIndex + 1) -le $lastColumn) {
                            $worksheet.Column($specIndex + 1).Width = [double]$columnSpecs[$specIndex].width
                        }
                    }
                }
            }

            # Text that looks like a number would get Excel's green 'number stored as text' triangle; the sheet
            # tells Excel to ignore it. EPPlus has no setting for this, so it goes into the sheet's XML
            $sheetXml = $worksheet.WorksheetXml
            $sheetRoot = $sheetXml.DocumentElement
            $ignoredErrors = $sheetXml.CreateElement('ignoredErrors', $sheetRoot.NamespaceURI)
            $ignoredError = $sheetXml.CreateElement('ignoredError', $sheetRoot.NamespaceURI)
            $ignoredError.SetAttribute('sqref', $worksheet.Dimension.Address)
            $ignoredError.SetAttribute('numberStoredAsText', '1')
            [void]$ignoredErrors.AppendChild($ignoredError)

            # Excel refuses a sheet whose parts are out of order: ignoredErrors goes before any of these
            $laterElements = 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'
            $nextElement = @($sheetRoot.ChildNodes | Where-Object { $laterElements -contains $_.LocalName })[0]
            if ($nextElement) {
                [void]$sheetRoot.InsertBefore($ignoredErrors, $nextElement)
            } else {
                [void]$sheetRoot.AppendChild($ignoredErrors)
            }
        }

        Close-ExcelPackage $excelPackage
        $excelPackage = $null

        # --- Move the finished workbook into place ---------------------------
        # Clear read-only first, or the move fails against last run's protected file.
        if (Test-Path $path) {
            Set-ItemProperty -Path $path -Name IsReadOnly -Value $false -ErrorAction SilentlyContinue
        }

        # Excel holds a lock while a user has the file open, even read-only, so retry briefly.
        $moved = $false
        for ($attempt = 1; $attempt -le 3 -and -not $moved; $attempt++) {
            try {
                Move-Item -Path $tempPath -Destination $path -Force -ErrorAction Stop
                $moved = $true
            } catch {
                if ($attempt -eq 3) {
                    throw "Could not write '$path' - the file is most likely open by another user. The finished report was left at '$tempPath'. ($($_.Exception.Message))"
                }
                Start-Sleep -Seconds 2
            }
        }

        if ($readOnly) { Set-ItemProperty -Path $path -Name IsReadOnly -Value $true }

        return $path
    } finally {
        # Dispose the package on failure so the temp file is not left locked by this process.
        if ($excelPackage) { Close-ExcelPackage $excelPackage -NoSave }
    }
}

#endregion [EXCEL EXPORT]
