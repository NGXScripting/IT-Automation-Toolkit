<#
    Helpers for the toolkit's Pester tests.

    New-ToolkitSandbox      a throwaway copy of the toolkit that runs on the made-up configs in Tests\Data
    Invoke-ToolkitScript    runs one script end to end in a child process against the stub AD and stub Exchange
    Get-ScriptFunction      takes functions out of a script without running it, for unit tests
    ConvertFrom-ChildErrorText  a child's error text without Windows PowerShell 5.1's CLIXML copy of its other streams
#>

$script:repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
. (Join-Path $PSScriptRoot 'Find-TestModule.ps1')

<#
.SYNOPSIS
    Builds a throwaway copy of the toolkit under a folder and returns its root.
.DESCRIPTION
    Copies Scripts, Modules and Templates from the repo; Configurations come from Tests\Data\Configurations,
    never the repo's own. Dependencies hold the stub ActiveDirectory and ImportExcel, which the scripts'
    Initialize-ExternalModules finds there first, so no production code changes for the tests.
    With -realExcel, Dependencies hold the real ImportExcel instead of the stub (the repo's Dependencies copy, or
    else the installed one), for tests about what a workbook holds.
    Off Windows its reports.json then has autosize off: autofit needs GDI+.
    Import a module from the sandbox (not the repo), so Get-GlobalPaths and every config read point at it.
.PARAMETER path
    Folder to build in, normally $TestDrive.
.PARAMETER realConfig
    Configurations come from the repo's own Configurations, with environment.json's domainControllers cleared so
    the stub's DC is used: for Tests\Config only, the checks of the site's own files. Every other test
    runs on Tests\Data.
.PARAMETER realExcel
    Use the real ImportExcel (Dependencies\ImportExcel, or else the installed module), not the stub: a report is
    really written, a workbook really read.
.PARAMETER configEdits
    Config files to change in this sandbox only, each a regular expression and its replacement, keyed by the path
    under Configurations: @{ 'ActiveDirectory/employeeStandardizations.json' = '"onUnknown": "hold"', '"onUnknown": "write"' }.
    More pairs for one file follow in turn: pattern, replacement, pattern, replacement.
    A pattern the file doesn't hold throws, so a renamed key fails loudly. A test that needs a config changed gets
    a sandbox of its own, so nothing has to be put back.
.EXAMPLE
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
#>
function New-ToolkitSandbox {
    param([Parameter(Mandatory)][string]$path, [hashtable]$configEdits = @{}, [switch]$realExcel, [switch]$realConfig)

    $sandbox = Join-Path $path ('toolkit-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
    New-Item -ItemType Directory -Path $sandbox | Out-Null
    foreach ($folder in 'Scripts', 'Modules', 'Templates') {
        $from = Join-Path $script:repoRoot $folder
        if (Test-Path -LiteralPath $from) { Copy-Item -LiteralPath $from -Destination $sandbox -Recurse }
    }
    $configFrom = if ($realConfig) { Join-Path $script:repoRoot 'Configurations' } else { Join-Path $PSScriptRoot '../Data/Configurations' }
    Copy-Item -LiteralPath $configFrom -Destination $sandbox -Recurse
    if ($realConfig) {
        # The real file names the site's DC: cleared, so nothing in a test can reach it
        $configEdits = $configEdits.Clone()
        $dcEdit = @('"domainControllers":\s*\[[^\]]*\]', '"domainControllers": []')
        if ($configEdits.ContainsKey('ActiveDirectory/environment.json')) { $configEdits['ActiveDirectory/environment.json'] = @($configEdits['ActiveDirectory/environment.json']) + $dcEdit } else { $configEdits['ActiveDirectory/environment.json'] = $dcEdit }
    }
    $dependencies = Join-Path $sandbox 'Dependencies'
    New-Item -ItemType Directory -Path $dependencies | Out-Null
    Copy-Item -LiteralPath (Join-Path $PSScriptRoot '../Stubs/ActiveDirectory') -Destination $dependencies -Recurse
    if ($realExcel) {
        $excelManifest = Find-TestModule -name 'ImportExcel' -root $script:repoRoot
        if (-not $excelManifest) { throw "ImportExcel isn't in Dependencies\ImportExcel or installed: Save-Module ImportExcel -RequiredVersion 7.8.10 -Path .\Dependencies" }
        # In a version folder, as Save-Module lays it out
        $excelTarget = New-Item -ItemType Directory -Path (Join-Path $dependencies "ImportExcel/$((Import-PowerShellDataFile -LiteralPath $excelManifest.FullName).ModuleVersion)")
        Copy-Item -Path (Join-Path $excelManifest.Directory.FullName '*') -Destination $excelTarget.FullName -Recurse
    } else {
        Copy-Item -LiteralPath (Join-Path $PSScriptRoot '../Stubs/ImportExcel') -Destination $dependencies -Recurse
    }
    # Autofit measures text with GDI+, which isn't there off Windows: ImportExcel only warns, the toolkit's own autofit throws
    if ($realExcel -and [Environment]::OSVersion.Platform -ne 'Win32NT') {
        $configEdits = $configEdits.Clone()
        $reportsEdit = @('"autoSize":\s*true', '"autoSize": false')
        if ($configEdits.ContainsKey('ActiveDirectory/reports.json')) { $configEdits['ActiveDirectory/reports.json'] = @($configEdits['ActiveDirectory/reports.json']) + $reportsEdit } else { $configEdits['ActiveDirectory/reports.json'] = $reportsEdit }
    }
    foreach ($folder in 'Logs', 'Data') { New-Item -ItemType Directory -Path (Join-Path $sandbox $folder) | Out-Null }
    foreach ($file in $configEdits.Keys) {
        $configPath = Join-Path $sandbox "Configurations/$file"
        $edit = @($configEdits[$file])
        $text = Get-Content -LiteralPath $configPath -Raw
        # Pairs in turn: a pattern, its replacement, then the next pattern
        for ($i = 0; $i -lt $edit.Count; $i += 2) {
            if ($text -notmatch $edit[$i]) { throw "'$($edit[$i])' isn't in $file." }
            $text = $text -replace $edit[$i], $edit[$i + 1]
        }
        Set-Content -LiteralPath $configPath $text -NoNewline
    }
    return $sandbox
}

<#
.SYNOPSIS
    Runs one toolkit script in a child process against the stub AD, and returns what happened.
.DESCRIPTION
    Always a child process: the scripts exit, import their modules with -Force (which drops Pester mocks) and
    set the process execution policy. The child is the same shell as this one, so -Shell both covers 5.1 and 7.
    The stub state is handed over as a file; every AD call is logged to a file as it happens, so a killed run
    (an exitOn rule) still reports its calls. Every child has the stub Exchange session (Stubs\Exchange.ps1),
    so no run can reach a real server; its state is the state's exchange key. Read-Host hands out the answers in order and throws 'PROMPTED'
    when they run out. While the child runs, a listener answers on 9389, the AD Web Services port
    Connect-DomainController checks (one child at a time).
    The child gets no console window to share: in Windows PowerShell 5.1 a child sharing the test's console wrote
    its host output to that console as well as to the captured text. Output and error text are captured as
    UTF-8; text holds the output, then the errors (in 5.1 without the CLIXML copy of the console).
    A child still running after -timeoutSeconds is stopped, and exit is 'timeout': a hang fails its test
    instead of stopping the whole suite.
    objects is the stub's objects as the script left them (a new user keeps its password as StubPassword), or none
    when the run was killed or timed out.
.PARAMETER sandbox
    The root New-ToolkitSandbox returned.
.PARAMETER script
    Script name without .ps1: 'Sync-ADGroups'.
.PARAMETER arguments
    The script's arguments, as typed: "-site HQ -WhatIf".
.PARAMETER state
    The stub's starting state: @{ objects = @(...); fail = @(...); exchange = @{ ... } } (see the stubs' headers).
.PARAMETER answers
    Answers to the script's prompts, in order. '' is an Enter.
.PARAMETER timeoutSeconds
    How long the child may run before it is stopped. Default 120.
.PARAMETER traceFile
    A file that gets everything the script hands Write-Host and ConvertTo-SecureString, as module logging would
    record it. Both still do their work.
.PARAMETER sessionWhatIf
    Sets WhatIfPreference for the whole child session before the script runs, as 'powershell -File script.ps1
    -WhatIf' and VS Code's Run do, so module code and the Exchange proxies see it too.
.PARAMETER languageMode
    The child session's language mode when the script starts: 'ConstrainedLanguage' stands in for an AppLocker or
    WDAC policy.
.PARAMETER dotSource
    Runs the script dot-sourced ('. script.ps1'), as VS Code's and the ISE's F5 do, and returns the names of the
    session's variables afterwards as variables.
.EXAMPLE
    $run = Invoke-ToolkitScript -sandbox $sandbox -script 'Sync-ADPlacement' -arguments '-site HQ -WhatIf' -state @{ objects = $objects }
    $run.exit | Should -Be 0
#>
function Invoke-ToolkitScript {
    param(
        [Parameter(Mandatory)][string]$sandbox,
        [Parameter(Mandatory)][string]$script,
        [string]$arguments = '',
        [hashtable]$state = @{},
        [string[]]$answers = @(),
        [int]$timeoutSeconds = 120,
        [string]$traceFile = '',
        [switch]$sessionWhatIf,
        [ValidateSet('', 'ConstrainedLanguage')][string]$languageMode = '',
        [switch]$dotSource
    )

    $scriptPath = @(Get-ChildItem -LiteralPath (Join-Path $sandbox 'Scripts') -Recurse -Filter "$script.ps1")[0].FullName
    if (-not $scriptPath) { throw "No script named '$script' in the sandbox." }
    $stateFile = Join-Path $sandbox 'stub-state.xml'
    $callsFile = Join-Path $sandbox 'stub-calls.txt'
    $endFile = Join-Path $sandbox 'stub-end.xml'
    $variablesFile = Join-Path $sandbox 'stub-variables.txt'
    Remove-Item -LiteralPath $callsFile, $endFile, $variablesFile -ErrorAction SilentlyContinue
    $childState = @{ objects = @(); answers = @($answers) }
    foreach ($key in $state.Keys) { $childState[$key] = $state[$key] }
    $childState.callsFile = $callsFile
    $childState | Export-Clixml -LiteralPath $stateFile

    $quote = { param($text) "'" + ($text -replace "'", "''") + "'" }
    $exchangeStub = Join-Path $PSScriptRoot '../Stubs/Exchange.ps1'
    $trace = if ($traceFile) {
        @"
function global:Write-Host { param([Parameter(Position = 0)]`$Object, [ConsoleColor]`$ForegroundColor, [switch]`$NoNewline) Add-Content -LiteralPath $(& $quote $traceFile) -Value ([string]`$Object); `$passOn = @{ Object = `$Object; NoNewline = `$NoNewline }; if (`$PSBoundParameters.ContainsKey('ForegroundColor')) { `$passOn.ForegroundColor = `$ForegroundColor }; Microsoft.PowerShell.Utility\Write-Host @passOn }
function global:ConvertTo-SecureString { param([Parameter(Position = 0)][string]`$String, [switch]`$AsPlainText, [switch]`$Force) Add-Content -LiteralPath $(& $quote $traceFile) -Value ('ConvertTo-SecureString ' + `$String); Microsoft.PowerShell.Security\ConvertTo-SecureString -String `$String -AsPlainText -Force }
"@
    }
    $bootstrap = @"
try { [Console]::OutputEncoding = [Text.UTF8Encoding]::new(`$false) } catch { }
function global:Set-ExecutionPolicy { param(`$Scope, `$ExecutionPolicy, [switch]`$Force) }
function global:Get-ExecutionPolicy { param(`$Scope) 'Bypass' }
function global:Clear-Host { }
function global:Out-GridView { }
`$global:stub = Import-Clixml -LiteralPath $(& $quote $stateFile)
`$global:stubAnswers = [System.Collections.Queue]::new(@(`$global:stub.answers | Where-Object { `$null -ne `$_ }))
function global:Read-Host {
    param([Parameter(Position = 0)]`$Prompt, [switch]`$AsSecureString)
    if (`$global:stubAnswers.Count -eq 0) { throw "PROMPTED: `$Prompt" }
    `$answer = [string]`$global:stubAnswers.Dequeue()
    if (`$AsSecureString) { return (ConvertTo-SecureString -String `$answer -AsPlainText -Force) }
    return `$answer
}
$trace
. $(& $quote $exchangeStub)
$(if ($sessionWhatIf) { '$global:WhatIfPreference = $true' })
$(if ($languageMode) { '$ExecutionContext.SessionState.LanguageMode = ''' + $languageMode + "'" })
$(if ($dotSource) { '.' } else { '&' }) $(& $quote $scriptPath) $arguments
`$code = `$LASTEXITCODE
$(if ($dotSource) { '(Get-Variable).Name | Set-Content -LiteralPath ' + (& $quote $variablesFile) })
`$global:stub.objects | Export-Clixml -LiteralPath $(& $quote $endFile)
exit `$code
"@
    # Encoded, so quotes and spaces reach Windows PowerShell 5.1 intact
    $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($bootstrap))
    $shell = [Diagnostics.Process]::GetCurrentProcess().MainModule.FileName

    $listener = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, 9389)
    # Already in use means another listener answers for us
    try { $listener.Start() } catch { $listener = $null }
    $started = Get-Date
    try {
        # A process of its own, with no window: nothing it writes can reach the test's console
        $startInfo = [System.Diagnostics.ProcessStartInfo]::new($shell)
        $startInfo.Arguments = "-NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -OutputFormat Text -EncodedCommand $encoded"
        $startInfo.UseShellExecute = $false
        $startInfo.CreateNoWindow = $true
        $startInfo.RedirectStandardInput = $true
        $startInfo.RedirectStandardOutput = $true
        $startInfo.RedirectStandardError = $true
        $startInfo.StandardOutputEncoding = [Text.UTF8Encoding]::new($false)
        $startInfo.StandardErrorEncoding = [Text.UTF8Encoding]::new($false)
        $process = [System.Diagnostics.Process]::Start($startInfo)
        # No keyboard: a prompt the stub doesn't answer can't wait
        $process.StandardInput.Close()
        # Both read at once, so a full error pipe can't stall the child
        $outputRead = $process.StandardOutput.ReadToEndAsync()
        $errorRead = $process.StandardError.ReadToEndAsync()
        # Stopped, not waited on forever: its pipes close, so the reads below still finish with what it wrote
        if ($process.WaitForExit($timeoutSeconds * 1000)) {
            $process.WaitForExit()
            $exitCode = $process.ExitCode
        } else {
            $process.Kill()
            $process.WaitForExit()
            $exitCode = 'timeout'
        }
        $output = $outputRead.Result + (ConvertFrom-ChildErrorText -text $errorRead.Result)
        $process.Dispose()
    } finally {
        if ($listener) { $listener.Stop() }
    }

    $logged = @(Get-Content -LiteralPath $callsFile -Encoding UTF8 -ErrorAction SilentlyContinue)
    # Only this run's records: the sandbox keeps earlier ones (Update reads the mailbox run's)
    $recordFiles = @(Get-ChildItem -LiteralPath (Join-Path $sandbox 'Logs') -Recurse -Filter '*.json' -File | Where-Object { $_.LastWriteTime -ge $started } | Sort-Object LastWriteTime)
    return [PSCustomObject]@{
        exit       = $exitCode
        text       = $output
        calls      = @($logged | Where-Object { $_ -like 'W *' } | ForEach-Object { $_.Substring(2) })
        reads      = @($logged | Where-Object { $_ -like 'R *' } | ForEach-Object { $_.Substring(2) })
        objects    = @(if (Test-Path -LiteralPath $endFile) { Import-Clixml -LiteralPath $endFile })
        variables  = @(Get-Content -LiteralPath $variablesFile -ErrorAction SilentlyContinue)
        records    = @($recordFiles | ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw -Encoding UTF8 | ConvertFrom-Json })
        recordText = ($recordFiles | ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw -Encoding UTF8 }) -join "`n"
    }
}

<#
.SYNOPSIS
    Takes named functions out of a script by its syntax tree, without running the script.
.DESCRIPTION
    Returns one script block holding the functions. Dot-source it where the test needs them:
    . (Get-ScriptFunction ...). The block isn't bound to this module, so they land in the caller's scope.
    A name that isn't in the script throws, so a renamed function fails loudly.
.PARAMETER path
    The script's full path (in a sandbox).
.PARAMETER name
    The function names.
.EXAMPLE
    . (Get-ScriptFunction -path (Join-Path $sandbox 'Scripts/ActiveDirectory/Update-ADEmployee.ps1') -name 'Compare-Properties')
#>
function Get-ScriptFunction {
    param(
        [Parameter(Mandatory)][string]$path,
        [Parameter(Mandatory)][string[]]$name
    )

    $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
    $found = @($ast.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $name -contains $node.Name }, $true))
    $missing = @($name | Where-Object { @($found.Name) -notcontains $_ })
    if ($missing) { throw "Not in $(Split-Path -Leaf $path): $($missing -join ', ')" }
    return [scriptblock]::Create((@($found | ForEach-Object { $_.Extent.Text }) -join "`n`n"))
}

<#
.SYNOPSIS
    Returns a child process's error text without the CLIXML block Windows PowerShell 5.1 adds to it.
.DESCRIPTION
    A 5.1 child whose error output is captured also writes its other streams there (every Write-Host line,
    progress) as one serialized block after '#< CLIXML', so each console line would be counted again.
    The text before the block is kept, and from the block only the error records, as plain lines. A block that
    can't be read is kept as it is, so nothing is lost. PowerShell 7 writes no block: the text comes back unchanged.
.PARAMETER text
    The child's error text.
.EXAMPLE
    ConvertFrom-ChildErrorText -text $process.StandardError.ReadToEnd()
#>
function ConvertFrom-ChildErrorText {
    param([AllowEmptyString()][AllowNull()][string]$text)

    $marker = '#< CLIXML'
    $at = if ($text) { $text.IndexOf($marker) } else { -1 }
    if ($at -lt 0) { return [string]$text }
    try {
        [xml]$block = $text.Substring($at + $marker.Length).Trim()
        # Error records come as <S S="Error"> lines or an <Obj S="Error"> with a ToString; _x000D__x000A_ is a line break
        $errors = foreach ($node in @($block.DocumentElement.ChildNodes | Where-Object { $_.Attributes -and $_.GetAttribute('S') -eq 'Error' })) {
            $value = if ($node.LocalName -eq 'Obj') { $node.SelectSingleNode('*[local-name()="ToString"]').InnerText } else { $node.InnerText }
            [System.Xml.XmlConvert]::DecodeName([string]$value)
        }
        return $text.Substring(0, $at) + (@($errors) -join '')
    } catch {
        return $text
    }
}
