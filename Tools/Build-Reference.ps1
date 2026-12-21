<#
.SYNOPSIS
    Builds docs\Reference.md, the help for every script and function, from the comment-based help in the code.

.DESCRIPTION
    Reads each script in Scripts\ and each module in Modules\ without running them: the help (synopsis,
    description, parameters, outputs, examples), the param blocks (type, default, required, aliases, allowed
    values) and each module's export list from its manifest. The code is the source of truth, so a change to any
    help or parameter is followed by a run of this tool, in the same version; Tests\Static fails while
    docs\Reference.md is out of date.
    Runs on Windows PowerShell 5.1 and PowerShell 7. Writes UTF-8 without a BOM, CRLF.

.PARAMETER root
    The toolkit folder. Default: the folder above Tools\.

.PARAMETER outFile
    Where the Markdown goes. Default: docs\Reference.md under root.

.EXAMPLE
    .\Tools\Build-Reference.ps1
#>
param(
    [string]$root = (Split-Path -Parent $PSScriptRoot),
    [string]$outFile
)
$root = (Resolve-Path -LiteralPath $root).Path.TrimEnd('\', '/')
if (-not $outFile) { $outFile = Join-Path (Join-Path $root 'docs') 'Reference.md' }
$functionAstType = [System.Management.Automation.Language.FunctionDefinitionAst]

function Get-ParamRow {
    param($paramAst, $help)
    $name = $paramAst.Name.VariablePath.UserPath
    $typeAst = $paramAst.Attributes | Where-Object { $_ -is [System.Management.Automation.Language.TypeConstraintAst] } | Select-Object -First 1
    $type = if ($typeAst) { $typeAst.TypeName.FullName } else { 'object' }
    $required = $false; $extra = @()
    foreach ($a in @($paramAst.Attributes | Where-Object { $_ -is [System.Management.Automation.Language.AttributeAst] })) {
        switch ($a.TypeName.Name) {
            'Parameter' { foreach ($na in $a.NamedArguments) { if ($na.ArgumentName -eq 'Mandatory') { $required = ($na.ExpressionOmitted -or $na.Argument.Extent.Text -match 'true') } } }
            'Alias' { $extra += 'Aliases: ' + (($a.PositionalArguments | ForEach-Object { "-$($_.Value)" }) -join ', ') + '.' }
            'ValidateSet' { $extra += 'Allowed: ' + (($a.PositionalArguments | ForEach-Object { "``$($_.Value)``" }) -join ', ') + '.' }
            'ValidateRange' { $extra += 'Range: ' + (($a.PositionalArguments | ForEach-Object { $_.Extent.Text }) -join ' to ') + '.' }
        }
    }
    $text = if ($help -and $help.Parameters.ContainsKey($name.ToUpper())) { $help.Parameters[$name.ToUpper()] } else { '*(no help)*' }
    $text = (($text -split '\r?\n' | ForEach-Object { $_.Trim() }) -join ' ').Trim()
    # Help text that already names the aliases or allowed values doesn't need them twice
    $extra = @($extra | Where-Object { $_ -notmatch '^Aliases' -or $text -notmatch 'Alias' })
    $default = if ($required) { 'Required' } elseif ($paramAst.DefaultValue) { '`' + $paramAst.DefaultValue.Extent.Text + '`' } elseif ($type -eq 'switch') { 'Off' } else { '—' }
    $cells = @("``-$name``", "``$type``", $default, ((@($text) + $extra) -join ' '))
    '| ' + (($cells | ForEach-Object { $_ -replace '\|', '\|' }) -join ' | ') + ' |'
}

function Format-Entry {
    param($ast, $title, $help, $paramAsts, [string]$level = '###', [string[]]$preface = @())
    $lines = @("$level $title", '') + $preface
    if ($help.Synopsis) { $lines += ConvertTo-Paragraph ($help.Synopsis -replace '^\s*Private\.\s*') }
    if ($help.Description) { $lines += ConvertTo-Paragraph $help.Description }
    if (@($paramAsts).Count) {
        $lines += '| Parameter | Type | Default | Description |'
        $lines += '|---|---|---|---|'
        foreach ($p in $paramAsts) { $lines += Get-ParamRow $p $help }
        $lines += ''
    } else { $lines += '*No parameters.*'; $lines += '' }
    if ($help.Outputs) { $lines += '**Returns:** ' + ((@($help.Outputs) | ForEach-Object { (($_ -split '\r?\n' | ForEach-Object { $_.Trim() }) -join ' ').Trim() }) -join ' '); $lines += '' }
    if ($help.Examples) {
        $lines += '```powershell'
        foreach ($ex in $help.Examples) {
            $exLines = @($ex.Trim() -split '\r?\n')
            $lines += $exLines[0].Trim()
            # Help treats an example's first line as code and the rest as remarks. A later line that reads as
            # code (a variable, a keyword, a brace, a script path or a Verb-Noun command) stays code; prose
            # becomes a comment
            foreach ($rest in ($exLines | Select-Object -Skip 1)) {
                $restText = $rest.Trim()
                if (-not $restText) { continue }
                $isCode = $restText -cmatch '^(\$|[{}]|\.\\|& |(if|elseif|else|foreach|for|while|switch|try|catch|return)\b|[A-Z][a-z]+-[A-Z]\w*(\s|$))'
                $lines += if ($isCode) { $restText } else { '# ' + $restText }
            }
        }
        $lines += '```'; $lines += ''
    }
    $lines
}

function ConvertTo-Paragraph {
    # Rejoins help text wrapped for the console. Kept: paragraphs, list items, and lines indented
    # deeper than their paragraph (aligned tables), which become a text block.
    param([string]$text)
    $out = @()
    foreach ($para in ($text.Trim("`r", "`n") -split '\r?\n\s*\r?\n')) {
        $items = @(); $mode = 'text'; $baseIndent = -1; $listIndent = -1
        foreach ($raw in ($para -split '\r?\n')) {
            $line = $raw.Trim()
            if (-not $line) { continue }
            $indent = $raw.Length - $raw.TrimStart().Length
            if ($baseIndent -lt 0) { $baseIndent = $indent }
            $isItem = $line -match '^(\d+[.)]|[-*])\s'
            if ($isItem) {
                if ($mode -eq 'block') { $items += '```'; $items += '' } elseif ($mode -eq 'text' -and $items.Count) { $items += '' }
                $mode = 'list'; $listIndent = $indent; $items += $line
            } elseif ($mode -eq 'list' -and $indent -gt $listIndent) {
                $items[-1] += " $line"
            } elseif ($indent -gt $baseIndent -and $mode -ne 'list') {
                if ($mode -ne 'block') { if ($items.Count) { $items += '' }; $items += '```text'; $mode = 'block'; $blockIndent = $indent }
                $items += $raw.Substring([Math]::Min($indent, $blockIndent)).TrimEnd()
            } else {
                if ($mode -eq 'block') { $items += '```'; $items += '' } elseif ($mode -eq 'list') { $items += '' }
                if ($mode -ne 'text' -or -not $items.Count) { $items += $line } else { $items[-1] += " $line" }
                $mode = 'text'; $baseIndent = $indent
            }
        }
        if ($mode -eq 'block') { $items += '```' }
        $out += $items; $out += ''
    }
    $out
}

function Get-ParamAsts { param($fn) if ($fn.Body.ParamBlock) { $fn.Body.ParamBlock.Parameters } elseif ($fn.Parameters) { $fn.Parameters } else { @() } }
function Get-Anchor { param([string]$text) ($text.ToLower() -replace '[^a-z0-9 \-]', '' -replace ' ', '-') }

$scriptFiles = Get-ChildItem -LiteralPath (Join-Path $root 'Scripts') -Recurse -Filter *.ps1 | Sort-Object Name
$moduleFiles = Get-ChildItem -LiteralPath (Join-Path $root 'Modules') -Recurse -Filter *.psm1 | Sort-Object Name

$body = @(); $toc = @('## Contents', '')
$toc += '- **Scripts:** ' + (($scriptFiles | ForEach-Object { "[$($_.BaseName)](#$(Get-Anchor $_.BaseName))" }) -join ' · ')
foreach ($m in $moduleFiles) { $toc += "- **Module:** [$($m.BaseName)](#$(Get-Anchor "module-$($m.BaseName)"))" }
$toc += ''

$body += '## Scripts', ''
foreach ($file in $scriptFiles) {
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$null, [ref]$null)
    $relative = $file.FullName.Substring($root.Length + 1) -replace '/', '\'
    $help = $ast.GetHelpContent()
    $body += Format-Entry $ast $file.BaseName $help (@(if ($ast.ParamBlock) { $ast.ParamBlock.Parameters })) '###' @("``$relative``", '')
    $helpers = @($ast.FindAll({ param($n) $n -is $functionAstType }, $true))
    if ($helpers.Count) {
        $body += "**Helper functions inside $($file.BaseName)** (not callable from outside the script):", ''
        foreach ($fn in $helpers) { $body += Format-Entry $fn $fn.Name $fn.GetHelpContent() (Get-ParamAsts $fn) '####' }
    }
}

foreach ($file in $moduleFiles) {
    $manifest = Join-Path $file.DirectoryName "$($file.BaseName).psd1"
    $data = if (Get-Command Import-PowerShellDataFile -ErrorAction SilentlyContinue) { Import-PowerShellDataFile $manifest } else { & ([scriptblock]::Create([IO.File]::ReadAllText($manifest))) }
    $exported = @($data.FunctionsToExport)
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$null, [ref]$null)
    $functions = @($ast.FindAll({ param($n) $n -is $functionAstType }, $true))
    $body += "## Module $($file.BaseName)", ''
    $body += "``Modules\$($file.BaseName)\`` · $($exported.Count) exported, $(($functions | Where-Object { $exported -notcontains $_.Name }).Count) private", ''
    $body += '| Function | Exported | Purpose |', '|---|---|---|'
    foreach ($fn in $functions) {
        $purpose = (($fn.GetHelpContent().Synopsis -replace '^\s*Private\.\s*' -split '\r?\n' | ForEach-Object { $_.Trim() }) -join ' ').Trim()
        $body += "| [$($fn.Name)](#$(Get-Anchor $fn.Name)) | $(if ($exported -contains $fn.Name) { 'Yes' } else { 'No' }) | $($purpose -replace '\|', '\|') |"
    }
    $body += ''
    foreach ($fn in $functions) {
        $preface = if ($exported -contains $fn.Name) { @() } else { @('*Private: used only inside the module.*', '') }
        $body += Format-Entry $fn $fn.Name $fn.GetHelpContent() (Get-ParamAsts $fn) '###' $preface
    }
}

# One toolkit version, kept in ITAT.Global.Core's manifest; the scripts carry none
$versionManifest = Join-Path (Join-Path (Join-Path $root 'Modules') 'ITAT.Global.Core') 'ITAT.Global.Core.psd1'
$toolkitData = if (Get-Command Import-PowerShellDataFile -ErrorAction SilentlyContinue) { Import-PowerShellDataFile $versionManifest } else { & ([scriptblock]::Create([IO.File]::ReadAllText($versionManifest))) }

$header = @(
    '# Reference', ''
    "**Toolkit version:** $($toolkitData.ModuleVersion). One version covers every script and module.", ''
    'Every script and function in the toolkit, with its parameters. **Generated from the help in the code** by `Tools\Build-Reference.ps1`, so the code is the source of truth: if the two disagree, fix the help in the code and run the tool again.', ''
    '**Reading the tables:** *Default* shows `Required` for mandatory parameters, the default value in code, `Off` for switches, or — when there is none. `Get-Help {script or function} -Full` shows the same text in the console.', ''
)
$text = (($header + $toc + $body) -join "`r`n") -replace '(\r\n){3,}', "`r`n`r`n"
# Angle-bracket placeholders in the help ('<name>.OLD') would be read as HTML tags and break the Markdown
# below them: outside code they become {name}, and the literal <clear> token goes in backticks
$segments = [regex]::Split($text, '(```[\s\S]*?```|`[^`\r\n]*`)')
for ($i = 0; $i -lt $segments.Count; $i += 2) {
    $segments[$i] = [regex]::Replace($segments[$i], "<(?!clear>)([A-Za-z0-9][A-Za-z0-9 ._'\-]{0,38})>", '{$1}')
    $segments[$i] = $segments[$i].Replace('<clear>', '`<clear>`')
}
$text = -join $segments
[IO.File]::WriteAllText($outFile, $text.TrimEnd() + "`r`n", (New-Object System.Text.UTF8Encoding($false)))
"Wrote $outFile ($(($text -split "`n").Count) lines)"
