<#
    The toolkit's own code, read without running it. Scripts\ and
    Modules\ of the repo itself; not Tests\, Dependencies or the configs. The toolkit version lives only in the
    manifests: both carry the one in ITAT.Global.Core.psd1, and no script carries a .VERSION (or a .GUID) of its own.
    docs\Reference.md is checked against the help in the code (Tools\Build-Reference.ps1). The example configs
    (Tests\Data, shipped as the public copy's Configurations\) are held to the same comment rules as the real ones.
    Every code file in Scripts\, Modules\, Tools\ and Tests\ is checked for leftover work markers in its comments.
    Every shipped text file is checked for internal tracking IDs, which mean nothing outside the maintainer's notes.
#>

BeforeDiscovery {
    $repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
    # Filtered with Where-Object: Windows PowerShell 5.1 ignores -Include when -LiteralPath is used
    $codeFiles = foreach ($folder in 'Scripts', 'Modules') {
        Get-ChildItem -LiteralPath (Join-Path $repoRoot $folder) -Recurse -File | Where-Object { '.ps1', '.psm1', '.psd1' -contains $_.Extension } | ForEach-Object {
            @{ path = $_.FullName; name = $_.FullName.Substring($repoRoot.Length + 1); extension = $_.Extension }
        }
    }
    $manifests = @(Get-ChildItem -LiteralPath (Join-Path $repoRoot 'Modules') -Recurse -Filter '*.psd1' | ForEach-Object { @{ path = $_.FullName; name = $_.Name } })
}

BeforeAll {
    $repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
    $toolkitVersion = (Import-PowerShellDataFile -LiteralPath (Join-Path $repoRoot 'Modules/ITAT.Global.Core/ITAT.Global.Core.psd1')).ModuleVersion
    $sevenOnlyKinds = @('QuestionQuestion', 'QuestionQuestionEquals', 'QuestionDot', 'QuestionLBracket', 'AndAnd', 'OrOr')
}

Describe 'Static: <name>' -ForEach $codeFiles {
    BeforeAll {
        $tokens = $null
        $parseErrors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$tokens, [ref]$parseErrors)
        $text = [IO.File]::ReadAllText($path)
        $findCommands = { param([string[]]$names) @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $names -contains $n.GetCommandName() }, $true)) }
    }

    It 'parses' {
        @($parseErrors | ForEach-Object { "$($_.Message) line $($_.Extent.StartLineNumber)" }) | Should -BeNullOrEmpty
    }

    It 'uses no PowerShell 7-only syntax (?? ?. && ||), since production is 5.1' {
        @($tokens | Where-Object { $sevenOnlyKinds -contains $_.Kind.ToString() } | ForEach-Object { "$($_.Kind) line $($_.Extent.StartLineNumber)" }) | Should -BeNullOrEmpty
    }

    It 'is UTF-8 with a BOM and CRLF line ends' {
        $bytes = [IO.File]::ReadAllBytes($path)
        ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) | Should -BeTrue -Because 'without a BOM, 5.1 reads the file as ANSI'
        ($text -replace "`r`n", '') -match "`n" | Should -BeFalse -Because 'every line ends in CRLF'
    }

    It 'has a synopsis, an example and every .PARAMETER for each function' {
        $problems = foreach ($definition in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
            $help = $definition.GetHelpContent()
            if (-not $help -or -not $help.Synopsis -or $help.Examples.Count -eq 0) { "$($definition.Name): synopsis or example missing" }
            $parameters = @(if ($definition.Body.ParamBlock) { $definition.Body.ParamBlock.Parameters.Name.VariablePath.UserPath } elseif ($definition.Parameters) { $definition.Parameters.Name.VariablePath.UserPath })
            foreach ($parameter in $parameters) { if (-not $help -or -not $help.Parameters.ContainsKey($parameter.ToUpper())) { "$($definition.Name): no .PARAMETER $parameter" } }
        }
        @($problems) | Should -BeNullOrEmpty
    }

    It 'warns only through Write-Console -kind warning, never Write-Warning' {
        @(& $findCommands 'Write-Warning' | ForEach-Object { "line $($_.Extent.StartLineNumber)" }) | Should -BeNullOrEmpty
    }

    It 'pipes every kept Get-ADUser and Get-ADObject straight into Select-Object -Property *' {
        # [bool](Get-AD...) is an existence check and keeps nothing to read
        $problems = foreach ($fetch in (& $findCommands 'Get-ADUser', 'Get-ADObject')) {
            $pipeline = $fetch.Parent
            $elements = @($pipeline.PipelineElements)
            $next = $elements[[array]::IndexOf($elements, $fetch) + 1]
            $isPlain = $next -is [System.Management.Automation.Language.CommandAst] -and $next.GetCommandName() -eq 'Select-Object' -and $next.Extent.Text -match '^Select-Object\s+-Property\s+\*\s*$'
            $isExistence = $pipeline.Parent -is [System.Management.Automation.Language.ParenExpressionAst] -and $pipeline.Parent.Parent -is [System.Management.Automation.Language.ConvertExpressionAst] -and $pipeline.Parent.Parent.Type.TypeName.Name -eq 'bool'
            if (-not $isPlain -and -not $isExistence) { "$($fetch.GetCommandName()) line $($fetch.Extent.StartLineNumber)" }
        }
        @($problems) | Should -BeNullOrEmpty
    }
}

Describe 'Static: script <name>' -ForEach @($codeFiles | Where-Object { $_.extension -eq '.ps1' }) {
    BeforeAll {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
        $text = [IO.File]::ReadAllText($path)
    }

    It 'has a synopsis and a .PARAMETER for each parameter' {
        $help = $ast.GetHelpContent()
        $help.Synopsis | Should -Not -BeNullOrEmpty
        $parameters = @(if ($ast.ParamBlock) { $ast.ParamBlock.Parameters.Name.VariablePath.UserPath })
        @($parameters | Where-Object { -not $help.Parameters.ContainsKey($_.ToUpper()) }) | Should -BeNullOrEmpty
    }

    It 'carries no .VERSION or .GUID: the header is author and contact only' {
        # The toolkit version is in the manifests; a GUID comes back only if a script is published on its own
        $text | Should -Not -Match '(?m)^[ \t]*\.(VERSION|GUID)\b'
    }

    It 'its first statement is the dot-source guard: re-run, erase the parameter variables with -WhatIf:$false, return' {
        $guard = $ast.EndBlock.Statements[0]
        $guard.Clauses[0].Item1.Extent.Text | Should -Be "`$MyInvocation.InvocationName -eq '.'"
        $body = $guard.Clauses[0].Item2.Extent.Text
        $body | Should -Match ([regex]::Escape('& $MyInvocation.MyCommand.Path @PSBoundParameters'))
        $body | Should -Match ([regex]::Escape('Remove-Variable -Name @($MyInvocation.MyCommand.ScriptBlock.Ast.ParamBlock.Parameters.Name.VariablePath.UserPath) -ErrorAction Ignore -WhatIf:$false'))
        $body | Should -Match '(?m)^\s*return\s*$'
    }
}

Describe 'Static: across the toolkit' {
    BeforeAll {
        $scriptsFolder = Join-Path $repoRoot 'Scripts/ActiveDirectory'
        $readScript = { param($name) [IO.File]::ReadAllText((Join-Path $scriptsFolder "$name.ps1")) }
        $recordScripts = 'Update-ADEmployee', 'Convert-ADAccount', 'New-UserMailbox', 'Export-ADReport', 'Sync-ADGroups', 'Sync-ADPlacement'
    }

    It 'no script or AD.Core line picks its own colour (Write-Host or -ForegroundColor): every line goes through Write-Console' {
        # Filtered with Where-Object: Windows PowerShell 5.1 ignores -Include when -LiteralPath is used
        $files = @(Get-ChildItem -LiteralPath (Join-Path $repoRoot 'Scripts'), (Join-Path $repoRoot 'Modules/ITAT.ActiveDirectory.Core') -Recurse -File | Where-Object { '.ps1', '.psm1' -contains $_.Extension })
        $files | Should -Not -BeNullOrEmpty
        @($files | Where-Object { [IO.File]::ReadAllText($_.FullName) -match 'Write-Host|-ForegroundColor' } | ForEach-Object { $_.Name }) | Should -BeNullOrEmpty
    }

    It "each script reads its own runRecords path; Update finds the mailbox run's record by New-UserMailbox's" {
        @($recordScripts | Where-Object { (& $readScript $_) -notmatch [regex]::Escape(".runRecords.'$_'") }) | Should -BeNullOrEmpty
        & $readScript 'Update-ADEmployee' | Should -Match ([regex]::Escape("`$mailboxTemplate = [string](Get-ToolkitConfig -system 'Global' -configs 'toolkit')['toolkit'].runRecords.'New-UserMailbox'"))
    }

    It "every 'not found' catch reads CategoryInfo.Reason, which PowerShell 7's compatibility session keeps; the exception's type there is RemoteException" {
        $files = @(Get-ChildItem -LiteralPath (Join-Path $repoRoot 'Scripts'), (Join-Path $repoRoot 'Modules') -Recurse -File | Where-Object { '.ps1', '.psm1' -contains $_.Extension })
        @($files | Where-Object { [IO.File]::ReadAllText($_.FullName) -match "Exception\.GetType\(\)\.Name -ne 'ADIdentityNotFoundException'" } | ForEach-Object { $_.Name }) | Should -BeNullOrEmpty
        @($files | Where-Object { [IO.File]::ReadAllText($_.FullName) -match "CategoryInfo\.Reason -ne 'ADIdentityNotFoundException'" }).Count | Should -Be 4
    }

    It 'no script changes PSModulePath: each deployment loads its modules from its own folder' {
        @(Get-ChildItem -LiteralPath $scriptsFolder -Filter '*.ps1' -File | Where-Object { [IO.File]::ReadAllText($_.FullName) -match 'PSModulePath' } | ForEach-Object { $_.Name }) | Should -BeNullOrEmpty
    }

    It 'the retired helpers Get-Author and Get-ValidatedInput are gone from the modules' {
        $moduleFiles = @(Get-ChildItem -LiteralPath (Join-Path $repoRoot 'Modules') -Recurse -Filter '*.psm1' -File)
        $moduleFiles | Should -Not -BeNullOrEmpty
        @($moduleFiles | Where-Object { [IO.File]::ReadAllText($_.FullName) -match 'function\s+(Get-Author|Get-ValidatedInput)\b' }) | Should -BeNullOrEmpty
    }

    It "Update picks the mailbox run's record by the name of whoever ran it" {
        & $readScript 'Update-ADEmployee' | Should -Match ([regex]::Escape('$_.Name -like "*$env:USERNAME*"'))
    }

    It 'Update and Convert both go through Resolve-NewUserPlan; neither calls Resolve-NewUsername, Read-ValidatedPassword per account or Resolve-NewAccountFlags itself' {
        $convertText = & $readScript 'Convert-ADAccount'
        $updateText = & $readScript 'Update-ADEmployee'
        $convertText | Should -Match 'Resolve-NewUserPlan'
        $updateText | Should -Match 'Resolve-NewUserPlan'
        $convertText | Should -Not -Match 'Resolve-NewUsername|Resolve-NewAccountFlags|Read-ValidatedPassword'
        $updateText | Should -Not -Match 'Resolve-NewUsername|Resolve-NewAccountFlags'
        [regex]::Matches($updateText, 'Read-ValidatedPassword').Count | Should -Be 1 -Because 'only the whole-run batch password is asked outside the plan'
    }
}

Describe 'Static: manifest <name>' -ForEach $manifests {
    BeforeAll {
        $data = Import-PowerShellDataFile -LiteralPath $path
        $moduleAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path (Split-Path -Parent $path) $data.RootModule), [ref]$null, [ref]$null)
        $defined = @($moduleAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false).Name)
    }

    It 'exports only functions the module defines' {
        @($data.FunctionsToExport | Where-Object { $defined -notcontains $_ }) | Should -BeNullOrEmpty
    }

    It 'leaves exports to the manifest (no Export-ModuleMember)' {
        @($moduleAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Export-ModuleMember' }, $true)).Count | Should -Be 0
    }

    It 'carries the toolkit version' {
        $data.ModuleVersion | Should -Be $toolkitVersion
    }
}

Describe 'Static: docs' {
    It 'docs\Reference.md is what Tools\Build-Reference.ps1 builds from the code (run the tool after any help change)' {
        $built = Join-Path $TestDrive 'Reference.md'
        & (Join-Path $repoRoot 'Tools/Build-Reference.ps1') -root $repoRoot -outFile $built | Out-Null
        # Line endings aside: git may check the file out either way
        $current = [IO.File]::ReadAllText((Join-Path $repoRoot 'docs/Reference.md')) -replace '\r', ''
        $expected = [IO.File]::ReadAllText($built) -replace '\r', ''
        $current -ceq $expected | Should -BeTrue -Because 'docs\Reference.md is out of date: run .\Tools\Build-Reference.ps1'
    }
}

Describe 'Static: example configs (Tests\Data, the public copy''s Configurations\)' {
    BeforeAll {
        $exampleFolder = Join-Path $repoRoot 'Tests/Data/Configurations'
        $readExample = { param($name) Get-Content -LiteralPath (Join-Path $exampleFolder "ActiveDirectory/$name.json") -Raw -Encoding UTF8 | ConvertFrom-Json }
    }

    It 'every comment key is 150 characters or less; each file points to docs\Configuration.md for the detail' {
        $longComments = [System.Collections.ArrayList]::new()
        $findLong = {
            param($node, $path)
            if ($node -is [System.Management.Automation.PSCustomObject]) {
                foreach ($property in $node.PSObject.Properties) {
                    if ($property.Name -like '_*' -and $property.Value -is [string] -and $property.Value.Length -gt 150) { [void]$longComments.Add("$path.$($property.Name)") }
                    & $findLong $property.Value "$path.$($property.Name)"
                }
            } elseif ($node -is [System.Array]) {
                foreach ($item in $node) { & $findLong $item $path }
            }
        }
        foreach ($file in Get-ChildItem -LiteralPath $exampleFolder -Filter '*.json' -Recurse) {
            $json = Get-Content -LiteralPath $file.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
            & $findLong $json $file.Name
            $json.metadata.description | Should -BeLike '*Detail: docs\Configuration.md.' -Because $file.Name
        }
        @($longComments) | Should -BeNullOrEmpty
    }

    It 'two same-name managers are left to the operator (matchNearestManager false); rows match on displayName' {
        (& $readExample 'environment').matchNearestManager | Should -BeFalse
        (& $readExample 'accounts').input.matchKey | Should -Be 'displayName'
    }

    It 'Employee ID and the extension are number columns, as in the real attributes.json' {
        $attributes = (& $readExample 'attributes').attributes
        $attributes.employeeId.report.number | Should -BeTrue
        $attributes.extension.report.number | Should -BeTrue
    }
}

Describe 'Static: leftover work markers' {
    It 'no comment in Scripts, Modules, Tools or Tests holds a work marker (open work goes in the to-do doc, not the code)' {
        # Built in pieces so this file never matches itself. Case-sensitive whole words: 'todor' or 'atodo' don't match
        $markers = '(?<![\w])(' + ((('FIX' + 'THIS'), ('TO' + 'DO'), ('B' + 'UG'), ('FIX' + 'ME')) -join '|') + ')(?![\w])'
        $hits = foreach ($folder in 'Scripts', 'Modules', 'Tools', 'Tests') {
            $files = Get-ChildItem -LiteralPath (Join-Path $repoRoot $folder) -Recurse -File | Where-Object { '.ps1', '.psm1', '.psd1' -contains $_.Extension }
            foreach ($file in $files) {
                $tokens = $null
                [void][System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$null)
                foreach ($token in $tokens) {
                    if ($token.Kind -eq 'Comment' -and $token.Text -cmatch $markers) {
                        "$($file.FullName.Substring($repoRoot.Length + 1)) line $($token.Extent.StartLineNumber): $($Matches[1])"
                    }
                }
            }
        }
        @($hits) | Should -BeNullOrEmpty
    }
}

Describe 'Static: test labels' {
    It 'no Describe, Context or It label outside Tests\Config holds a doc ID, a retired check name, a version number or an NGX date tag' {
        # Tests\Config is in-house only and keeps its IDs. The lookahead spares "VS Code's F5 runs it", a key, not a finding
        $idPattern = '\b(P4-\d+|[DTR]-\d+|F\d+(?! runs)|Q\d+|test-\d[a-z]?|smoke-v3|\d+\.\d+\.\d+|NGX \d+-\d+)\b'
        $files = Get-ChildItem -LiteralPath (Join-Path $repoRoot 'Tests') -Recurse -File -Filter '*.ps1' | Where-Object { $_.FullName -notmatch '[\\/]Tests[\\/]Config[\\/]' }
        $hits = foreach ($file in $files) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$null, [ref]$null)
            $blocks = $ast.FindAll({ param($node) $node -is [System.Management.Automation.Language.CommandAst] -and 'Describe', 'Context', 'It' -contains $node.GetCommandName() }, $true)
            foreach ($block in $blocks) {
                $label = $block.CommandElements[1]
                if ($label -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $label.Value -match $idPattern) {
                    "$($file.FullName.Substring($repoRoot.Length + 1)) line $($label.Extent.StartLineNumber): $($Matches[1])"
                }
            }
        }
        @($hits) | Should -BeNullOrEmpty
    }
}

Describe 'Static: internal IDs' {
    It 'no shipped file holds an internal tracking ID (P4-, F, D-, R- or T- and a number)' {
        # What ships is what Build-PublicCopy copies: its settings list the in-house files, which may keep their IDs. The
        # public copy has no settings file and nothing in-house, so there every file is checked
        $idPattern = '\b(P4-\d+|F\d{2}|D-\d+|R-\d+|T-\d+)\b'
        $settingsPath = Join-Path $repoRoot 'Tools/Build-PublicCopy.json'
        $notShipped = @('.git', 'Dependencies', 'Logs', 'Data')
        if (Test-Path -LiteralPath $settingsPath) {
            $settings = [IO.File]::ReadAllText($settingsPath) | ConvertFrom-Json
            $notShipped += @($settings.exclude) + @($settings.empty)
        }
        $notShipped = @($notShipped | ForEach-Object { $_.Replace('\', '/').ToLowerInvariant() })
        $textExtensions = @('.ps1', '.psm1', '.psd1', '.json', '.md', '.txt', '.bat', '.gitignore', '')
        $hits = foreach ($file in Get-ChildItem -LiteralPath $repoRoot -Recurse -File -Force) {
            $relative = $file.FullName.Substring($repoRoot.Length + 1).Replace('\', '/')
            $relativeLower = $relative.ToLowerInvariant()
            if ($notShipped | Where-Object { $relativeLower -eq $_ -or $relativeLower.StartsWith("$_/") }) { continue }
            if ($textExtensions -notcontains $file.Extension.ToLowerInvariant()) { continue }
            $found = @([regex]::Matches([IO.File]::ReadAllText($file.FullName), $idPattern) | ForEach-Object { $_.Value } | Select-Object -Unique)
            if ($found) { '{0}: {1}' -f $relative, ($found -join ', ') }
        }
        @($hits) | Should -BeNullOrEmpty
    }
}

Describe 'Static: templates' {
    It 'no Excel template names an author or the folder it was saved from' {
        # Build-PublicCopy's flag scan reads text files only, so Office file properties are checked here
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $problems = foreach ($template in @(Get-ChildItem -LiteralPath (Join-Path $repoRoot 'Templates') -Recurse -Filter '*.xlsx')) {
            $archive = [IO.Compression.ZipFile]::OpenRead($template.FullName)
            try {
                # The author fields, and the save folder Excel keeps in the workbook (absPath)
                foreach ($check in @(@('docProps/core.xml', '<(dc:creator|cp:lastModifiedBy)>[^<]+<'), @('xl/workbook.xml', '<(x15ac:absPath)\b'))) {
                    $entry = $archive.GetEntry($check[0])
                    if (-not $entry) { continue }
                    $reader = New-Object IO.StreamReader($entry.Open())
                    $part = $reader.ReadToEnd()
                    $reader.Dispose()
                    if ($part -match $check[1]) { "$($template.Name): $($Matches[1])" }
                }
            } finally {
                $archive.Dispose()
            }
        }
        @($problems) | Should -BeNullOrEmpty
    }
}
