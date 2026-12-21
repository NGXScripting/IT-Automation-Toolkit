# Get-AttributeMap (ITAT.ActiveDirectory.Core): attributes.json, the one attribute map
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
    Import-Module (Join-Path $sandbox 'Modules/ITAT.Global.Core') -Force
    Import-Module (Join-Path $sandbox 'Modules/ITAT.ActiveDirectory.Core') -Force
    $attributesFile = Join-Path $sandbox 'Configurations/ActiveDirectory/attributes.json'
    $attributesText = Get-Content -LiteralPath $attributesFile -Raw -Encoding UTF8
    # The map from attributes.json as edited by $change; the file is put back after
    $getMap = {
        param([scriptblock]$change)
        $edited = $attributesText | ConvertFrom-Json
        if ($change) { & $change $edited }
        $edited | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $attributesFile -Encoding UTF8
        try { Get-AttributeMap -config (Get-ToolkitConfig -system 'ActiveDirectory' -configs 'attributes') } finally { Set-Content -LiteralPath $attributesFile -Encoding UTF8 -Value $attributesText -NoNewline }
    }
    $getError = { param([scriptblock]$change) try { & $getMap $change | Out-Null; '' } catch { $_.Exception.Message } }
    $map = & $getMap
}

Describe 'Get-AttributeMap' {
    It 'loads every entry, keys ignore case, each with its report column worked out' {
        $map.entries.Count | Should -Be 45
        $map.entries['EMPLOYEE'].attribute | Should -Be 'displayName'
        $map.entries['extension'].header | Should -Be 'Extension'
        $map.entries['extension'].report.header | Should -Be 'Internal Extension'
        $map.entries['companyCode'].report.source | Should -Be 'calc:companyCode'
        $map.entries['company'].report.source | Should -Be 'company'
        $map.entries['hired'].report.isDate | Should -BeTrue
        $map.entries['employeeId'].report.isNumber | Should -BeTrue
        $map.entries['employee'].report.isNumber | Should -BeFalse
        @($map.entries['inOrgChart'].report.conditionalFormat) | Should -HaveCount 2
    }

    It 'update.when match is read for matching only: Object GUID loads with it, and is a report column too' {
        $map.entries['objectGuid'].update.when | Should -Be 'match'
        $map.entries['objectGuid'].header | Should -Be 'Object GUID'
        $map.entries['objectGuid'].report.source | Should -Be 'objectGUID'
    }

    It 'a broken attributes.json stops with every problem listed at once' {
        $brokenError = & $getError {
            param($f)
            $f.attributes.jobTitle.update.when = 'sometimes'
            $f.attributes.hired.update.dateFormat = ''
            $f.attributes.shiftGrade.update.normalize = 'title'
            $f.attributes.manager.update.lookup = 'boss'
            $f.attributes.inOrgChart.report.conditionalFormat = 'redGreen'
            $f.attributes.ouPath.report.calc = 'ouTree'
            $f.attributes.department.update.aliases = @('Job Title')
            $f.attributes.employee.update.required = $false
            $f.attributes.extension.report | Add-Member -NotePropertyName number -NotePropertyValue 'yes' -Force
            $f.attributes.hired.report | Add-Member -NotePropertyName number -NotePropertyValue $true
        }
        $brokenError | Should -Match "jobTitle' update.when is 'sometimes'"
        $brokenError | Should -Match "hired' normalizes a date but has no update.dateFormat"
        $brokenError | Should -Match "normalize 'title' is unknown"
        $brokenError | Should -Match "lookup 'boss' is unknown"
        $brokenError | Should -Match "'redGreen', which conditionalFormats doesn't define"
        $brokenError | Should -Match "unknown report calc 'ouTree'"
        $brokenError | Should -Match "both use the sheet name 'Job Title'"
        $brokenError | Should -Match 'Exactly one entry must have update.required'
        $brokenError | Should -Match "extension' report.number is 'yes'; use true or false"
        $brokenError | Should -Match "hired' report has both number and dateFormat"
    }

    It 'refuses two entries updating one attribute, an update to the stamped attribute, and an alias that is another entry''s attribute' {
        $clashError = & $getError {
            param($f)
            $f.attributes.webPage.attribute = 'postalCode'
            $f.attributes.lastChange | Add-Member -NotePropertyName update -NotePropertyValue ([PSCustomObject]@{ when = 'includeAttributes' })
            $f.attributes.city.update | Add-Member -NotePropertyName aliases -NotePropertyValue @('ipPhone')
            $f.attributes.state.update.when = 'later'
        }
        $clashError | Should -Match "both update 'postalCode'"
        $clashError | Should -Match "updates 'comment', which 'lastChange' stamps"
        $clashError | Should -Match "sheet name 'ipPhone', which is the attribute 'extension' updates"
        $clashError | Should -Match 'use always, create, includeAttributes or match'
    }

    It 'refuses a Description entry that updates description beside the jobTitle lookup' {
        $doubleError = & $getError { param($f) $f.attributes.description | Add-Member -NotePropertyName update -NotePropertyValue ([PSCustomObject]@{ when = 'always' }) }
        $doubleError | Should -Match "'description' updates 'description', which 'jobTitle' \(lookup jobTitle\) writes"
    }

    It 'one stamp template; each action has its word, and the conversions name the direction' {
        $today = Get-Date -Format 'MM\/dd\/yyyy'
        $map.stamps['update'].comment | Should -Match '^Scripted Modification - Update by .* on \d\d/\d\d/\d{4}$'
        $map.stamps['create'].comment | Should -Match ' - Creation by '
        $map.stamps['toUser'].comment | Should -Be "Scripted Modification - Converted to User by $env:USERNAME on $today"
        $map.stamps['toContact'].comment | Should -Be "Scripted Modification - Converted to Contact by $env:USERNAME on $today"
    }

    It 'summary must be true or false; an entry without it is shown' {
        & $getError { param($f) $f.attributes.street.summary = 'no' } | Should -Match "'street' summary is 'no'; use true or false"
        $map.entries['jobTitle'].summary | Should -BeTrue
    }

    It 'an action left out of the stamp writes no stamp for it' {
        $noUserStamp = & $getMap { param($f) $f.attributes.lastChange.stamp.actions.PSObject.Properties.Remove('toUser') }
        $noUserStamp.stamps.ContainsKey('toUser') | Should -BeFalse
        $noUserStamp.stamps.ContainsKey('toContact') | Should -BeTrue
    }

    It 'one new entry (like Employee ID) is read from the sheet by its alias, normalized, written, carried and reportable' {
        $badgeMap = & $getMap {
            param($f)
            $f.attributes | Add-Member -NotePropertyName badge -NotePropertyValue ([PSCustomObject]@{
                    attribute = 'extensionAttribute7'; header = 'Badge'
                    update    = [PSCustomObject]@{ when = 'always'; normalize = @('lower'); aliases = @('Badge No') }
                    convert   = [PSCustomObject]@{ carry = $true }
                    report    = [PSCustomObject]@{ align = 'center' }
                })
        }
        . (Get-ScriptFunction -path (Join-Path $sandbox 'Scripts/ActiveDirectory/Update-ADEmployee.ps1') -name 'Import-EmployeeSheet', 'Get-UpdateProperties')
        $sheet = Join-Path $TestDrive 'badge.csv'
        Set-Content -LiteralPath $sheet -Encoding UTF8 -Value "Employee,Badge No`n`"Doe, John`",AB-12"
        $row = @(Import-EmployeeSheet -path $sheet -attributeMap $badgeMap 6>$null)[0]
        $row.Badge | Should -Be 'ab-12'
        (Get-UpdateProperties -employee $row -attributeMap $badgeMap -companies @{ codeToName = @{}; nameToCode = @{} })['extensionAttribute7'] | Should -Be 'ab-12'
        $badgeMap.entries['badge'].carry | Should -BeTrue
        $badgeMap.entries['badge'].report.source | Should -Be 'extensionAttribute7'
        $badgeMap.entries['badge'].report.align | Should -Be 'center'
    }
}
