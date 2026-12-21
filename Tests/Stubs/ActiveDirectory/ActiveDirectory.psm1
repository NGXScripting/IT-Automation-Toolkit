<#
    Stand-in for the ActiveDirectory module, for the toolkit's tests. One stateful stub for every test.

    State lives in $global:stub (a hashtable), set by the test or loaded from a file by Invoke-ToolkitScript:
        objects     users, contacts, groups and OUs (New-StubADObject builds them); changed by the write commands
        fail        rules that make a call fail: @{ command = 'New-ADUser'; match = '*Down, Dan*'; error = 'ADServerDownException' }
                    (match is a wildcard on the call's log line, where a DN keeps its escaped commas: '*Down\, Dan*';
                    error is an exception type below, 'TimeoutException', or a message; 'Remote:{type}' throws it
                    as PowerShell 7's compatibility session does: a RemoteException, the type only in CategoryInfo.Reason)
        exitOn      @{ command = 'Add-ADGroupMember'; count = 2 } ends the process on that call (a killed run: finally never runs)
        policy      the domain password policy; domainController: the name Get-ADDomainController hands out
        attributes  extra attribute names -Properties accepts
        calls       one log line per write ('New-ADUser {DN} {sam}', 'Move-ADObject {DN} -> {target}' ...)
        reads       one log line per read ('Get-ADUser -Identity x', 'Get-ADObject -LDAPFilter (...)' ...)
        callsFile   when set, every log line is also appended there at once (Invoke-ToolkitScript reads it back)

    The stub fails the way AD fails (the review's section 8):
        -Identity, not found                  throws ADIdentityNotFoundException, whatever -ErrorAction says
        -Filter / -LDAPFilter, nothing found  returns nothing, no error
        a -SearchBase that doesn't exist      throws ADIdentityNotFoundException
        adding an existing member             throws; removing a non-member throws
        -Properties naming no attribute       throws ArgumentException
        a name taken in the target OU         New-ADUser, New-ADObject, Rename-ADObject and Move-ADObject throw
        a filter the stub can't read          throws, so a new query is never silently empty
    Errors go through ThrowTerminatingError, as a real cmdlet's do: a plain throw would be swallowed by -ErrorAction SilentlyContinue.
    Multi-valued attributes come back as a collection (as AD's do), and an empty one as $null.
    The schema (Get-ADObject under CN=Schema) has one entry per known attribute, with AD's syntax for the binary and
    time ones (thumbnailPhoto, pwdLastSet, whenCreated ...), so -includeAttributes' checks see what AD would show.
    An -Identity or member can be an object, a GUID (bare or AD's '<GUID=...>' form), a DN, or a username or group name.
    A group member handed over as an object logs as object:{name}, so a test can catch it (hand AD the ObjectGUID).
#>

class ADIdentityNotFoundException : System.Exception { ADIdentityNotFoundException([string]$message) : base($message) { } }
class ADServerDownException : System.Exception { ADServerDownException([string]$message) : base($message) { } }
class ADException : System.Exception { ADException([string]$message) : base($message) { } }
class ADPropertyValueCollection : System.Collections.CollectionBase { ADPropertyValueCollection([object[]]$items) { foreach ($item in $items) { [void]$this.InnerList.Add($item) } } }

$script:multiValued = @('memberOf', 'member', 'directReports', 'proxyAddresses', 'objectClassList')
# What -Properties accepts beyond $global:stub.attributes: AD's extended names and the LDAP attributes the toolkit reads
$script:knownAttributes = @(
    '*', 'accountExpirationDate', 'c', 'cn', 'co', 'comment', 'company', 'countryCode', 'department', 'description', 'directReports',
    'displayName', 'distinguishedName', 'division', 'employeeID', 'employeeNumber', 'employeeType', 'enabled', 'extensionAttribute1',
    'extensionAttribute2', 'extensionAttribute3', 'extensionAttribute4', 'extensionAttribute5', 'extensionAttribute6', 'extensionAttribute7',
    'extensionAttribute8', 'extensionAttribute9', 'extensionAttribute10', 'extensionAttribute11', 'extensionAttribute12', 'extensionAttribute13',
    'extensionAttribute14', 'extensionAttribute15', 'facsimileTelephoneNumber', 'givenName', 'homeDirectory', 'homeDrive', 'homePhone',
    'info', 'initials', 'ipPhone', 'l', 'accountExpires', 'pwdLastSet', 'lastLogonDate', 'lastLogonTimestamp', 'lockedOut', 'mail', 'mailNickname', 'manager', 'member', 'memberOf',
    'mobile', 'msExchHideFromAddressLists', 'name', 'objectClass', 'objectGUID', 'otherTelephone', 'pager', 'passwordExpired', 'passwordLastSet',
    'physicalDeliveryOfficeName', 'postalCode', 'postOfficeBox', 'proxyAddresses', 'sAMAccountName', 'sn', 'st', 'streetAddress', 'surname',
    'telephoneNumber', 'thumbnailPhoto', 'title', 'userPrincipalName', 'whenChanged', 'whenCreated', 'wWWHomePage'
)
# AD's schema syntax where it isn't text (2.5.5.12): binary, file time (a large integer), generalized time
$script:syntaxes = @{ thumbnailPhoto = '2.5.5.10'; pwdLastSet = '2.5.5.16'; accountExpires = '2.5.5.16'; lastLogonTimestamp = '2.5.5.16'; whenCreated = '2.5.5.11'; whenChanged = '2.5.5.11' }
# AD's extended user properties: Get-ADObject refuses them
$script:userOnly = @('enabled', 'lastLogonDate', 'passwordLastSet', 'passwordExpired', 'accountExpirationDate', 'lockedOut', 'surname')

<#
.SYNOPSIS
    Builds one stub AD object: a user, contact, group or OU.
.DESCRIPTION
    The DN is CN={name} (commas escaped) under the OU given, or OU={name} for an OU. A user gets its
    username and Enabled; every object gets an ObjectGUID. Any other attribute goes in -properties.
.PARAMETER class
    user, contact, group or organizationalUnit.
.PARAMETER name
    The object's name (its CN): 'Doe, John', 'HQ-DPT-IT', 'users'.
.PARAMETER ou
    The full DN of the container the object sits in.
.PARAMETER username
    sAMAccountName, for a user (and a group, which defaults to its name).
.PARAMETER properties
    Any other attributes: @{ title = 'Electrician'; manager = 'CN=Roe\, Ann,...' }.
.EXAMPLE
    New-StubADObject -class user -name 'Doe, John' -username 'jdoe1' -ou 'OU=HQ01,OU=users,OU=hq,OU=Example,DC=example,DC=test' -properties @{ title = 'Electrician' }
#>
function New-StubADObject {
    param(
        [Parameter(Mandatory)][ValidateSet('user', 'contact', 'group', 'organizationalUnit')][string]$class,
        [Parameter(Mandatory)][string]$name,
        [Parameter(Mandatory)][string]$ou,
        [string]$username,
        [hashtable]$properties = @{}
    )

    $rdn = if ($class -eq 'organizationalUnit') { 'OU' } else { 'CN' }
    $object = [ordered]@{
        ObjectClass       = $class
        Name              = $name
        DistinguishedName = "$rdn=$($name -replace ',', '\,'),$ou"
        ObjectGUID        = [guid]::NewGuid()
    }
    if ($class -in 'user', 'contact') { $object.DisplayName = $name }
    if ($class -eq 'user') {
        $object.SamAccountName = $username
        $object.Enabled = $true
        $object.memberOf = @()
    }
    if ($class -eq 'group') {
        $object.SamAccountName = $(if ($username) { $username } else { $name })
        $object.member = @()
    }
    foreach ($key in $properties.Keys) { $object[$key] = $properties[$key] }
    return [PSCustomObject]$object
}

#region [STATE AND FAILURES]

# Logs a call, then applies any fail or exitOn rule for it
function Register-StubCall {
    param($cmdlet, [string]$command, [string]$line, [switch]$read)

    $text = "$command $line".Trim()
    # Filtered, because @($null) is one element, not none
    if ($read) { $global:stub.reads = @($global:stub.reads | Where-Object { $_ }) + $text } else { $global:stub.calls = @($global:stub.calls | Where-Object { $_ }) + $text }
    if ($global:stub.callsFile) { Add-Content -LiteralPath $global:stub.callsFile -Value "$(if ($read) { 'R' } else { 'W' }) $text" -Encoding UTF8 }

    foreach ($rule in @($global:stub.exitOn | Where-Object { $_ -and $_.command -eq $command })) {
        $global:stub.exitCounts = $(if ($global:stub.exitCounts) { $global:stub.exitCounts } else { @{} })
        $global:stub.exitCounts[$command] = 1 + [int]$global:stub.exitCounts[$command]
        if ($global:stub.exitCounts[$command] -ge [int]$rule.count) { [Environment]::Exit(9) }
    }
    foreach ($rule in @($global:stub.fail | Where-Object { $_ -and $_.command -eq $command -and $text -like [string]$_.match })) {
        if ([string]$rule.error -like 'Remote:*') {
            $remote = [System.Management.Automation.ErrorRecord]::new([System.Management.Automation.RemoteException]::new('Directory object not found'), 'remote', 'NotSpecified', $null)
            $remote.CategoryInfo.Reason = ([string]$rule.error).Substring(7)
            $cmdlet.ThrowTerminatingError($remote)
        }
        $exception = switch ([string]$rule.error) {
            'ADServerDownException' { [ADServerDownException]::new('Unable to contact the server. This may be because this server does not exist, it is currently down, or it does not have the Active Directory Web Services running.') }
            'ADIdentityNotFoundException' { [ADIdentityNotFoundException]::new("Cannot find an object with identity: '$line'.") }
            'TimeoutException' { [System.TimeoutException]::new('The operation returned because the timeout limit was exceeded.') }
            default { [ADException]::new([string]$rule.error) }
        }
        Stop-StubCall $cmdlet $exception
    }
}

# Ends the calling stub command the way a real cmdlet does: not stopped by -ErrorAction SilentlyContinue
function Stop-StubCall {
    param($cmdlet, [System.Exception]$exception)
    $cmdlet.ThrowTerminatingError([System.Management.Automation.ErrorRecord]::new($exception, $exception.GetType().Name, 'NotSpecified', $null))
}

function Get-StubValue {
    param($object, [string]$name)
    $property = $object.PSObject.Properties[$name]
    if ($property) { return $property.Value }
    # AD's extended name for sn (New-UserMailbox asks for Surname)
    if ($name -eq 'surname') { return Get-StubValue $object 'sn' }
    if ($name -eq 'directReports') { return @($global:stub.objects | Where-Object { [string]$_.manager -eq $object.DistinguishedName } | ForEach-Object { $_.DistinguishedName }) }
    return $null
}

function Set-StubValue {
    param($object, [string]$name, $value)
    if ($object.PSObject.Properties[$name]) { $object.PSObject.Properties[$name].Value = $value } else { $object | Add-Member -NotePropertyName $name -NotePropertyValue $value }
}

# The object an -Identity names: an object (by ObjectGUID or DN), a GUID, a DN, or a username or group name
function Find-StubObject {
    param($cmdlet, $identity, [string[]]$classes)

    if ($null -ne $identity -and $identity.PSObject.Properties['ObjectGUID'] -and $identity.ObjectGUID) { $identity = $identity.ObjectGUID }
    elseif ($null -ne $identity -and $identity.PSObject.Properties['DistinguishedName']) { $identity = $identity.DistinguishedName }
    # AD's '<GUID=...>' form, as Set-ADGroup's member list takes it
    $text = [string]$identity -replace '^<GUID=(.+)>$', '$1'
    $guid = [guid]::Empty
    $isGuid = [guid]::TryParse($text, [ref]$guid)

    $hit = @($global:stub.objects | Where-Object {
            # A username or group name counts only for the commands that take one (Get-ADUser, Get-ADGroup, members); Get-ADObject takes a DN or GUID
            (-not $classes -or $classes -contains $_.ObjectClass) -and (
                ($isGuid -and $_.ObjectGUID -eq $guid) -or $_.DistinguishedName -eq $text -or
                ($classes -and $_.ObjectClass -in 'user', 'group' -and [string]$_.SamAccountName -eq $text) -or ($classes -and $_.ObjectClass -eq 'group' -and $_.Name -eq $text))
        })[0]
    if (-not $hit) { Stop-StubCall $cmdlet ([ADIdentityNotFoundException]::new("Cannot find an object with identity: '$text' under: '$(Get-StubDomain)'.")) }
    return $hit
}

function Get-StubDomain { if ($global:stub.domain) { $global:stub.domain } else { 'DC=example,DC=test' } }

# An OU exists when it is an object, or something sits under it
function Test-StubContainer {
    param([string]$dn)
    [bool]@($global:stub.objects | Where-Object { $_.DistinguishedName -eq $dn -or $_.DistinguishedName.EndsWith(",$dn", [StringComparison]::OrdinalIgnoreCase) })[0]
}

function Assert-StubProperties {
    param($cmdlet, [string[]]$properties, [switch]$objectQuery)
    $known = @($script:knownAttributes) + @($global:stub.attributes | Where-Object { $_ })
    foreach ($name in @($properties | Where-Object { $_ })) {
        if ($known -notcontains $name -or ($objectQuery -and $script:userOnly -contains $name)) {
            Stop-StubCall $cmdlet ([System.ArgumentException]::new("One or more properties are invalid.`r`nParameter name: $name"))
        }
    }
}

# A copy for the caller: requested attributes it lacks come back $null; multi-valued ones as a collection, or $null when empty
function ConvertTo-StubResult {
    param($object, [string[]]$properties)
    $copy = $object.PSObject.Copy()
    foreach ($name in @($properties | Where-Object { $_ -and $_ -ne '*' })) {
        if (-not $copy.PSObject.Properties[$name]) { $copy | Add-Member -NotePropertyName $name -NotePropertyValue (Get-StubValue $object $name) -Force }
    }
    foreach ($name in $script:multiValued) {
        $property = $copy.PSObject.Properties[$name]
        if (-not $property) { continue }
        $values = @($property.Value | Where-Object { $_ })
        # Assigned directly: $(...) around it would unroll the collection
        if ($values.Count) { $property.Value = [ADPropertyValueCollection]::new($values) } else { $property.Value = $null }
    }
    return $copy
}

# Objects at or under a search base; the base must exist
function Get-StubScope {
    param($cmdlet, [string]$searchBase, [string[]]$classes)
    if ($searchBase -and -not (Test-StubContainer $searchBase)) { Stop-StubCall $cmdlet ([ADIdentityNotFoundException]::new("Directory object not found: '$searchBase'")) }
    @($global:stub.objects | Where-Object {
            (-not $classes -or $classes -contains $_.ObjectClass) -and
            (-not $searchBase -or $_.DistinguishedName.EndsWith(",$searchBase", [StringComparison]::OrdinalIgnoreCase))
        })
}

# -Filter: '*', "attribute -eq 'value'" (with '' for a quote) and 'attribute -like "pattern"'
function Test-StubFilter {
    param($cmdlet, $object, [string]$filter)
    if ($filter.Trim() -eq '*') { return $true }
    if ($filter -notmatch "^\s*(\w+)\s+-(eq|like)\s+(['""])(.*)\3\s*$") { Stop-StubCall $cmdlet ([ADException]::new("The stub can't read the filter: $filter")) }
    $value = $Matches[4] -replace "''", "'"
    $operator = $Matches[2]
    $actual = @(Get-StubValue $object $Matches[1] | Where-Object { $null -ne $_ })
    if ($operator -eq 'eq') { return [bool]@($actual | Where-Object { [string]$_ -eq $value }).Count }
    return [bool]@($actual | Where-Object { [string]$_ -like $value }).Count
}

# -LDAPFilter: (&...), (|...), (!...) and (attribute=value) with * and the \28 \29 \2a \5c escapes
function Test-StubLdapFilter {
    param($cmdlet, $object, [string]$filter)
    $position = 0
    $result = Read-StubLdapTerm $cmdlet $object $filter ([ref]$position)
    if ($position -ne $filter.Length) { Stop-StubCall $cmdlet ([ADException]::new("The stub can't read the LDAP filter: $filter")) }
    return $result
}

function Read-StubLdapTerm {
    param($cmdlet, $object, [string]$filter, [ref]$position)
    if ($filter[$position.Value] -ne '(') { Stop-StubCall $cmdlet ([ADException]::new("The stub can't read the LDAP filter: $filter")) }
    $position.Value++
    $operator = $filter[$position.Value]
    if ('&', '|', '!' -contains [string]$operator) {
        $position.Value++
        $results = @(while ($filter[$position.Value] -eq '(') { Read-StubLdapTerm $cmdlet $object $filter $position })
        $position.Value++
        switch ([string]$operator) {
            '&' { return -not ($results -contains $false) }
            '|' { return $results -contains $true }
            '!' { return -not $results[0] }
        }
    }
    $end = $filter.IndexOf(')', $position.Value)
    $term = $filter.Substring($position.Value, $end - $position.Value)
    $position.Value = $end + 1
    $name, $value = $term -split '=', 2
    # A bare * is LDAP's wildcard; every escaped character (\2a is a real star) is literal
    $pattern = (($value -split '\*') | ForEach-Object { [WildcardPattern]::Escape(($_ -replace '\\28', '(' -replace '\\29', ')' -replace '\\2a', '*' -replace '\\5c', '\')) }) -join '*'
    $actual = switch ($name) {
        'objectClass' { @($object.ObjectClass) + @(if ($object.ObjectClass -eq 'user') { 'person', 'organizationalPerson', 'top' }) }
        'objectCategory' { @(if ($object.ObjectClass -in 'user', 'contact') { 'person' } else { $object.ObjectClass }) }
        default { @(Get-StubValue $object $name) }
    }
    return [bool]@($actual | Where-Object { $null -ne $_ -and [string]$_ -like $pattern }).Count
}

# Points every reference to an object at its new DN (AD keeps linked attributes in step)
function Update-StubReferences {
    param([string]$oldDN, [string]$newDN)
    foreach ($object in $global:stub.objects) {
        if ([string]$object.manager -eq $oldDN) { $object.manager = $newDN }
        foreach ($name in 'member', 'memberOf') {
            if ($object.PSObject.Properties[$name]) { $object.$name = @($object.$name | ForEach-Object { if ($_ -eq $oldDN) { $newDN } else { $_ } }) }
        }
    }
}

function Assert-StubNameFree {
    param($cmdlet, [string]$dn)
    if (@($global:stub.objects | Where-Object { $_.DistinguishedName -eq $dn }).Count) {
        Stop-StubCall $cmdlet ([ADException]::new('An attempt was made to add an object to the directory with a name that is already in use'))
    }
}

function Get-StubParent { param([string]$dn) ($dn -split '(?<!\\),', 2)[1] }

#endregion [STATE AND FAILURES]

#region [READS]

function Get-ADDomainController {
    [CmdletBinding()]
    param([switch]$Discover, [switch]$ForceDiscover, [string]$Server)
    Register-StubCall $PSCmdlet 'Get-ADDomainController' '' -read
    [PSCustomObject]@{ HostName = $(if ($global:stub.domainController) { $global:stub.domainController } else { '127.0.0.1' }) }
}

function Get-ADRootDSE {
    [CmdletBinding()]
    param([string]$Server)
    Register-StubCall $PSCmdlet 'Get-ADRootDSE' '' -read
    [PSCustomObject]@{ defaultNamingContext = (Get-StubDomain); schemaNamingContext = "CN=Schema,CN=Configuration,$(Get-StubDomain)" }
}

function Get-ADDefaultDomainPasswordPolicy {
    [CmdletBinding()]
    param([string]$Server)
    Register-StubCall $PSCmdlet 'Get-ADDefaultDomainPasswordPolicy' '' -read
    if ($global:stub.policy) { [PSCustomObject]$global:stub.policy } else { [PSCustomObject]@{ MinPasswordLength = 8; ComplexityEnabled = $true } }
}

function Get-ADUser {
    [CmdletBinding()]
    param($Identity, [string]$Filter, [string]$LDAPFilter, [string]$SearchBase, [string[]]$Properties, [string]$Server)
    Register-StubCall $PSCmdlet 'Get-ADUser' "$(if ($PSBoundParameters.ContainsKey('Identity')) { "-Identity $Identity" } elseif ($LDAPFilter) { "-LDAPFilter $LDAPFilter" } else { "-Filter $Filter" })" -read
    Assert-StubProperties $PSCmdlet $Properties
    if ($PSBoundParameters.ContainsKey('Identity')) { return ConvertTo-StubResult (Find-StubObject $PSCmdlet $Identity @('user')) $Properties }
    foreach ($object in (Get-StubScope $PSCmdlet $SearchBase @('user'))) {
        $match = if ($LDAPFilter) { Test-StubLdapFilter $PSCmdlet $object $LDAPFilter } else { Test-StubFilter $PSCmdlet $object $Filter }
        if ($match) { ConvertTo-StubResult $object $Properties }
    }
}

function Get-ADObject {
    [CmdletBinding()]
    param($Identity, [string]$Filter, [string]$LDAPFilter, [string]$SearchBase, [string[]]$Properties, [string]$Server)
    Register-StubCall $PSCmdlet 'Get-ADObject' "$(if ($PSBoundParameters.ContainsKey('Identity')) { "-Identity $Identity" } elseif ($LDAPFilter) { "-LDAPFilter $LDAPFilter" } else { "-Filter $Filter" })" -read
    # The schema: one entry per known attribute (multi-valued ones marked), for -includeAttributes' check
    if ($SearchBase -like 'CN=Schema,*') {
        return @(@($script:knownAttributes) + @($global:stub.attributes) | Where-Object { $_ -and $_ -ne '*' } | ForEach-Object {
                $syntax = if ($script:syntaxes.ContainsKey($_)) { $script:syntaxes[$_] } else { '2.5.5.12' }
                $entry = [PSCustomObject]@{ lDAPDisplayName = $_; isSingleValued = ($script:multiValued -notcontains $_); attributeSyntax = $syntax }
                if (Test-StubLdapFilter $PSCmdlet $entry $LDAPFilter) { $entry }
            })
    }
    Assert-StubProperties $PSCmdlet $Properties -objectQuery
    if ($PSBoundParameters.ContainsKey('Identity')) { return ConvertTo-StubResult (Find-StubObject $PSCmdlet $Identity) $Properties }
    foreach ($object in (Get-StubScope $PSCmdlet $SearchBase)) {
        $match = if ($LDAPFilter) { Test-StubLdapFilter $PSCmdlet $object $LDAPFilter } else { Test-StubFilter $PSCmdlet $object $Filter }
        if ($match) { ConvertTo-StubResult $object $Properties }
    }
}

function Get-ADGroup {
    [CmdletBinding()]
    param([ValidateNotNull()]$Identity, [string[]]$Properties, [string]$Server)
    Register-StubCall $PSCmdlet 'Get-ADGroup' "-Identity $Identity" -read
    Assert-StubProperties $PSCmdlet $Properties
    ConvertTo-StubResult (Find-StubObject $PSCmdlet $Identity @('group')) $Properties
}

function Get-ADOrganizationalUnit {
    [CmdletBinding()]
    param([ValidateNotNull()]$Identity, [string]$Server)
    Register-StubCall $PSCmdlet 'Get-ADOrganizationalUnit' "-Identity $Identity" -read
    $dn = [string]$Identity
    if (-not (Test-StubContainer $dn)) { Stop-StubCall $PSCmdlet ([ADIdentityNotFoundException]::new("Directory object not found: '$dn'")) }
    [PSCustomObject]@{ ObjectClass = 'organizationalUnit'; DistinguishedName = $dn; Name = (($dn -split '(?<!\\),')[0] -replace '^OU=') }
}

#endregion [READS]

#region [WRITES]

function Set-ADUser {
    [CmdletBinding(SupportsShouldProcess)]
    param([Parameter(Mandatory)]$Identity, [hashtable]$Replace, [string[]]$Clear, [string]$Server)
    $target = Find-StubObject $PSCmdlet $Identity @('user')
    Set-StubAttributes $PSCmdlet 'Set-ADUser' $target $Replace $Clear
}

function Set-ADObject {
    [CmdletBinding(SupportsShouldProcess)]
    param([Parameter(Mandatory)]$Identity, [hashtable]$Replace, [string[]]$Clear, [string]$Server)
    $target = Find-StubObject $PSCmdlet $Identity
    Set-StubAttributes $PSCmdlet 'Set-ADObject' $target $Replace $Clear
}

function Set-StubAttributes {
    param($cmdlet, [string]$command, $target, [hashtable]$replace, [string[]]$clear)
    $replaceNames = @(if ($replace) { @($replace.Keys) | Sort-Object })
    Assert-StubProperties $cmdlet (@($replaceNames) + @($clear))
    if (-not $cmdlet.ShouldProcess($target.DistinguishedName, $command)) { return }
    Register-StubCall $cmdlet $command "$($target.DistinguishedName) replace=$($replaceNames -join ',') clear=$((@($clear) | Sort-Object) -join ',')"
    foreach ($name in $replaceNames) { Set-StubValue $target $name $replace[$name] }
    foreach ($name in @($clear | Where-Object { $_ })) { Set-StubValue $target $name $null }
}

function Rename-ADObject {
    [CmdletBinding(SupportsShouldProcess)]
    param([Parameter(Mandatory)]$Identity, [Parameter(Mandatory)][string]$NewName, [string]$Server)
    $target = Find-StubObject $PSCmdlet $Identity
    $rdn = ($target.DistinguishedName -split '=', 2)[0]
    $newDN = "$rdn=$($NewName -replace ',', '\,'),$(Get-StubParent $target.DistinguishedName)"
    Assert-StubNameFree $PSCmdlet $newDN
    if (-not $PSCmdlet.ShouldProcess($target.DistinguishedName, 'Rename')) { return }
    Register-StubCall $PSCmdlet 'Rename-ADObject' "$($target.DistinguishedName) -> $NewName"
    $oldDN = $target.DistinguishedName
    $target.Name = $NewName
    $target.DistinguishedName = $newDN
    Update-StubReferences $oldDN $newDN
}

function Move-ADObject {
    [CmdletBinding(SupportsShouldProcess)]
    param([Parameter(Mandatory)]$Identity, [Parameter(Mandatory)][string]$TargetPath, [string]$Server)
    $target = Find-StubObject $PSCmdlet $Identity
    if (-not (Test-StubContainer $TargetPath)) { Stop-StubCall $PSCmdlet ([ADIdentityNotFoundException]::new("Directory object not found: '$TargetPath'")) }
    $newDN = "$(($target.DistinguishedName -split '(?<!\\),', 2)[0]),$TargetPath"
    Assert-StubNameFree $PSCmdlet $newDN
    if (-not $PSCmdlet.ShouldProcess($target.DistinguishedName, 'Move')) { return }
    Register-StubCall $PSCmdlet 'Move-ADObject' "$($target.DistinguishedName) -> $TargetPath"
    $oldDN = $target.DistinguishedName
    $target.DistinguishedName = $newDN
    Update-StubReferences $oldDN $newDN
}

function New-ADUser {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][string]$Name, [string]$Path, [string]$SamAccountName, [string]$UserPrincipalName, [securestring]$AccountPassword,
        [bool]$Enabled, [bool]$ChangePasswordAtLogon, [bool]$PasswordNeverExpires, [bool]$CannotChangePassword,
        [hashtable]$OtherAttributes, [switch]$PassThru, [string]$Server
    )
    New-StubCreated $PSCmdlet 'New-ADUser' "CN=$($Name -replace ',', '\,'),$Path $SamAccountName" 'user' $Name $Path $OtherAttributes @{
        SamAccountName = $SamAccountName; UserPrincipalName = $UserPrincipalName; Enabled = $Enabled; memberOf = @()
        ChangePasswordAtLogon = $ChangePasswordAtLogon; PasswordNeverExpires = $PasswordNeverExpires; CannotChangePassword = $CannotChangePassword
        # Kept in plain text for the tests to read back: the stub's only copy
        StubPassword = $(if ($AccountPassword) { [Net.NetworkCredential]::new('', $AccountPassword).Password })
    } $PassThru
}

function New-ADObject {
    [CmdletBinding(SupportsShouldProcess)]
    param([Parameter(Mandatory)][string]$Type, [Parameter(Mandatory)][string]$Name, [string]$Path, [hashtable]$OtherAttributes, [switch]$PassThru, [string]$Server)
    New-StubCreated $PSCmdlet 'New-ADObject' "CN=$($Name -replace ',', '\,'),$Path $Type" $Type.ToLower() $Name $Path $OtherAttributes @{} $PassThru
}

function New-StubCreated {
    param($cmdlet, [string]$command, [string]$line, [string]$class, [string]$name, [string]$path, [hashtable]$otherAttributes, [hashtable]$fixed, [bool]$passThru)
    if (-not (Test-StubContainer $path)) { Stop-StubCall $cmdlet ([ADIdentityNotFoundException]::new("Directory object not found: '$path'")) }
    Assert-StubNameFree $cmdlet "CN=$($name -replace ',', '\,'),$path"
    if ($otherAttributes) { Assert-StubProperties $cmdlet @($otherAttributes.Keys) }
    if (-not $cmdlet.ShouldProcess($name, 'Create')) { return }
    Register-StubCall $cmdlet $command $line
    $properties = @{}
    foreach ($key in $fixed.Keys) { $properties[$key] = $fixed[$key] }
    if ($otherAttributes) { foreach ($key in $otherAttributes.Keys) { $properties[$key] = $otherAttributes[$key] } }
    $created = New-StubADObject -class $class -name $name -ou $path -username ([string]$fixed.SamAccountName) -properties $properties
    $global:stub.objects = @($global:stub.objects | Where-Object { $_ }) + $created
    if ($passThru) { return ConvertTo-StubResult $created @() }
}

function Remove-ADObject {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
    param([Parameter(Mandatory)]$Identity, [switch]$Recursive, [string]$Server)
    $target = Find-StubObject $PSCmdlet $Identity
    if (-not $PSCmdlet.ShouldProcess($target.DistinguishedName, 'Remove')) { return }
    Register-StubCall $PSCmdlet 'Remove-ADObject' $target.DistinguishedName
    $global:stub.objects = @($global:stub.objects | Where-Object { $_ -ne $target })
    foreach ($object in $global:stub.objects) {
        foreach ($name in 'member', 'memberOf') { if ($object.PSObject.Properties[$name]) { $object.$name = @($object.$name | Where-Object { $_ -ne $target.DistinguishedName }) } }
    }
}

function Add-ADGroupMember {
    [CmdletBinding(SupportsShouldProcess)]
    param([Parameter(Mandatory)]$Identity, [Parameter(Mandatory)]$Members, [string]$Server)
    $group = Find-StubObject $PSCmdlet $Identity @('group')
    Set-StubMembers $PSCmdlet 'Add-ADGroupMember' $group @($Members) @()
}

function Remove-ADGroupMember {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
    param([Parameter(Mandatory)]$Identity, [Parameter(Mandatory)]$Members, [string]$Server)
    $group = Find-StubObject $PSCmdlet $Identity @('group')
    Set-StubMembers $PSCmdlet 'Remove-ADGroupMember' $group @() @($Members)
}

function Set-ADGroup {
    [CmdletBinding(SupportsShouldProcess)]
    param([Parameter(Mandatory)]$Identity, [hashtable]$Add, [hashtable]$Remove, [string]$Server)
    $group = Find-StubObject $PSCmdlet $Identity @('group')
    Set-StubMembers $PSCmdlet 'Set-ADGroup' $group @(if ($Add) { $Add.member }) @(if ($Remove) { $Remove.member })
}

# Adds and removes group members, keeping each member's memberOf in step. An existing member added, or a
# non-member removed, throws
function Set-StubMembers {
    param($cmdlet, [string]$command, $group, [object[]]$add, [object[]]$remove)
    $toAdd = @($add | Where-Object { $null -ne $_ } | ForEach-Object { Find-StubObject $cmdlet $_ @('user', 'group', 'contact') })
    $toRemove = @($remove | Where-Object { $null -ne $_ } | ForEach-Object { Find-StubObject $cmdlet $_ @('user', 'group', 'contact') })
    # A member handed over as an object (not a GUID, DN or name) logs as object:{name}, so a test can catch it
    $label = { param($raw, $o) $(if ($raw -isnot [guid] -and $raw -isnot [string]) { 'object:' }) + $(if ($o.SamAccountName) { $o.SamAccountName } else { $o.Name }) }
    $addLabels = @(for ($i = 0; $i -lt $toAdd.Count; $i++) { & $label @($add | Where-Object { $null -ne $_ })[$i] $toAdd[$i] })
    $removeLabels = @(for ($i = 0; $i -lt $toRemove.Count; $i++) { & $label @($remove | Where-Object { $null -ne $_ })[$i] $toRemove[$i] })
    $line = $group.Name + $(if ($toAdd) { " add=$($addLabels -join ',')" }) + $(if ($toRemove) { " remove=$($removeLabels -join ',')" })
    foreach ($member in $toAdd) { if (@($group.member) -contains $member.DistinguishedName) { Stop-StubCall $cmdlet ([ADException]::new('The specified account name is already a member of the group')) } }
    foreach ($member in $toRemove) { if (@($group.member) -notcontains $member.DistinguishedName) { Stop-StubCall $cmdlet ([ADException]::new('The specified account name is not a member of the group')) } }
    if (-not $cmdlet.ShouldProcess($group.Name, $command)) { return }
    Register-StubCall $cmdlet $command $line
    foreach ($member in $toAdd) {
        $group.member = @($group.member | Where-Object { $_ }) + $member.DistinguishedName
        Set-StubValue $member 'memberOf' (@($member.memberOf | Where-Object { $_ }) + $group.DistinguishedName)
    }
    foreach ($member in $toRemove) {
        $group.member = @($group.member | Where-Object { $_ -and $_ -ne $member.DistinguishedName })
        Set-StubValue $member 'memberOf' @($member.memberOf | Where-Object { $_ -and $_ -ne $group.DistinguishedName })
    }
}

#endregion [WRITES]

if (-not $global:stub) { $global:stub = @{ objects = @() } }
