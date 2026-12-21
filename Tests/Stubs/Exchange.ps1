<#
    Stand-in for an Exchange server's remote session, for the toolkit's tests.

    Invoke-ToolkitScript dot-sources this into every child run, so no test can reach a real server:
    New-PSSession, Remove-PSSession and Import-PSSession become global functions, and the import hands back a
    module holding the five Exchange commands New-UserMailbox uses (Get-Recipient, Get-Mailbox, Enable-Mailbox,
    Set-Mailbox, Disable-Mailbox).

    State lives in $global:stub.exchange (a hashtable), set by the test:
        recipients  existing recipients by identity (a DN): @{ RecipientType; PrimarySmtpAddress; Database; EmailAddresses }
        taken       addresses someone already holds: 'j.doe@example.test', 'X400:C=US;...'
        missing     a command the import leaves out, as Exchange does for an account without the RBAC role
        clash       the import throws PowerShell's variable-clash error and leaves a global $to behind
        fail        rules that make a call throw: @{ command = 'Set-Mailbox'; match = '*addresses=*'; error = 'a message' }
                    (match is a wildcard on the call's log line)
        exitOn      @{ command = 'Set-Mailbox'; count = 2 } ends the process on that call (a killed run: finally never runs)
    Calls go in the AD stub's log ($global:stub.calls and reads, and callsFile), so a run's calls come back in order:
        Enable-Mailbox {DN} database={database}
        Set-Mailbox {DN} policy={True|False}   |   addresses={smtp}|{x400}   |   add={x400}
        Disable-Mailbox {DN}
        Get-Recipient -Identity {identity}   |   -Filter {filter}      (reads)
        Get-Mailbox {DN}                                                (read)

    The behaviour covers what the tests need and no more. Where it is simpler than real Exchange:
        Enable-Mailbox doesn't make the account a recipient: a later Get-Recipient for it still finds nothing
        Get-Mailbox hands back the primary SMTP the last Set-Mailbox wrote and the database Enable-Mailbox was given
        Get-Recipient with an identity nobody holds returns nothing; real Exchange writes a non-terminating error
        A failing call throws its message as text, not Exchange's own error type
#>

# Logs a call, then applies any fail or exitOn rule for it
function global:Register-ExchangeCall {
    param([string]$command, [string]$line, [switch]$read)

    $text = "$command $line".Trim()
    # Filtered, because @($null) is one element, not none
    if ($read) { $global:stub.reads = @($global:stub.reads | Where-Object { $_ }) + $text } else { $global:stub.calls = @($global:stub.calls | Where-Object { $_ }) + $text }
    if ($global:stub.callsFile) { Add-Content -LiteralPath $global:stub.callsFile -Value "$(if ($read) { 'R' } else { 'W' }) $text" -Encoding UTF8 }

    $exchange = $global:stub.exchange
    if (-not $exchange) { return }
    foreach ($rule in @($exchange.exitOn | Where-Object { $_ -and $_.command -eq $command })) {
        $global:stub.exitCounts = $(if ($global:stub.exitCounts) { $global:stub.exitCounts } else { @{} })
        $global:stub.exitCounts[$command] = 1 + [int]$global:stub.exitCounts[$command]
        if ($global:stub.exitCounts[$command] -ge [int]$rule.count) { [Environment]::Exit(9) }
    }
    foreach ($rule in @($exchange.fail | Where-Object { $_ -and $_.command -eq $command -and $text -like [string]$_.match })) {
        throw [string]$rule.error
    }
}

function global:New-PSSession { param($ConfigurationName, $ConnectionUri, $Authentication) 'stub-exchange-session' }
function global:Remove-PSSession { param($Session) }

function global:Import-PSSession {
    param($Session, $CommandName, [switch]$DisableNameChecking, [switch]$AllowClobber)

    # A test with no Exchange state still gets an empty server
    if (-not $global:stub.exchange) { $global:stub.exchange = @{} }
    if ($global:stub.exchange.clash) {
        # What a leftover variable with a validation rule does to the import
        $global:to = ''
        throw [System.Management.Automation.ValidationMetadataException]::new('The attribute cannot be added because variable to with value  would no longer be valid.')
    }

    # Defined with Set-Item, as implicit remoting defines its proxies: a session-wide -WhatIf skips every one of
    # them unless the script turns it off around the import
    New-Module -Name 'StubExchange' -ScriptBlock {
        Set-Item function:script:Get-Recipient -Value {
            param($Identity, $Filter, $DomainController)
            $exchange = $global:stub.exchange
            if ($Filter) {
                Register-ExchangeCall 'Get-Recipient' "-Filter $Filter" -read
                # "EmailAddresses -eq 'address'", with '' for a quote
                $address = ($Filter -replace "^EmailAddresses -eq '(.*)'$", '$1') -replace "''", "'"
                if (@($exchange.taken) -contains $address) { return [PSCustomObject]@{ Name = 'someone' } }
                return
            }
            Register-ExchangeCall 'Get-Recipient' "-Identity $Identity" -read
            if ($exchange.recipients -and $exchange.recipients.ContainsKey([string]$Identity)) { return [PSCustomObject]$exchange.recipients[[string]$Identity] }
            if (@($exchange.taken) -contains $Identity) { return [PSCustomObject]@{ Name = 'someone' } }
        }

        Set-Item function:script:Get-Mailbox -Value {
            param($Identity, $DomainController)
            Register-ExchangeCall 'Get-Mailbox' "$Identity" -read
            [PSCustomObject]@{ PrimarySmtpAddress = $global:stub.exchange.lastSmtp; Database = $global:stub.exchange.lastDatabase; EmailAddresses = @() }
        }

        Set-Item function:script:Enable-Mailbox -Value {
            param($Identity, $Database, $DomainController)
            Register-ExchangeCall 'Enable-Mailbox' "$Identity database=$Database"
            $global:stub.exchange.lastDatabase = $Database
        }

        Set-Item function:script:Disable-Mailbox -Value {
            param($Identity, [switch]$Confirm, $DomainController)
            Register-ExchangeCall 'Disable-Mailbox' "$Identity"
        }

        Set-Item function:script:Set-Mailbox -Value {
            param($Identity, $EmailAddressPolicyEnabled, $EmailAddresses, $DomainController)
            if ($null -ne $EmailAddressPolicyEnabled) { Register-ExchangeCall 'Set-Mailbox' "$Identity policy=$EmailAddressPolicyEnabled"; return }
            if ($EmailAddresses -is [hashtable]) { Register-ExchangeCall 'Set-Mailbox' "$Identity add=$($EmailAddresses.Add)"; return }
            Register-ExchangeCall 'Set-Mailbox' "$Identity addresses=$(@($EmailAddresses) -join '|')"
            $global:stub.exchange.lastSmtp = [string]@($EmailAddresses)[0] -replace '^SMTP:', ''
        }

        # A command the account's RBAC roles don't allow: Import-PSSession leaves it out without a word
        foreach ($missing in @($global:stub.exchange.missing | Where-Object { $_ })) { Remove-Item "function:$missing" }
    } | Import-Module -Global -PassThru
}
