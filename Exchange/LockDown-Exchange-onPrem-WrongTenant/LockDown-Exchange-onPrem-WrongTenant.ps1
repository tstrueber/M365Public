<#
  Test phase:  .\LockDown-Exchange-onPrem-WrongTenant.ps1 -TestMode -TestRecipient "testuser@contoso.com"
               -> rule only applies to mail sent to $TestRecipient
  Audit mode:  .\LockDown-Exchange-onPrem-WrongTenant.ps1 -AuditMode
               -> rule applies to all recipients, but does NOT reject:
                  every matching message is delivered and an incident report is sent
  Go live:     .\LockDown-Exchange-onPrem-WrongTenant.ps1
               -> recipient scope is removed, rule applies to all recipients and rejects

  On an Edge Transport server the script detects the role and uses only
  Edge-supported parameters (SMTP reject + event log, no incident report).
  In audit mode on Edge, matching messages are only logged to the Application event log.

  Switching between audit mode and reject mode recreates the rule (same priority and state),
  because an existing action cannot reliably be removed with Set-TransportRule.

  Script has to be run in the Exchange Management Shell or with the Exchange module loaded.
#>
[CmdletBinding(DefaultParameterSetName = "Production")]
param(
    # Limit the rule to a single test recipient
    [Parameter(ParameterSetName = "Test", Mandatory)]
    [switch]$TestMode,

    # Recipient the rule is scoped to while -TestMode is set
    [Parameter(ParameterSetName = "Test")]
    [string]$TestRecipient = "testuser@contoso.com",

    # Do not reject - apply to all recipients and only generate incident reports
    [Parameter(ParameterSetName = "Audit", Mandatory)]
    [switch]$AuditMode
)

$RuleName   = "Controlling Hybrid Mail Flow"
$RejectText = "You are not allowed to send email directly, use MX"

# Allowed relay / 3rd Party Email Security Gateway Addresses (add more here)
# Leave empty  -> $AllowedIPs = @()  <- if you have no gateway: then only mail
# from your own organization (X-OriginatorOrg) is exempt from the rule.
$AllowedIPs = @(
    "192.168.1.1"
    "192.168.1.2"
)

# Mailbox that receives an incident report for every matching message
$IncidentMailbox = "incidents@contoso.com"

# Everything an incident report can contain, plus the original message as attachment.
# (Override, FalsePositive, DataClassifications and IdMatch are only filled
#  for DLP matches - they stay empty here but do no harm.)
$IncidentReportContent = @(
    "Sender"
    "Recipients"
    "Subject"
    "CC"
    "BCC"
    "Severity"
    "Override"
    "RuleDetections"
    "FalsePositive"
    "DataClassifications"
    "IdMatch"
    "AttachOriginalMail"
)

# Transcript log in the script folder (falls back to the current folder if run as a selection)
$LogFolder = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$LogName   = if ($PSCommandPath) { [IO.Path]::GetFileNameWithoutExtension($PSCommandPath) } else { "LockDown-Exchange-onPrem-WrongTenant" }
$LogFile   = Join-Path $LogFolder ("{0}_{1:yyyy-MM-dd_HHmmss}.log" -f $LogName, (Get-Date))
Start-Transcript -Path $LogFile | Out-Null
Write-Host "Transcript: $LogFile"
$RunMode = if ($AuditMode) { "Audit" } elseif ($TestMode) { "Test" } else { "Production" }
Write-Host "Server: $env:COMPUTERNAME | User: $env:USERDOMAIN\$env:USERNAME | Mode: $RunMode$(if ($TestMode) { " | TestRecipient: $TestRecipient" })"

try {
    # All accepted domains (includes *.onmicrosoft.com and *.mail.onmicrosoft.com in EXO)
    $AllowedDomains = @(Get-AcceptedDomain | ForEach-Object { $_.DomainName.ToString() }) |
        Sort-Object -Unique

    # Escape the dots and make sure 192.168.1.1 does not also match 192.168.1.10
    $IPPatterns = @($AllowedIPs | Where-Object { $_ -and $_.Trim() } | ForEach-Object {
        [regex]::Escape($_.Trim()) + '([^0-9]|$)'
    })

    # Review
    "Domains:";  $AllowedDomains
    "Patterns:"; if ($IPPatterns.Count) { $IPPatterns } else { "(none - no IP exception)" }

    # Detect an Edge Transport server - only a subset of rule parameters is supported there
    $IsEdge = Test-Path "HKLM:\SOFTWARE\Microsoft\ExchangeServer\v15\EdgeTransportRole"
    if (-not $IsEdge -and (Get-Command Get-ExchangeServer -ErrorAction SilentlyContinue)) {
        $IsEdge = [bool](Get-ExchangeServer -Identity $env:COMPUTERNAME -ErrorAction SilentlyContinue).IsEdgeServer
    }

    # Rule parameters supported on both Mailbox and Edge servers
    $RuleParams = @{
        FromScope                           = "NotInOrganization"
        ExceptIfHeaderContainsMessageHeader = "X-OriginatorOrg"
        ExceptIfHeaderContainsWords         = $AllowedDomains
    }

    if ($IsEdge) {
        Write-Host "Edge Transport server detected - using Edge-supported parameters only" -ForegroundColor Cyan
        Write-Warning "Incident reports and audit severity are not available on Edge. Matching messages are logged to the Application event log instead."

        if ($AuditMode) {
            # Audit on Edge: no reject, only an event log entry
            $RuleParams.LogEventText = "AUDIT: Rule '$RuleName' matched a message that did not arrive through the MX/gateway (not rejected)"
        }
        else {
            # Edge rejects in the SMTP session instead of sending an NDR
            $RuleParams.SmtpRejectMessageRejectStatusCode = "550"
            $RuleParams.SmtpRejectMessageRejectText       = "5.7.1 $RejectText"
            $RuleParams.LogEventText                      = "Rule '$RuleName' rejected a message that did not arrive through the MX/gateway"
        }

        # Recipient condition used for test mode (SentTo is not available on Edge)
        $TestScopeParam = "AnyOfRecipientAddressContainsWords"
    }
    else {
        $RuleParams.SetAuditSeverity      = "High"
        $RuleParams.GenerateIncidentReport = $IncidentMailbox
        $RuleParams.IncidentReportContent  = $IncidentReportContent

        if (-not $AuditMode) {
            $RuleParams.RejectMessageReasonText         = $RejectText
            $RuleParams.RejectMessageEnhancedStatusCode = "5.7.1"
        }

        $TestScopeParam = "SentTo"
    }

    $ExistingRule = Get-TransportRule -Identity $RuleName -ErrorAction SilentlyContinue

    # Switching between audit (no reject) and reject: recreate the rule with the same priority and state
    if ($ExistingRule) {
        $ExistingRejects = [bool]($ExistingRule.RejectMessageReasonText -or $ExistingRule.RejectMessageEnhancedStatusCode -or
                                  $ExistingRule.SmtpRejectMessageRejectStatusCode -or $ExistingRule.SmtpRejectMessageRejectText)
        if ($ExistingRejects -eq [bool]$AuditMode) {
            $Direction = if ($AuditMode) { "reject -> audit" } else { "audit -> reject" }
            Write-Host "Action changes ($Direction) - recreating rule '$RuleName' (priority $($ExistingRule.Priority), state $($ExistingRule.State))" -ForegroundColor Magenta
            $RuleParams.Priority = $ExistingRule.Priority
            $RuleParams.Enabled  = ($ExistingRule.State -eq "Enabled")
            Remove-TransportRule -Identity $RuleName -Confirm:$false -ErrorAction Stop
            $ExistingRule = $null
        }
    }

    # Gateway IP exception: add it if IPs are configured, otherwise clear it on an existing rule
    if ($IPPatterns.Count) {
        $RuleParams.ExceptIfHeaderMatchesMessageHeader = "Received"
        $RuleParams.ExceptIfHeaderMatchesPatterns      = $IPPatterns
    }
    elseif ($ExistingRule -and $ExistingRule.ExceptIfHeaderMatchesMessageHeader) {
        Write-Host "No allowed IPs configured - removing IP exception from existing rule" -ForegroundColor Magenta
        $RuleParams.ExceptIfHeaderMatchesMessageHeader = $null
        $RuleParams.ExceptIfHeaderMatchesPatterns      = $null
    }

    # Test phase: scope to one recipient. Audit / go live: clear the scope on an existing rule.
    if ($TestMode) {
        Write-Host "TEST MODE - rule only applies to mail sent to $TestRecipient" -ForegroundColor Cyan
        $RuleParams[$TestScopeParam] = $TestRecipient
    }
    else {
        if ($AuditMode) {
            Write-Host "AUDIT MODE - rule applies to all recipients, messages are NOT rejected, only reported" -ForegroundColor Cyan
        }
        if ($ExistingRule -and $ExistingRule.$TestScopeParam) {
            Write-Host "Removing test scope ($($ExistingRule.$TestScopeParam -join ', '))" -ForegroundColor Magenta
            $RuleParams[$TestScopeParam] = $null
        }
    }

    # Create or update
    if ($ExistingRule) {
        Write-Host "Rule '$RuleName' exists - updating..." -ForegroundColor Yellow
        Set-TransportRule -Identity $RuleName @RuleParams -ErrorAction Stop
    }
    else {
        Write-Host "Rule '$RuleName' not found - creating..." -ForegroundColor Green
        if (-not $RuleParams.ContainsKey("Enabled")) { $RuleParams.Enabled = $true }
        New-TransportRule -Name $RuleName @RuleParams -ErrorAction Stop
    }

    # Show result
    $ShowProps = if ($IsEdge) {
        "Name", "State", "Mode", "Priority", $TestScopeParam, "SmtpRejectMessageRejectStatusCode", "SmtpRejectMessageRejectText", "LogEventText", "Description"
    } else {
        "Name", "State", "Mode", "Priority", $TestScopeParam, "RejectMessageReasonText", "GenerateIncidentReport", "IncidentReportContent", "Description"
    }
    Get-TransportRule -Identity $RuleName | Format-List $ShowProps
}
catch {
    Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
    throw
}
finally {
    Stop-Transcript | Out-Null
}
