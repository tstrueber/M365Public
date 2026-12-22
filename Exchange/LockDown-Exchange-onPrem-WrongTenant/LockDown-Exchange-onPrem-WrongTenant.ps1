<#
  Test phase:  .\LockDown-Exchange-onPrem-WrongTenant.ps1 -TestMode -TestRecipient "testuser@contoso.com"
               -> rule only applies to mail sent to $TestRecipient
  Go live:     .\LockDown-Exchange-onPrem-WrongTenant.ps1
               -> recipient scope is removed, rule applies to all recipients

  On an Edge Transport server the script detects the role and uses only
  Edge-supported parameters (SMTP reject + event log, no incident report).
#>
param(
    # Limit the rule to a single test recipient
    [switch]$TestMode,

    # Recipient the rule is scoped to while -TestMode is set
    [string]$TestRecipient = "testuser@contoso.com"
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

# Mailbox that receives an incident report for every rejected message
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
Write-Host "Server: $env:COMPUTERNAME | User: $env:USERDOMAIN\$env:USERNAME | TestMode: $TestMode | TestRecipient: $TestRecipient"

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
        Write-Warning "Incident reports and audit severity are not available on Edge. Rejected messages are logged to the Application event log instead."

        # Edge rejects in the SMTP session instead of sending an NDR
        $RuleParams.SmtpRejectMessageRejectStatusCode = "550"
        $RuleParams.SmtpRejectMessageRejectText       = "5.7.1 $RejectText"
        $RuleParams.LogEventText                      = "Rule '$RuleName' rejected a message that did not arrive through the MX/gateway"

        # Recipient condition used for test mode (SentTo is not available on Edge)
        $TestScopeParam = "AnyOfRecipientAddressContainsWords"
    }
    else {
        $RuleParams.SetAuditSeverity                = "High"
        $RuleParams.RejectMessageReasonText         = $RejectText
        $RuleParams.RejectMessageEnhancedStatusCode = "5.7.1"
        $RuleParams.GenerateIncidentReport          = $IncidentMailbox
        $RuleParams.IncidentReportContent           = $IncidentReportContent

        $TestScopeParam = "SentTo"
    }

    $ExistingRule = Get-TransportRule -Identity $RuleName -ErrorAction SilentlyContinue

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

    # Test phase: scope to one recipient. Go live: clear the scope on an existing rule.
    if ($TestMode) {
        Write-Host "TEST MODE - rule only applies to mail sent to $TestRecipient" -ForegroundColor Cyan
        $RuleParams[$TestScopeParam] = $TestRecipient
    }
    elseif ($ExistingRule -and $ExistingRule.$TestScopeParam) {
        Write-Host "PRODUCTION - removing test scope ($($ExistingRule.$TestScopeParam -join ', '))" -ForegroundColor Magenta
        $RuleParams[$TestScopeParam] = $null
    }

    # Create or update
    if ($ExistingRule) {
        Write-Host "Rule '$RuleName' exists - updating..." -ForegroundColor Yellow
        Set-TransportRule -Identity $RuleName @RuleParams -ErrorAction Stop
    }
    else {
        Write-Host "Rule '$RuleName' not found - creating..." -ForegroundColor Green
        New-TransportRule -Name $RuleName @RuleParams -Enabled $true -ErrorAction Stop
    }

    # Show result
    $ShowProps = if ($IsEdge) {
        "Name", "State", "Mode", $TestScopeParam, "SmtpRejectMessageRejectStatusCode", "SmtpRejectMessageRejectText", "LogEventText", "Description"
    } else {
        "Name", "State", "Mode", $TestScopeParam, "GenerateIncidentReport", "IncidentReportContent", "Description"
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
