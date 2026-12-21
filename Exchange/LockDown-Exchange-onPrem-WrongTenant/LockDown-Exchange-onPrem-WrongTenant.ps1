<#
  Test phase:  .\LockDown-Exchange-onPrem-WrongTenant.ps1 -TestMode
               -> rule only applies to mail sent to $TestRecipient
  Go live:     .\LockDown-Exchange-onPrem-WrongTenant.ps1
               -> recipient scope is removed, rule applies to all recipients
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
$AllowedIPs = @(
    "192.168.1.1"
    "192.168.1.2"
)

# Mailbox that receives an incident report for every rejected message
$IncidentMailbox = "incidents@contoso.com"

# Everything an incident report can contain, plus the original message as attachment.
# (SenderOverrideJustification, FalsePositive, DataClassifications and IdMatch are only
#  filled for DLP matches - they stay empty here but do no harm.)
$IncidentReportContent = @(
    "Sender"
    "Recipients"
    "Subject"
    "CC"
    "BCC"
    "Severity"
    "SenderOverrideJustification"
    "RuleDetections"
    "FalsePositive"
    "DataClassifications"
    "IdMatch"
    "AttachOriginalMail"
)

# All accepted domains (includes *.onmicrosoft.com and *.mail.onmicrosoft.com in EXO)
$AllowedDomains = @(Get-AcceptedDomain | ForEach-Object { $_.DomainName.ToString() }) |
    Sort-Object -Unique

# Escape the dots and make sure 192.168.1.1 does not also match 192.168.1.10
$IPPatterns = $AllowedIPs | ForEach-Object {
    [regex]::Escape($_) + '([^0-9]|$)'
}

# Review
"Domains:";  $AllowedDomains
"Patterns:"; $IPPatterns

# Shared rule parameters
$RuleParams = @{
    FromScope                          = "NotInOrganization"
    SetAuditSeverity                   = "High"
    RejectMessageReasonText            = $RejectText
    RejectMessageEnhancedStatusCode    = "5.7.1"
    ExceptIfHeaderContainsMessageHeader = "X-OriginatorOrg"
    ExceptIfHeaderContainsWords        = $AllowedDomains
    ExceptIfHeaderMatchesMessageHeader = "Received"
    ExceptIfHeaderMatchesPatterns      = $IPPatterns
    GenerateIncidentReport             = $IncidentMailbox
    IncidentReportContent              = $IncidentReportContent
}

$ExistingRule = Get-TransportRule -Identity $RuleName -ErrorAction SilentlyContinue

# Test phase: scope to one recipient. Go live: clear the scope on an existing rule.
if ($TestMode) {
    Write-Host "TEST MODE - rule only applies to mail sent to $TestRecipient" -ForegroundColor Cyan
    $RuleParams.SentTo = $TestRecipient
}
elseif ($ExistingRule -and $ExistingRule.SentTo) {
    Write-Host "PRODUCTION - removing test scope ($($ExistingRule.SentTo -join ', '))" -ForegroundColor Magenta
    $RuleParams.SentTo = $null
}

# Create or update

if ($ExistingRule) {
    Write-Host "Rule '$RuleName' exists - updating..." -ForegroundColor Yellow
    Set-TransportRule -Identity $RuleName @RuleParams
}
else {
    Write-Host "Rule '$RuleName' not found - creating..." -ForegroundColor Green
    New-TransportRule -Name $RuleName @RuleParams -Enabled $true
}

# Show result
Get-TransportRule -Identity $RuleName |
    Format-List Name, State, Mode, SentTo, GenerateIncidentReport, IncidentReportContent, Description