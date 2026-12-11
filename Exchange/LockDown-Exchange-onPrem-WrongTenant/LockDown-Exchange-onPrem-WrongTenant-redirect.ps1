$RuleName        = "Controlling Hybrid Mail Flow"
$RedirectAddress = "Monitoring@contoso.com"

# Allowed relay / 3rd Party Email Security Gateway Addresses (add more here)
$AllowedIPs = @(
    "192.168.1.1"
    "192.168.1.2"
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
    FromScope                           = "NotInOrganization"
    SetAuditSeverity                    = "High"
    RedirectMessageTo                   = $RedirectAddress
    ExceptIfHeaderContainsMessageHeader = "X-OriginatorOrg"
    ExceptIfHeaderContainsWords         = $AllowedDomains
    ExceptIfHeaderMatchesMessageHeader  = "Received"
    ExceptIfHeaderMatchesPatterns       = $IPPatterns
}

# Create or update
$ExistingRule = Get-TransportRule -Identity $RuleName -ErrorAction SilentlyContinue

if ($ExistingRule) {
    Write-Host "Rule '$RuleName' exists - updating..." -ForegroundColor Yellow
    # Remove the old reject action if it is still set
    Set-TransportRule -Identity $RuleName @RuleParams `
        -RejectMessageReasonText $null `
        -RejectMessageEnhancedStatusCode $null
}
else {
    Write-Host "Rule '$RuleName' not found - creating..." -ForegroundColor Green
    New-TransportRule -Name $RuleName @RuleParams -Enabled $true
}

# Show result
Get-TransportRule -Identity $RuleName | Format-List Name, State, Mode, Description