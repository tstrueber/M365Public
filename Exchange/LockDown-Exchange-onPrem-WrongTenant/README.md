# Lock Down Direct Inbound Mail (Hybrid / Email Security Gateway)

This folder contains a PowerShell script that creates or updates a transport rule. The rule rejects external email that did not arrive through your approved mail path, which is your MX record, your third-party email security gateway or your own hybrid organization. In audit mode, the rule only reports such email and still delivers it.

## Files

- `LockDown-Exchange-onPrem-WrongTenant.ps1`: Creates or updates the transport rule `Controlling Hybrid Mail Flow`.

## Why You Need It

When your MX record points to a third-party email security gateway or to your on-premises Exchange, attackers can still send email straight to your tenant's endpoint (for example `contoso-com.mail.protection.outlook.com`). Those messages never pass through your gateway, so they skip its filtering. This rule blocks that path.

## What The Script Does

1. Reads all accepted domains of the organization with `Get-AcceptedDomain`.
2. Builds regex patterns from the allowed gateway/relay IP addresses. Dots are escaped, and each pattern is anchored so that `192.168.1.1` does not also match `192.168.1.10`.
3. Prints the domains and patterns so you can review them.
4. Creates the transport rule, or updates it if it already exists, with these settings:

| Setting | Value |
|---|---|
| Applies to | Messages from senders outside the organization (`FromScope NotInOrganization`) |
| Action | Reject with `5.7.1` and the text `You are not allowed to send email directly, use MX` (not in audit mode) |
| Exception 1 | The `X-OriginatorOrg` header contains one of your accepted domains (mail from your own organization / hybrid) |
| Exception 2 | A `Received` header contains one of the allowed gateway IP addresses (only if `$AllowedIPs` is not empty) |
| Audit severity | High |
| Incident report | Sent to the incident mailbox for every matching message (see below) |
| Test scope | Optional: only messages to one test recipient (see below) |
| Audit mode | Optional: no reject, all recipients, incident reports only (see below) |

5. Shows the resulting rule (name, state, mode, priority, test scope, reject text, incident report settings, description).

## Logging

Every run writes a transcript to the folder the script is located in:

- `LockDown-Exchange-onPrem-WrongTenant_YYYY-MM-DD_HHMMSS.log`

The transcript starts with the server name, the user, and the mode (`Production`, `Test` or `Audit`, plus the test recipient in test mode). It then contains all script output, including the resulting rule. The transcript is always closed, even if the script fails. The error message is written to the log before the script stops.

If you run only a selection of the script (for example with F8 in an editor), the script folder is not known, and the log is written to the current folder instead.

## Incident Report

Each matching message (rejected, or delivered in audit mode) generates an incident report to `$IncidentMailbox` (default `incidents@contoso.com`). The report contains everything a transport rule can include:

- Sender, Recipients, Subject, CC, BCC
- Severity and the rule that matched (`RuleDetections`)
- The DLP fields `Override`, `FalsePositive`, `DataClassifications` and `IdMatch`. These are only filled for DLP matches and stay empty here.
- The original message as an attachment (`AttachOriginalMail`)

> **Note:** Because the original message is attached, the incident mailbox receives full copies of the matching email. Restrict access to it accordingly.

## Test Mode

Use the `-TestMode` switch to try the rule on a single recipient before you enable it for everyone.

```powershell
# Test phase: the rule only applies to mail sent to the test recipient
.\LockDown-Exchange-onPrem-WrongTenant.ps1 -TestMode -TestRecipient "testuser@contoso.com"

# Go live: run again without the switch
.\LockDown-Exchange-onPrem-WrongTenant.ps1
```

- With `-TestMode`, the rule gets the condition `SentTo <TestRecipient>`. Only messages to that address are rejected and reported. All other mail flows as before.
- Without `-TestMode`, the script removes an existing `SentTo` scope from the rule, so the rule applies to all recipients.

> **Warning:** Running the script without `-TestMode` enables the rule for all recipients immediately. Pass `-TestMode` on every run during the test phase.

### Suggested Test

1. Run the script with `-TestMode`.
2. Send a message to the test recipient straight to the tenant endpoint, bypassing the MX. It should be rejected with `5.7.1`, and an incident report should arrive in the incident mailbox.
3. Send a message to the test recipient through the MX/gateway. It should be delivered.
4. Send internal and hybrid mail to the test recipient. It should be delivered.
5. Optional: run the script with `-AuditMode` for a while and review the incident reports for false positives (for example a gateway IP that is missing from `$AllowedIPs`).
6. If everything works, run the script without `-TestMode` or `-AuditMode`.

## Audit Mode

Use the `-AuditMode` switch to see which messages the rule would reject, without rejecting anything.

```powershell
# Audit: all recipients, nothing is rejected, every match generates an incident report
.\LockDown-Exchange-onPrem-WrongTenant.ps1 -AuditMode

# Go live: run again without the switch
.\LockDown-Exchange-onPrem-WrongTenant.ps1
```

- The rule is not limited to a recipient. An existing test scope is removed.
- The rule has no reject action. Matching messages are delivered, and an incident report is sent to `$IncidentMailbox`.
- `-AuditMode` and `-TestMode` cannot be combined.
- On Edge Transport servers, incident reports are not available. In audit mode, the rule only writes an event to the Application log (`LogEventText`, prefixed with `AUDIT:`).
- `Set-TransportRule` cannot reliably remove an existing action. When you switch between audit mode and reject mode, the script deletes the rule and creates it again with the same priority and state.

> **Warning:** In audit mode, the incident mailbox receives a copy of every matching message for all recipients. Expect many more reports than in test mode.

## Edge Transport Servers

The script detects an Edge Transport server (registry key `EdgeTransportRole`, with `Get-ExchangeServer` as a fallback). Edge supports only a subset of rule conditions and actions, so on Edge the rule is built differently:

| Feature | Mailbox server / Exchange Online | Edge Transport server |
|---|---|---|
| Reject | NDR with `RejectMessageReasonText` and `5.7.1` | Rejected in the SMTP session (`SmtpRejectMessageRejectStatusCode 550`, text `5.7.1 <RejectText>`) |
| Audit mode | No reject, incident report only | No reject, event log entry only |
| Incident report | Yes | Not available. An event is written to the Application log instead (`LogEventText`) |
| Audit severity | High | Not available |
| Test scope condition | `SentTo` | `AnyOfRecipientAddressContainsWords` |
| Exceptions (`X-OriginatorOrg`, gateway IPs) | Yes | Yes |

> **Note:** On Edge, test mode matches a message if any of its recipients contains the test address, so a message to several recipients is rejected for all of them. Edge rules are stored locally and are not replicated, so run the script on each Edge server.

## Parameters

| Parameter | Description | Default |
|---|---|---|
| `-TestMode` | Limits the rule to one recipient | Off |
| `-TestRecipient` | Recipient the rule is limited to in test mode | `testuser@contoso.com` |
| `-AuditMode` | No reject, all recipients, incident reports only. Cannot be combined with `-TestMode` | Off |

## Configuration

Edit these values in the script before running it:

- `$RuleName`: Name of the transport rule.
- `$RejectText`: Text returned to the sender in the NDR.
- `$IncidentMailbox`: Mailbox that receives the incident reports.
- `$IncidentReportContent`: Fields included in the incident report.
- `$AllowedIPs`: IP addresses of your email security gateway or other allowed relays. Set it to `@()` if you have no gateway. The rule then has no IP exception, and only mail from your own organization (`X-OriginatorOrg`) is exempt. If an existing rule still has an IP exception, the script removes it.
- Default value of `-TestRecipient` (optional).

## Requirements

- Exchange Management Shell on an Exchange Mailbox or Edge Transport server, or a PowerShell session connected to Exchange Online (`Connect-ExchangeOnline`).
- Permission to manage transport rules (for example the *Organization Management* or *Transport Rules* role).
- If you use a gateway: its IP addresses as they appear in the `Received` headers of inbound messages.
