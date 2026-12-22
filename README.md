# Microsoft 365 — User & Access Audit Automation

**PowerShell · Exchange Online · Microsoft Graph · Microsoft Entra ID**

A reusable, read-only PowerShell toolkit for identity and access reviews. It consolidates mailbox inventory, guest accounts, licence status, delegations, forwarding, and optional directory activity into structured CSV reports, making user cleanup and access governance easier to plan and document.

> This is an audit and reporting tool, not a remediation tool. It does not delete accounts, revoke licences, change permissions, or modify mail flow.

## Project overview

Manual identity reviews often require switching between Exchange Online, Microsoft Entra ID, and multiple admin screens. This project automates the collection of operational evidence in one repeatable run, with consistent report schemas and a consolidated status summary.

The script supports **32 checks**: 14 Exchange Online checks and 18 optional Microsoft Entra ID checks. The results below document a real, anonymized Exchange Online execution. The optional Entra checks were skipped during that run.

## Demonstrated results

| Metric | Records |
|---|---:|
| Mailbox inventory | 235 |
| Mail-enabled guest recipients | 125 |
| User mailboxes with `SKUAssigned = False` | 1 |
| Shared mailbox records | 0 |
| Secondary SMTP alias records | 0 |
| Mailbox-level forwarding records | 26 |
| Mailbox hold indicator records | 5 |
| SMTP authentication configuration records | 236 |
| Transport rules | 5 |
| Distribution groups | 8 |
| Mailbox size records | 235 |
| Explicit mailbox delegation records | 848 |
| Inbox rule forwarding records | 11 |
| Direct distribution group membership records | 97 |

All 14 Exchange Online reports were marked **Complete** in the supplied execution summary. Graph-dependent reports were not executed in this demonstration.

The figures represent returned report rows, not necessarily unique users or security vulnerabilities. For example, 848 permission records are delegation relationships, not 848 people; 236 SMTP records are settings inspected, not enabled accounts. Forwarding rules and hold indicators require administrative review, and warnings during inbox-rule retrieval are not automatically proof of malicious activity.

![Exchange Online audit summary](docs/screenshots/01-audit-summary.png)

## Workflow

```mermaid
flowchart TD
    A[Existing Exchange Online session] --> B[Validate connected tenant]
    B --> C[Cache mailbox inventory]
    C --> D[Run Exchange Online checks]
    B --> E{Include Entra?}
    E -->|Yes| F[Verify existing Graph session and tenant ID]
    F --> G[Collect paginated directory data]
    E -->|No| H[Mark Entra checks skipped]
    D --> I[Export per-check CSV files]
    G --> I
    H --> J[Build audit summary]
    I --> J
    J --> K[Review results and issues manually]
```

## Audit coverage

| Exchange Online | Microsoft Entra ID (optional) |
|---|---|
| Mailbox inventory | Directory user inventory |
| Shared mailboxes, aliases and mail-enabled guests | Unlicensed members and guests |
| User mailboxes with `SKUAssigned = False` | Disabled accounts |
| Mailbox sizes and storage quotas | Successful sign-in activity |
| FullAccess, SendAs, SendOnBehalf delegations | Inactive members, licensed members and guests |
| Mailbox and inbox rule forwarding | Unknown sign-in activity |
| Litigation holds and in-place hold indicators | MFA registration and unregistered users |
| SMTP authentication configuration | Subscription capacity and per-user SKU mappings |
| Transport rules | Device activity and inactive devices |
| Distribution groups, owners and direct members | Groups, owner lookup and directory role assignments |

## Requirements

- Windows PowerShell 5.1 or later (PowerShell 7 also supported by the script syntax).
- ExchangeOnlineManagement module version 3.x.
- A connected Exchange Online session with appropriate read permissions.
- Optional: Microsoft.Graph.Authentication module, a matching Graph tenant connection and authorized read scopes.
- Some Entra activity and authentication reports require additional tenant licensing and administrative roles.

## Usage

Install the Exchange Online module if necessary:

```powershell
Install-Module ExchangeOnlineManagement -Scope CurrentUser
Connect-ExchangeOnline -UserPrincipalName "<admin-upn>"
```

Review the downloaded script and unblock it only if you trust its contents and your organization permits it:

```powershell
Unblock-File -Path .\Microsoft365-UserAccessAudit.ps1
.\Microsoft365-UserAccessAudit.ps1
```

### Quick mode

Skip slower per-mailbox and per-group queries when an initial inventory is sufficient:

```powershell
.\Microsoft365-UserAccessAudit.ps1 -Quick
```

### Optional Entra ID mode

Use the authorized read scopes and the intended tenant ID. Consent may be required; follow the organization's role and permission approval process.

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
Connect-MgGraph -TenantId "<tenant-guid>" -Scopes @(
    "User.Read.All",
    "Directory.Read.All",
    "AuditLog.Read.All",
    "RoleManagement.Read.Directory"
)
.\Microsoft365-UserAccessAudit.ps1 -IncludeEntra -InactiveDays 60
```

### Custom output directory

```powershell
.\Microsoft365-UserAccessAudit.ps1 -OutputDirectory "C:\AuditReports" -InactiveDays 90
```

| Parameter | Default | Description |
|---|---|---|
| `-IncludeEntra` | Off | Run the optional Microsoft Graph checks. |
| `-Quick` | Off | Skip slower per-object checks such as mailbox statistics and permissions. |
| `-InactiveDays` | 60 | Age threshold used for sign-in and device activity classification. |
| `-OutputDirectory` | Downloads | Parent directory for uniquely named run folders. |

## Output and result interpretation

Each run creates a separate `Microsoft365-Audit-<tenant-id>-<run-id>` directory and exports individual CSV files for completed or partial reports.

- **AuditSummary.csv** — report status, count and scope notes.
- **AuditErrors.csv** — caught report-level and object-level errors.
- **AuditMetadata.csv** — run configuration and tenant metadata.
- **Individual report CSVs** — detailed accounts, mailbox settings and access relationships.

| Status | Meaning |
|---|---|
| Complete | Query/export finished without a caught audit issue; service warnings can still require review. |
| Partial | Some object-level queries failed; returned records are incomplete. |
| Failed | A report could not be collected/exported. |
| Skipped | The check was not requested, a prerequisite was unavailable, or quick mode excluded it. |

![Audit execution with sensitive details removed](docs/screenshots/02-audit-execution.png)

![Read-only audit completion](docs/screenshots/03-audit-completion.png)

![Timestamped report directory, anonymized](docs/screenshots/04-report-directory.png)

![Generated CSV reports with personal details removed](docs/screenshots/05-exported-reports.png)

## Design decisions

- **Cache reuse:** mailboxes, mailbox types, directory users and groups are collected once and reused across dependent checks.
- **Tenant validation:** Exchange Online must identify one tenant; optional Graph requests require the matching direct tenant context.
- **Explicit report schemas:** UTF-8 CSV files have predictable columns, including headers when there are no matching records.
- **Resilient collection:** independent checks continue after individual report errors, while dependent checks are skipped when prerequisites fail.
- **Graph pagination:** next links are followed using GET requests only.
- **Data handling:** string values beginning with common spreadsheet formula characters are prefixed to reduce CSV formula injection risk.
- **No remediation:** all tenant operations are queries; the script writes only its local reporting files.

## Limitations and confidentiality

The Exchange Online guest and `SKUAssigned` reports cover the corresponding Exchange objects and must not be mistaken for an exhaustive Entra account or licence inventory. Last successful sign-in information is separately obtained for the optional Graph reports, and unknown timestamps are not classified as inactive. MFA registration is not equivalent to MFA policy enforcement. Group memberships are not expanded transitively. Directory role reporting does not enumerate all PIM eligibility.

Screenshots are authentic user-supplied execution captures with irreversible opaque redactions over tenant identifiers, personal paths, account names, timestamps and rule names. Aggregate report counts are retained to demonstrate scope. The executable logic of the demonstrated script is unchanged; the portfolio edition uses an updated filename and additional explanatory comments. The Entra section is implemented but not demonstrated by the supplied run.

No raw tenant exports or identifiable screenshots are included. Keep real audit files private and follow organizational authorization and retention requirements.

## Skills demonstrated

PowerShell automation, Microsoft 365 administration, Exchange Online, identity and access governance, Microsoft Graph API pagination, operational reporting, error handling, secure documentation, and administrative review workflows.

## References

- [Exchange Online PowerShell module](https://learn.microsoft.com/powershell/exchange/exchange-online-powershell)
- [Connect to Exchange Online PowerShell](https://learn.microsoft.com/powershell/exchange/connect-to-exchange-online-powershell)
- [View licensed and unlicensed Microsoft 365 users](https://learn.microsoft.com/microsoft-365/identity/view-licensed-and-unlicensed-users-with-microsoft-365-powershell)
- [Manage inactive user accounts in Microsoft Entra ID](https://learn.microsoft.com/entra/identity/monitoring-health/howto-manage-inactive-user-accounts)
- [Microsoft Graph PowerShell authentication commands](https://learn.microsoft.com/powershell/microsoftgraph/authentication-commands)
