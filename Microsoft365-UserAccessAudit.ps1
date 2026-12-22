#Requires -Version 5.1

<#
.SYNOPSIS
    Read-only Microsoft 365 user and access audit with structured CSV reporting.

.DESCRIPTION
    Audits Exchange Online and, optionally, Microsoft Entra ID. Uses an existing
    Exchange Online connection. Entra reports require an existing Microsoft
    Graph connection to the same tenant. No remediation is performed.

    The script reuses cached mailbox and Entra user data, performs static
    queries once, follows Graph pagination, and logs individual query failures.
    A timestamped run directory prevents reports from overwriting older runs.

.PARAMETER IncludeEntra
    Include Entra ID reports using Microsoft Graph Authentication.

.PARAMETER Quick
    Skip expensive per-mailbox and per-group queries (statistics, permissions,
    inbox rules, group membership and group ownership).

.PARAMETER InactiveDays
    Inactivity threshold for successful Entra sign-ins and device activity.
    Defaults to 60 days. Blank timestamps are reported as Unknown.

.PARAMETER OutputDirectory
    Parent directory for timestamped audit folders. Defaults to Downloads.

.EXAMPLE
    .\Microsoft365-UserAccessAudit.ps1

.EXAMPLE
    .\Microsoft365-UserAccessAudit.ps1 -Quick

.EXAMPLE
    .\Microsoft365-UserAccessAudit.ps1 -IncludeEntra -InactiveDays 90

.NOTES
    Version: 1.0 (documented portfolio edition)
    Prerequisites: ExchangeOnlineManagement 3.x and Connect-ExchangeOnline.
    Optional: Microsoft.Graph.Authentication and Connect-MgGraph.
    Example Graph delegated scopes: User.Read.All, Directory.Read.All,
    AuditLog.Read.All, RoleManagement.Read.Directory.
    Permissions, roles and licensing may affect individual report availability.
    Commercial Microsoft 365 cloud only for the optional Graph endpoints.
    No modules are installed, sessions opened or closed, or settings modified
    automatically. All results are candidates for review, not remediation.
#>

[CmdletBinding()]
param (
    [switch]$IncludeEntra,
    [switch]$Quick,
    [ValidateRange(1,3650)]
    [int]$InactiveDays = 60,
    [ValidateNotNullOrEmpty()]
    [string]$OutputDirectory = (Join-Path $env:USERPROFILE 'Downloads')
)

# Execution state
# Treat terminating errors consistently so individual report runners can catch
# failures and distinguish them from successful empty inventories.
$ErrorActionPreference = 'Stop'
# Mutable lists avoid repeated array copying when accumulating report outcomes
# and individual object-level issues. ReportStates is the dependency lookup.
$script:Summary = [System.Collections.Generic.List[object]]::new()
$script:Issues = [System.Collections.Generic.List[object]]::new()
$script:ReportStates = @{}
# Cache service responses once per run and reuse them across derived reports.
# The mailbox type map correlates Exchange objects with Entra directory IDs.
$script:Mailboxes = @()
$script:Groups = @()
$script:EntraUsers = @()
$script:EntraGroups = @()
$script:SignIns = @()
$script:MfaRegistration = @()
$script:Devices = @()
$script:Cutoff = [DateTimeOffset]::UtcNow.AddDays(-$InactiveDays)
$script:MailboxDirectoryTypes = @{}

# Record a failure with its report and target; continue independent checks.
# The error CSV contains identifiers and must stay in the administrator's
# approved storage location, never in this public repository.
function Add-AuditIssue {
    param([string]$Report, [string]$Target, [string]$Message)
    [void]$script:Issues.Add([pscustomobject]@{
        Report = $Report; Target = $Target; Error = $Message
    })
    Write-Warning "$Report [$Target]: $Message"
}

# Register a report status for the final summary and dependent checks.
# Complete = query/export succeeded; Partial = object-level issue(s) occurred;
# Failed = the query/export threw; Skipped = not requested or unavailable.
# Count is the number of CSV rows, not necessarily unique people.
function Add-AuditSummary {
    param([string]$Name, [string]$Status, $Count, [string]$Notes)
    $script:ReportStates[$Name] = $Status
    [void]$script:Summary.Add([pscustomobject]@{
        Report = $Name; Status = $Status; Count = $Count; Notes = $Notes
    })
}

# Write a predictable CSV schema regardless of row count. An empty successful
# report still has headers, unlike a failed/skipped report which is not written.
# Ordered properties keep consistent column ordering across audit runs.
function Save-Csv {
    param(
        [string]$Name,
        [AllowEmptyCollection()][object[]]$Rows,
        [string[]]$Columns
    )
    $Path = Join-Path $script:RunDirectory "$Name.csv"
    if ($Rows.Count -eq 0) {
        ('"' + ($Columns -join '","') + '"') |
            Set-Content -LiteralPath $Path -Encoding UTF8
        return
    }

    # Defend against spreadsheet formula injection from directory-supplied text.
    $Rows | ForEach-Object {
        $Record = [ordered]@{}
        foreach ($Column in $Columns) {
            $Value = $_.$Column
            if ($Value -is [string] -and $Value -match '^[=+\-@\t\r\n]') {
                $Value = "'" + $Value
            }
            $Record[$Column] = $Value
        }
        [pscustomobject]$Record
    } | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8
}

# Report orchestration: enforce prerequisites, execute the supplied query,
# export its projected columns and record the result. A failed dependency
# must not be interpreted as a valid report containing zero records.
function Invoke-AuditReport {
    param(
        [string]$Name,
        [string[]]$Columns,
        [scriptblock]$Query,
        [string[]]$DependsOn = @(),
        [switch]$Skip,
        [string]$Notes = ''
    )

    if ($Skip) {
        Add-AuditSummary $Name 'Skipped' $null ("Not requested, unavailable, or Quick mode. $Notes")
        return
    }
    foreach ($Dependency in $DependsOn) {
        if ($script:ReportStates[$Dependency] -ne 'Complete') {
            Add-AuditSummary $Name 'Skipped' $null "Dependency not complete: $Dependency"
            return
        }
    }

    Write-Host "Running $Name..." -ForegroundColor Cyan
    # Object-level catch blocks log issues without aborting the current report.
    # Comparing issue counts before/after detects partially collected exports.
    $Before = $script:Issues.Count
    try {
        $Rows = @(& $Query)
        Save-Csv -Name $Name -Rows $Rows -Columns $Columns
        $Status = 'Complete'
        if ($script:Issues.Count -gt $Before) { $Status = 'Partial' }
        Add-AuditSummary $Name $Status $Rows.Count $Notes
        if ($Status -eq 'Complete') {
            Write-Host "  $($Rows.Count) records" -ForegroundColor Green
        }
        else {
            Write-Host "  $($Rows.Count) records; some queries failed" -ForegroundColor Yellow
        }
    }
    catch {
        Add-AuditIssue $Name 'Report' $_.Exception.Message
        Add-AuditSummary $Name 'Failed' $null $Notes
    }
}

# Enumerate Microsoft Graph collections with GET requests only. Follow each
# @odata.nextLink, including server-generated skip tokens, until the last page.
# Restrict outgoing requests to the expected HTTPS endpoint for the commercial
# cloud; never send an authenticated request to an arbitrary next-link host.
function Get-GraphCollection {
    param([string]$Uri)
    while ($Uri) {
        $Parsed = [uri]$Uri
        if ($Parsed.Scheme -ne 'https' -or $Parsed.Host -ne 'graph.microsoft.com') {
            throw 'Unexpected Microsoft Graph endpoint.'
        }
        $Page = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject
        if (-not $Page.PSObject.Properties['value']) {
            throw 'Microsoft Graph response did not contain a collection.'
        }
        foreach ($Item in $Page.value) { $Item }
        $Uri = $Page.'@odata.nextLink'
    }
}

# Use a single UTC cutoff for the run; missing or unparsable dates are Unknown,
# not automatically inactive. This is especially important for old accounts.
function Get-ActivityStatus {
    param($Timestamp)
    if (-not $Timestamp) { return 'Unknown' }
    try {
        if ([DateTimeOffset]$Timestamp -le $script:Cutoff) { return 'Inactive' }
        return 'Recent'
    }
    catch { return 'Unknown' }
}

# Keep human-readable service size strings and add a best-effort numeric
# GiB value for sorting. Unrecognized size formatting leaves it blank.
function Get-SizeInGB {
    param($Size)
    if ($null -eq $Size) { return $null }
    # Exchange statistics expose a byte count within parentheses, e.g.
    # "12.3 MB (12,897,123 bytes)". Leave numeric GB blank if not parseable.
    if ([string]$Size -match '\(([0-9,\.\s]+)\s+bytes\)') {
        $Digits = $Matches[1] -replace '[^0-9]', ''
        if ($Digits) { return [math]::Round(([double]$Digits / 1GB), 3) }
    }
    return $null
}

# ---------------------------------------------------------------------------
# Connection validation and output directory
# ---------------------------------------------------------------------------

# Require an existing authenticated session. Do not silently connect to a
# default tenant or install modules. Reject ambiguous tenant identifiers.
if (-not (Get-Command Get-ConnectionInformation -ErrorAction SilentlyContinue)) {
    throw 'Exchange Online PowerShell v3 is required. Connect using Connect-ExchangeOnline first.'
}
$Connections = @(Get-ConnectionInformation | Where-Object {
    $_.State -eq 'Connected' -and $_.IsEopSession -eq $false
})
if ($Connections.Count -eq 0) {
    throw 'No active Exchange Online connection. Run Connect-ExchangeOnline first.'
}
$TenantIds = @($Connections | ForEach-Object { [string]$_.TenantID } |
    Where-Object { $_ } | Sort-Object -Unique)
if ($TenantIds.Count -ne 1 -or @($Connections | Where-Object { -not $_.TenantID }).Count -gt 0) {
    throw 'Unable to identify a single Exchange Online tenant. Use a fresh session connected to only the intended tenant.'
}
$TenantId = $TenantIds[0]
# A timestamp plus short random suffix makes each run a distinct directory.
# The resulting path includes the real tenant ID, so redact it in public logs.
$RunId = "$(Get-Date -Format 'yyyyMMdd-HHmmss')-$([guid]::NewGuid().ToString('N').Substring(0,6))"
$Root = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
$script:RunDirectory = Join-Path $Root "Microsoft365-Audit-$TenantId-$RunId"
New-Item -Path $script:RunDirectory -ItemType Directory -Force | Out-Null

Write-Host "`nMicrosoft 365 Tenant Audit" -ForegroundColor Cyan
Write-Host "Tenant ID: $TenantId"
Write-Host "Inactivity threshold: $InactiveDays days"
Write-Host "Output: $script:RunDirectory"

# ---------------------------------------------------------------------------
# Exchange Online: inventory and cached mailbox attributes
# ---------------------------------------------------------------------------

# Collect the core mailbox inventory once using explicit EXO property sets.
# Cache mailbox metadata for derived reports and directory correlation.
Invoke-AuditReport -Name 'MailboxInventory' -Columns @(
    'DisplayName','PrimarySmtpAddress','UserPrincipalName','RecipientTypeDetails',
    'ArchiveStatus','ProhibitSendReceiveQuota','LitigationHoldEnabled'
) -Query {
    $script:Mailboxes = @(Get-EXOMailbox -RecipientTypeDetails UserMailbox,SharedMailbox,RoomMailbox,EquipmentMailbox `
        -PropertySets Delivery,Hold,Quota,Archive -ResultSize Unlimited |
        Sort-Object DisplayName)
    foreach ($Mailbox in $script:Mailboxes) {
        if ($Mailbox.ExternalDirectoryObjectId) {
            $script:MailboxDirectoryTypes[[string]$Mailbox.ExternalDirectoryObjectId] = [string]$Mailbox.RecipientTypeDetails
        }
        [pscustomobject]@{
            DisplayName = $Mailbox.DisplayName
            PrimarySmtpAddress = [string]$Mailbox.PrimarySmtpAddress
            UserPrincipalName = $Mailbox.UserPrincipalName
            RecipientTypeDetails = [string]$Mailbox.RecipientTypeDetails
            ArchiveStatus = [string]$Mailbox.ArchiveStatus
            ProhibitSendReceiveQuota = [string]$Mailbox.ProhibitSendReceiveQuota
            LitigationHoldEnabled = $Mailbox.LitigationHoldEnabled
        }
    }
} -Notes 'Active user, shared, room and equipment mailboxes.'

# Filter the existing mailbox cache for shared mailboxes; no extra service query.
Invoke-AuditReport -Name 'SharedMailboxes' -Columns @('DisplayName','PrimarySmtpAddress') `
    -DependsOn 'MailboxInventory' -Query {
        $script:Mailboxes | Where-Object RecipientTypeDetails -eq 'SharedMailbox' |
            Select-Object DisplayName, @{n='PrimarySmtpAddress';e={[string]$_.PrimarySmtpAddress}}
    }

# Enumerate Exchange GuestMailUser recipients. This is not the full Entra guest directory.
Invoke-AuditReport -Name 'GuestUsers' -Columns @('DisplayName','PrimarySmtpAddress') -Query {
    Get-Recipient -RecipientTypeDetails GuestMailUser -ResultSize Unlimited |
        Sort-Object DisplayName |
        Select-Object DisplayName, @{n='PrimarySmtpAddress';e={[string]$_.PrimarySmtpAddress}}
} -Notes 'Exchange mail-enabled guests only.'

# Use the Exchange UserMailbox/SKUAssigned filter. An unlicensed directory account
# without an active mailbox will not necessarily be returned by this query.
Invoke-AuditReport -Name 'UnlicensedUsers' -Columns @('DisplayName','PrimarySmtpAddress','SKUAssigned') -Query {
    Get-Mailbox -RecipientTypeDetails UserMailbox -Filter 'SKUAssigned -eq $false' -ResultSize Unlimited |
        Sort-Object DisplayName |
        Select-Object DisplayName, @{n='PrimarySmtpAddress';e={[string]$_.PrimarySmtpAddress}}, SKUAssigned
} -Notes 'Exchange UserMailbox + SKUAssigned=False; not a complete Microsoft 365 licence audit.'

# Keep secondary SMTP addresses only; exclude the primary address and non-SMTP proxies.
# The count measures alias records rather than mailboxes.
Invoke-AuditReport -Name 'MailboxAliases' -Columns @('DisplayName','PrimarySmtpAddress','Alias') `
    -DependsOn 'MailboxInventory' -Query {
    foreach ($Mailbox in $script:Mailboxes) {
        foreach ($Address in $Mailbox.EmailAddresses) {
            $AddressText = [string]$Address
            if ($AddressText -match '^smtp:(.+)$') {
                $AliasAddress = $Matches[1]
                if ($AliasAddress -ne [string]$Mailbox.PrimarySmtpAddress) {
                    [pscustomobject]@{
                        DisplayName = $Mailbox.DisplayName
                        PrimarySmtpAddress = [string]$Mailbox.PrimarySmtpAddress
                        Alias = $AliasAddress
                    }
                }
            }
        }
    }
} -Notes 'Secondary SMTP addresses, one row per alias.'

# Identify mailbox-level forwarding destinations and whether a copy is retained.
# Do not assume a forwarding destination is external or unauthorized.
Invoke-AuditReport -Name 'MailboxForwarding' -Columns @(
    'DisplayName','PrimarySmtpAddress','ForwardingAddress','ForwardingSmtpAddress','DeliverToMailboxAndForward'
) -DependsOn 'MailboxInventory' -Query {
    $script:Mailboxes | Where-Object { $_.ForwardingAddress -or $_.ForwardingSmtpAddress } |
        Select-Object DisplayName, @{n='PrimarySmtpAddress';e={[string]$_.PrimarySmtpAddress}},
        @{n='ForwardingAddress';e={[string]$_.ForwardingAddress}},
        @{n='ForwardingSmtpAddress';e={[string]$_.ForwardingSmtpAddress}}, DeliverToMailboxAndForward
} -Notes 'All configured mailbox-level forwarding destinations; review whether external and authorized.'

# Identify mailbox-level retention/hold indicators to inform account review.
# This is not an authoritative inventory of all Microsoft Purview policies.
Invoke-AuditReport -Name 'LitigationHolds' -Columns @(
    'DisplayName','PrimarySmtpAddress','LitigationHoldEnabled','LitigationHoldDuration','LitigationHoldDate','InPlaceHolds'
) -DependsOn 'MailboxInventory' -Query {
    $script:Mailboxes | Where-Object { $_.LitigationHoldEnabled -eq $true -or $_.InPlaceHolds } |
        Select-Object DisplayName, @{n='PrimarySmtpAddress';e={[string]$_.PrimarySmtpAddress}},
        LitigationHoldEnabled, @{n='LitigationHoldDuration';e={[string]$_.LitigationHoldDuration}},
        LitigationHoldDate, @{n='InPlaceHolds';e={@($_.InPlaceHolds) -join '; '}}
} -Notes 'Mailbox properties only; not a full Purview retention-policy inventory.'

# Resolve the mailbox-specific SMTP AUTH override against the organization setting.
# A null override inherits the organization value; the result is not proof of sign-in access.
Invoke-AuditReport -Name 'SMTPAuthentication' -Columns @(
    'Identity','DisplayName','MailboxOverride','OrganizationDisabled','EffectiveProtocolSetting'
) -Query {
    $OrganizationDisabled = (Get-TransportConfig).SmtpClientAuthenticationDisabled
    foreach ($Mailbox in (Get-CASMailbox -ResultSize Unlimited)) {
        $Override = $Mailbox.SmtpClientAuthenticationDisabled
        $Effective = $Override
        if ($null -eq $Effective) { $Effective = $OrganizationDisabled }
        $Setting = 'Unknown'
        if ($Effective -eq $true) { $Setting = 'Disabled' }
        elseif ($Effective -eq $false) { $Setting = 'Enabled' }
        $OverrideLabel = [string]$Override
        if ($null -eq $Override) { $OverrideLabel = 'Inherit' }
        [pscustomobject]@{
            Identity = [string]$Mailbox.Identity
            DisplayName = $Mailbox.DisplayName
            MailboxOverride = $OverrideLabel
            OrganizationDisabled = $OrganizationDisabled
            EffectiveProtocolSetting = $Setting
        }
    }
} -Notes 'Protocol configuration only; actual sign-in may be blocked by authentication policies or security defaults.'

# Export transport rule descriptions, processing precedence, state and mode.
Invoke-AuditReport -Name 'TransportRules' -Columns @('Name','State','Mode','Priority','Description') -Query {
    Get-TransportRule | Sort-Object Priority |
        Select-Object Name, @{n='State';e={[string]$_.State}},
        @{n='Mode';e={[string]$_.Mode}}, Priority,
        @{n='Description';e={[string]$_.Description}}
}

# Cache distribution groups and mail-enabled security groups with owner references.
# Dynamic distribution groups and Microsoft 365 groups have different membership models.
Invoke-AuditReport -Name 'DistributionGroups' -Columns @(
    'DisplayName','PrimarySmtpAddress','RecipientTypeDetails','ManagedBy'
) -Query {
    $script:Groups = @(Get-DistributionGroup -ResultSize Unlimited | Sort-Object DisplayName)
    $script:Groups | Select-Object DisplayName,
        @{n='PrimarySmtpAddress';e={[string]$_.PrimarySmtpAddress}},
        @{n='RecipientTypeDetails';e={[string]$_.RecipientTypeDetails}},
        @{n='ManagedBy';e={@($_.ManagedBy) -join '; '}}
} -Notes 'Distribution and mail-enabled security groups; not dynamic distribution or Microsoft 365 group membership.'

# ---------------------------------------------------------------------------
# Detailed Exchange checks (per-object queries)
# ---------------------------------------------------------------------------

# Query statistics per primary mailbox; log inaccessible mailboxes and continue.
# Archive storage is not included in this report.
Invoke-AuditReport -Name 'MailboxSizes' -Columns @(
    'DisplayName','PrimarySmtpAddress','TotalItemSize','SizeGB','ItemCount','ProhibitSendReceiveQuota'
) -DependsOn 'MailboxInventory' -Skip:$Quick -Query {
    foreach ($Mailbox in $script:Mailboxes) {
        $Address = [string]$Mailbox.PrimarySmtpAddress
        try {
            $Stat = Get-EXOMailboxStatistics -PrimarySmtpAddress $Address
            [pscustomobject]@{
                DisplayName = $Mailbox.DisplayName; PrimarySmtpAddress = $Address
                TotalItemSize = [string]$Stat.TotalItemSize
                SizeGB = Get-SizeInGB $Stat.TotalItemSize
                ItemCount = $Stat.ItemCount
                ProhibitSendReceiveQuota = [string]$Mailbox.ProhibitSendReceiveQuota
            }
        }
        catch { Add-AuditIssue 'MailboxSizes' $Address $_.Exception.Message }
    }
} -Notes 'Primary mailbox only; GB is blank if the returned size cannot be parsed.'

# Inventory explicit FullAccess, SendAs and SendOnBehalf delegations.
# Group trustees are shown as assigned; their members are not expanded.
Invoke-AuditReport -Name 'MailboxPermissions' -Columns @(
    'PrimarySmtpAddress','PermissionType','Trustee'
) -DependsOn 'MailboxInventory' -Skip:$Quick -Query {
    foreach ($Mailbox in $script:Mailboxes) {
        $Address = [string]$Mailbox.PrimarySmtpAddress
        # SendOnBehalf is already exposed by the cached delivery properties.
        foreach ($Delegate in $Mailbox.GrantSendOnBehalfTo) {
            if ($Delegate) {
                [pscustomobject]@{PrimarySmtpAddress=$Address;PermissionType='SendOnBehalf';Trustee=[string]$Delegate}
            }
        }
        try {
            # FullAccess: exclude inherited, deny and default SELF entries.
            Get-EXOMailboxPermission -PrimarySmtpAddress $Address -ResultSize Unlimited |
                Where-Object { -not $_.IsInherited -and -not $_.Deny -and
                    $_.AccessRights -contains 'FullAccess' -and [string]$_.User -notmatch '^(NT AUTHORITY\\SELF|S-1-5-10)$' } |
                ForEach-Object {
                    [pscustomobject]@{PrimarySmtpAddress=$Address;PermissionType='FullAccess';Trustee=[string]$_.User}
                }
        }
        catch { Add-AuditIssue 'MailboxPermissions' "$Address / FullAccess" $_.Exception.Message }
        try {
            # SendAs: query separately because it is a recipient permission.
            Get-EXORecipientPermission -PrimarySmtpAddress $Address -ResultSize Unlimited |
                Where-Object { $_.AccessRights -contains 'SendAs' -and
                    [string]$_.Trustee -notmatch '^(NT AUTHORITY\\SELF|S-1-5-10)$' -and
                    -not $_.IsInherited -and [string]$_.AccessControlType -ne 'Deny' } |
                ForEach-Object {
                    [pscustomobject]@{PrimarySmtpAddress=$Address;PermissionType='SendAs';Trustee=[string]$_.Trustee}
                }
        }
        catch { Add-AuditIssue 'MailboxPermissions' "$Address / SendAs" $_.Exception.Message }
    }
} -Notes 'Direct explicit mailbox delegates; group memberships are not expanded.'

# Identify forwarding, redirection or forwarding-as-attachment inbox rules.
# Retain enabled/disabled status and include hidden rules where allowed.
# Exchange warning messages may need separate manual review even if the report completes.
Invoke-AuditReport -Name 'InboxRuleForwarding' -Columns @(
    'PrimarySmtpAddress','RuleName','Enabled','ForwardTo','RedirectTo','ForwardAsAttachmentTo'
) -DependsOn 'MailboxInventory' -Skip:$Quick -Query {
    foreach ($Mailbox in $script:Mailboxes) {
        $Address = [string]$Mailbox.PrimarySmtpAddress
        try {
            Get-InboxRule -Mailbox $Address -IncludeHidden |
                Where-Object { $_.ForwardTo -or $_.RedirectTo -or $_.ForwardAsAttachmentTo } |
                ForEach-Object {
                    [pscustomobject]@{
                        PrimarySmtpAddress=$Address; RuleName=$_.Name; Enabled=$_.Enabled
                        ForwardTo=@($_.ForwardTo) -join '; '
                        RedirectTo=@($_.RedirectTo) -join '; '
                        ForwardAsAttachmentTo=@($_.ForwardAsAttachmentTo) -join '; '
                    }
                }
        }
        catch { Add-AuditIssue 'InboxRuleForwarding' $Address $_.Exception.Message }
    }
} -Notes 'Enabled and disabled forwarding/redirect rules, including hidden rules where accessible.'

# Enumerate direct membership per cached group. Nested groups are not expanded.
Invoke-AuditReport -Name 'DistributionGroupMembers' -Columns @(
    'GroupAddress','MemberDisplayName','MemberAddress','MemberType'
) -DependsOn 'DistributionGroups' -Skip:$Quick -Query {
    foreach ($Group in $script:Groups) {
        $Address = [string]$Group.PrimarySmtpAddress
        try {
            Get-DistributionGroupMember -Identity $Address -ResultSize Unlimited |
                ForEach-Object {
                    [pscustomobject]@{
                        GroupAddress=$Address; MemberDisplayName=$_.DisplayName
                        MemberAddress=[string]$_.PrimarySmtpAddress; MemberType=[string]$_.RecipientTypeDetails
                    }
                }
        }
        catch { Add-AuditIssue 'DistributionGroupMembers' $Address $_.Exception.Message }
    }
} -Notes 'Direct membership; nested groups are not expanded.'

# ---------------------------------------------------------------------------
# Optional Microsoft Entra ID / Graph checks
# ---------------------------------------------------------------------------

# Optional directory scope. Verify that Graph targets the same tenant as EXO
# before accessing data. Missing consent, connection or permissions are reported
# as unavailable rather than fabricated zero findings.
$GraphReady = $false
if ($IncludeEntra) {
    try {
        if (-not (Get-Command Get-MgContext -ErrorAction SilentlyContinue) -or
            -not (Get-Command Invoke-MgGraphRequest -ErrorAction SilentlyContinue)) {
            throw 'Install Microsoft.Graph.Authentication and connect with Connect-MgGraph.'
        }
        if (@($Connections | Where-Object { $_.DelegatedOrganization }).Count -gt 0) {
            throw 'Entra auditing requires a direct Exchange tenant connection to verify tenant identity safely.'
        }
        $GraphContext = Get-MgContext
        if (-not $GraphContext -or -not $GraphContext.TenantId) {
            throw 'Connect to Microsoft Graph first using Connect-MgGraph.'
        }
        if ([string]$GraphContext.TenantId -ne $TenantId) {
            throw 'Graph and Exchange Online tenant IDs differ. Reconnect to the intended tenant.'
        }
        $GraphReady = $true
    }
    catch { Add-AuditIssue 'EntraConnection' 'Microsoft Graph' $_.Exception.Message }
}
$GraphSkip = -not $GraphReady
$GraphNote = 'Requires an authenticated Graph connection to the same tenant (-IncludeEntra).'

# Fetch directory users and assigned licence counts once. Cache the user objects
# so all subsequent user/guest/licence reports use the same inventory.
Invoke-AuditReport -Name 'EntraUserInventory' -Columns @(
    'Id','DisplayName','UserPrincipalName','UserType','AccountEnabled','LicenceCount','ExchangeMailboxType'
) -Skip:$GraphSkip -Notes $GraphNote -Query {
    $script:EntraUsers = @(Get-GraphCollection 'https://graph.microsoft.com/v1.0/users?$select=id,displayName,userPrincipalName,userType,accountEnabled,assignedLicenses&$top=999')
    foreach ($User in $script:EntraUsers) {
        if (-not $User.PSObject.Properties['assignedLicenses']) {
            throw "Assigned licence data missing for directory user $($User.id)."
        }
    }
    foreach ($User in $script:EntraUsers | Sort-Object displayName) {
        [pscustomobject]@{
            Id=$User.id; DisplayName=$User.displayName; UserPrincipalName=$User.userPrincipalName
            UserType=$User.userType; AccountEnabled=$User.accountEnabled
            LicenceCount=@($User.assignedLicenses | Where-Object { $_ }).Count
            ExchangeMailboxType=$script:MailboxDirectoryTypes[[string]$User.id]
        }
    }
}

# Select directory members with no assigned SKU. Shared mailbox backing accounts
# may appear here, so use ExchangeMailboxType and review before any cleanup.
Invoke-AuditReport -Name 'EntraUnlicensedMembers' -Columns @(
    'Id','DisplayName','UserPrincipalName','AccountEnabled','ExchangeMailboxType'
) -Skip:$GraphSkip -DependsOn 'EntraUserInventory' -Query {
    foreach ($User in $script:EntraUsers | Where-Object {
        $_.userType -eq 'Member' -and @($_.assignedLicenses | Where-Object { $_ }).Count -eq 0
    } | Sort-Object displayName) {
        [pscustomobject]@{
            Id=$User.id; DisplayName=$User.displayName; UserPrincipalName=$User.userPrincipalName
            AccountEnabled=$User.accountEnabled; ExchangeMailboxType=$script:MailboxDirectoryTypes[[string]$User.id]
        }
    }
} -Notes 'All unlicensed directory members; may include shared/resource mailbox-related accounts.'

# List actual Entra guest accounts independently of mail-enabled guest recipients.
Invoke-AuditReport -Name 'EntraGuests' -Columns @(
    'Id','DisplayName','UserPrincipalName','AccountEnabled'
) -Skip:$GraphSkip -DependsOn 'EntraUserInventory' -Query {
    $script:EntraUsers | Where-Object userType -eq 'Guest' | Sort-Object DisplayName |
        Select-Object Id,DisplayName,UserPrincipalName,AccountEnabled
}

# Report blocked directory accounts for offboarding and access review.
Invoke-AuditReport -Name 'EntraDisabledAccounts' -Columns @(
    'Id','DisplayName','UserPrincipalName','UserType'
) -Skip:$GraphSkip -DependsOn 'EntraUserInventory' -Query {
    $script:EntraUsers | Where-Object accountEnabled -eq $false | Sort-Object DisplayName |
        Select-Object Id,DisplayName,UserPrincipalName,UserType
}

# Query last successful sign-ins separately, correlating by immutable user ID.
# This avoids counting failed attempts as real activity; blank dates stay Unknown.
Invoke-AuditReport -Name 'EntraSignInActivity' -Columns @(
    'Id','DisplayName','UserPrincipalName','UserType','AccountEnabled','LicenceCount','LastSuccessfulSignInDateTime','ActivityStatus'
) -Skip:$GraphSkip -DependsOn 'EntraUserInventory' -Query {
    $Times = @{}
    foreach ($Entry in (Get-GraphCollection 'https://graph.microsoft.com/v1.0/users?$select=id,signInActivity&$top=500')) {
        $Times[[string]$Entry.id] = $Entry.signInActivity.lastSuccessfulSignInDateTime
    }
    $script:SignIns = @(
        foreach ($User in $script:EntraUsers) {
            $Timestamp = $Times[[string]$User.id]
            [pscustomobject]@{
                Id=$User.id; DisplayName=$User.displayName; UserPrincipalName=$User.userPrincipalName
                UserType=$User.userType; AccountEnabled=$User.accountEnabled
                LicenceCount=@($User.assignedLicenses | Where-Object { $_ }).Count
                LastSuccessfulSignInDateTime=$Timestamp
                ActivityStatus=Get-ActivityStatus $Timestamp
            }
        }
    )
    $script:SignIns
} -Notes 'Successful interactive or noninteractive sign-ins; P1/P2 and AuditLog.Read.All may be required.'

$SignInColumns = @('DisplayName','UserPrincipalName','UserType','AccountEnabled','LicenceCount','LastSuccessfulSignInDateTime','ActivityStatus')

# Filter member accounts by the configured inactivity interval.
Invoke-AuditReport -Name 'EntraInactiveMembers' -Columns $SignInColumns -Skip:$GraphSkip -DependsOn 'EntraSignInActivity' -Query {
    $script:SignIns | Where-Object { $_.UserType -eq 'Member' -and $_.ActivityStatus -eq 'Inactive' }
} -Notes "Successful sign-in at least $InactiveDays days ago; no timestamp means Unknown, not inactive."

# Find licensed inactive members for potential licence optimization, not automatic removal.
Invoke-AuditReport -Name 'EntraInactiveLicensedMembers' -Columns $SignInColumns -Skip:$GraphSkip -DependsOn 'EntraSignInActivity' -Query {
    $script:SignIns | Where-Object { $_.UserType -eq 'Member' -and $_.ActivityStatus -eq 'Inactive' -and $_.LicenceCount -gt 0 }
} -Notes 'Candidates for licence review; confirm business and retention requirements first.'

# Find guest accounts with a known successful sign-in older than the cutoff.
Invoke-AuditReport -Name 'EntraInactiveGuests' -Columns $SignInColumns -Skip:$GraphSkip -DependsOn 'EntraSignInActivity' -Query {
    $script:SignIns | Where-Object { $_.UserType -eq 'Guest' -and $_.ActivityStatus -eq 'Inactive' }
}

# Separate missing/unknown activity to prevent unsupported inactivity conclusions.
Invoke-AuditReport -Name 'EntraUnknownSignInActivity' -Columns $SignInColumns -Skip:$GraphSkip -DependsOn 'EntraSignInActivity' -Query {
    $script:SignIns | Where-Object ActivityStatus -eq 'Unknown'
} -Notes 'Missing/invalid activity data; do not assume the account was never used.'

# Retrieve MFA registration and capability; registration status is not a measure
# of Conditional Access enforcement. Disabled accounts are not covered by this report.
Invoke-AuditReport -Name 'EntraMFARegistration' -Columns @(
    'Id','DisplayName','UserPrincipalName','IsMfaRegistered','IsMfaCapable','MethodsRegistered'
) -Skip:$GraphSkip -Query {
    $script:MfaRegistration = @(
        Get-GraphCollection 'https://graph.microsoft.com/v1.0/reports/authenticationMethods/userRegistrationDetails' |
            Select-Object Id, @{n='DisplayName';e={$_.userDisplayName}}, UserPrincipalName,
            IsMfaRegistered, IsMfaCapable, @{n='MethodsRegistered';e={@($_.methodsRegistered) -join '; '}}
    )
    $script:MfaRegistration
} -Notes 'Registration status is not MFA enforcement. Disabled accounts are not covered by this Graph report.'

# Report explicitly unregistered accounts from the cached MFA report.
Invoke-AuditReport -Name 'EntraUsersWithoutMFARegistration' -Columns @(
    'Id','DisplayName','UserPrincipalName','IsMfaRegistered','IsMfaCapable','MethodsRegistered'
) -Skip:$GraphSkip -DependsOn 'EntraMFARegistration' -Query {
    $script:MfaRegistration | Where-Object IsMfaRegistered -eq $false
} -Notes 'Users explicitly reported as not MFA-registered; not proof that MFA policy is disabled.'

# Export subscription SKU totals and enabled-minus-consumed capacity. This is
# an allocation indicator, not a financial or billing calculation.
Invoke-AuditReport -Name 'EntraLicenceInventory' -Columns @(
    'SkuId','SkuPartNumber','CapabilityStatus','EnabledUnits','ConsumedUnits','EnabledMinusConsumed'
) -Skip:$GraphSkip -Query {
    foreach ($Sku in (Get-GraphCollection 'https://graph.microsoft.com/v1.0/subscribedSkus')) {
        [pscustomobject]@{
            SkuId=$Sku.skuId; SkuPartNumber=$Sku.skuPartNumber; CapabilityStatus=$Sku.capabilityStatus
            EnabledUnits=$Sku.prepaidUnits.enabled; ConsumedUnits=$Sku.consumedUnits
            EnabledMinusConsumed=([int]$Sku.prepaidUnits.enabled - [int]$Sku.consumedUnits)
        }
    }
} -Notes 'Enabled minus consumed is an inventory metric, not a billing estimate.'

# Normalize user-to-SKU assignments to one row per licence relationship.
Invoke-AuditReport -Name 'EntraUserLicenceAssignments' -Columns @(
    'DisplayName','UserPrincipalName','UserType','SkuId'
) -Skip:$GraphSkip -DependsOn 'EntraUserInventory' -Query {
    foreach ($User in $script:EntraUsers) {
        foreach ($Licence in $User.assignedLicenses) {
            if ($Licence) {
                [pscustomobject]@{DisplayName=$User.displayName;UserPrincipalName=$User.userPrincipalName;UserType=$User.userType;SkuId=$Licence.skuId}
            }
        }
    }
} -Notes 'One row per assigned SKU; match SkuId against EntraLicenceInventory.csv.'

# Inventory devices and approximate Entra sign-in activity; it is not Intune check-in.
Invoke-AuditReport -Name 'EntraDevices' -Columns @(
    'Id','DeviceId','DisplayName','OperatingSystem','OperatingSystemVersion','AccountEnabled','ApproximateLastSignInDateTime','ActivityStatus'
) -Skip:$GraphSkip -Query {
    $script:Devices = @(
    foreach ($Device in (Get-GraphCollection 'https://graph.microsoft.com/v1.0/devices?$select=id,deviceId,displayName,operatingSystem,operatingSystemVersion,accountEnabled,approximateLastSignInDateTime')) {
        [pscustomobject]@{
            Id=$Device.id; DeviceId=$Device.deviceId; DisplayName=$Device.displayName
            OperatingSystem=$Device.operatingSystem; OperatingSystemVersion=$Device.operatingSystemVersion
            AccountEnabled=$Device.accountEnabled; ApproximateLastSignInDateTime=$Device.approximateLastSignInDateTime
            ActivityStatus=Get-ActivityStatus $Device.approximateLastSignInDateTime
        }
    }
    )
    $script:Devices
} -Notes 'Approximate Entra activity, not Intune last check-in. Unknown is not inactive.'

# Filter the cached device report without repeating the directory request.
Invoke-AuditReport -Name 'EntraInactiveDevices' -Columns @(
    'Id','DeviceId','DisplayName','OperatingSystem','OperatingSystemVersion','AccountEnabled','ApproximateLastSignInDateTime','ActivityStatus'
) -Skip:$GraphSkip -DependsOn 'EntraDevices' -Query {
    $script:Devices | Where-Object ActivityStatus -eq 'Inactive'
} -Notes 'Approximate device activity threshold; verify in Intune before making changes.'

# Fetch and cache group attributes for subsequent owner and role checks.
Invoke-AuditReport -Name 'EntraGroups' -Columns @(
    'Id','DisplayName','Mail','GroupTypes','SecurityEnabled','MailEnabled'
) -Skip:$GraphSkip -Query {
    $script:EntraGroups = @(Get-GraphCollection 'https://graph.microsoft.com/v1.0/groups?$select=id,displayName,mail,groupTypes,securityEnabled,mailEnabled')
    $script:EntraGroups | Select-Object Id,DisplayName,Mail,
        @{n='GroupTypes';e={@($_.groupTypes) -join '; '}}, SecurityEnabled,MailEnabled
}

# Flag groups for which no owner was returned; a failed owner lookup is logged
# and must not be interpreted as proof that a group is ownerless.
Invoke-AuditReport -Name 'EntraGroupsWithoutReturnedOwners' -Columns @(
    'Id','DisplayName','Mail','GroupTypes'
) -Skip:($GraphSkip -or $Quick) -DependsOn 'EntraGroups' -Query {
    foreach ($Group in $script:EntraGroups) {
        try {
            $Owners = @(Get-GraphCollection "https://graph.microsoft.com/v1.0/groups/$($Group.id)/owners")
            if ($Owners.Count -eq 0) {
                [pscustomobject]@{Id=$Group.id;DisplayName=$Group.displayName;Mail=$Group.mail;GroupTypes=@($Group.groupTypes) -join '; '}
            }
        }
        catch { Add-AuditIssue 'EntraGroupsWithoutReturnedOwners' $Group.id $_.Exception.Message }
    }
} -Notes 'No owners returned by Graph; verify ownership, including service principals, before action.'

# Map role definition IDs and known user/group principal IDs to readable names.
# Unresolved principals remain visible; PIM eligibility and transitive access are not expanded.
Invoke-AuditReport -Name 'EntraAdministratorRoleAssignments' -Columns @(
    'AssignmentId','RoleName','RoleDefinitionId','PrincipalId','PrincipalName','PrincipalKind','DirectoryScopeId','AppScopeId'
) -Skip:$GraphSkip -Query {
    $Roles = @{}
    foreach ($Role in (Get-GraphCollection 'https://graph.microsoft.com/v1.0/roleManagement/directory/roleDefinitions?$select=id,displayName')) {
        $Roles[[string]$Role.id] = $Role.displayName
    }
    $Principals = @{}
    foreach ($User in $script:EntraUsers) {
        $Principals[[string]$User.id] = @{Name=$User.userPrincipalName;Kind='User'}
    }
    foreach ($Group in $script:EntraGroups) {
        $Principals[[string]$Group.id] = @{Name=$Group.displayName;Kind='Group'}
    }
    foreach ($Assignment in (Get-GraphCollection 'https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignments')) {
        $Principal = $Principals[[string]$Assignment.principalId]
        $Kind = 'Unresolved'
        if ($Principal) { $Kind = $Principal.Kind }
        [pscustomobject]@{
            AssignmentId=$Assignment.id; RoleName=$Roles[[string]$Assignment.roleDefinitionId]
            RoleDefinitionId=$Assignment.roleDefinitionId; PrincipalId=$Assignment.principalId
            PrincipalName=$Principal.Name; PrincipalKind=$Kind
            DirectoryScopeId=$Assignment.directoryScopeId; AppScopeId=$Assignment.appScopeId
        }
    }
} -Notes 'Active directory role assignments; group membership and PIM eligibility are not expanded.'

# ---------------------------------------------------------------------------
# Consolidated output
# ---------------------------------------------------------------------------

# Save machine-readable run status, issues and metadata after all checks.
# The summary is the starting point for interpreting detailed report exports.
Save-Csv -Name 'AuditSummary' -Rows @($script:Summary.ToArray()) -Columns @('Report','Status','Count','Notes')
Save-Csv -Name 'AuditErrors' -Rows @($script:Issues.ToArray()) -Columns @('Report','Target','Error')

$Metadata = [pscustomobject]@{
    TenantId=$TenantId; GeneratedUtc=[DateTimeOffset]::UtcNow.ToString('o')
    InactiveDays=$InactiveDays; QuickMode=[bool]$Quick; EntraRequested=[bool]$IncludeEntra
    EntraConnected=$GraphReady; ReportCount=$script:Summary.Count; ErrorCount=$script:Issues.Count
}
Save-Csv -Name 'AuditMetadata' -Rows @($Metadata) -Columns @(
    'TenantId','GeneratedUtc','InactiveDays','QuickMode','EntraRequested','EntraConnected','ReportCount','ErrorCount'
)

Write-Host "`n=== Microsoft 365 Audit Summary ===" -ForegroundColor Cyan
$script:Summary | Select-Object Report,Status,Count | Format-Table -AutoSize | Out-Host
Write-Host "Reports saved to: $script:RunDirectory" -ForegroundColor Green
if ($script:Issues.Count -gt 0) {
    Write-Warning 'Some checks failed or are partial. Review AuditSummary.csv and AuditErrors.csv.'
}
Write-Host 'Read-only audit complete.' -ForegroundColor Green
