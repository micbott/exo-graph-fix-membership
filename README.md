# Microsoft 365 Group Membership Reconciliation

Audit and optionally reconcile Microsoft 365 Group membership discrepancies between Microsoft Graph/Entra ID and Exchange Online.

The repository contains a single PowerShell function, `AnalyzeAndFixGroupMembership`, implemented in [`analyzeandfixgroupmembership.ps1`](./analyzeandfixgroupmembership.ps1). By default it only audits a group, prints a reconciliation summary, and exports CSV reports. Remediation is opt-in through explicit `-DoFix*` switches.

## What It Checks

For a given Microsoft 365 Group primary SMTP address, the script compares:

- Graph members and owners
- Exchange Online members
- Exchange Online subscribers

It reports the main mismatch classes:

- EXO members not present as Graph members
- Graph members not present as EXO members
- EXO subscribers not present as Graph members
- EXO members that are not subscribed
- EXO members with a null `ExternalDirectoryObjectId`
- EXO-only members split into member/subscriber reconciliation buckets

When remediation switches are used, EXO-only members are classified before any changes are made:

- `Resolvable`: live directory users eligible to be added as Graph members
- `NonUser`: contacts, groups, devices, and other non-user directory objects; never modified
- `SoftDeleted`: users in the directory recycle bin; never modified
- `Unknown`: lookup errors such as auth, throttling, service, or network failures; never modified
- `Orphan`: confirmed missing from live and deleted directory lookups, and no SMTP fallback match; eligible for EXO link removal

## Prerequisites

- PowerShell 7 or Windows PowerShell
- Microsoft Graph PowerShell modules:
  - `Microsoft.Graph.Groups`
  - `Microsoft.Graph.Users`
- Exchange Online PowerShell module:
  - `ExchangeOnlineManagement`
- Microsoft Graph consent for:
  - `Group.ReadWrite.All`
  - `Directory.Read.All`
- Exchange Online permissions that allow group recipient management, including `Add-UnifiedGroupLinks` and `Remove-UnifiedGroupLinks`

Install the required modules if they are not already available:

```powershell
Install-Module Microsoft.Graph.Groups, Microsoft.Graph.Users, ExchangeOnlineManagement -Scope CurrentUser
```

## Usage

Dot-source the script to load the function:

```powershell
. ./analyzeandfixgroupmembership.ps1
```

Run an audit-only pass:

```powershell
AnalyzeAndFixGroupMembership -GroupPrimarySmtpAddress 'group@example.org'
```

The script reuses existing Microsoft Graph and Exchange Online sessions when present. If either service is not connected, it opens the missing connection and disconnects only the sessions it opened.

## Remediation Switches

No changes are made unless one or more of these switches is supplied.

### Add EXO-only users to Graph

```powershell
AnalyzeAndFixGroupMembership `
  -GroupPrimarySmtpAddress 'group@example.org' `
  -DoFixAddMissingAsMembers
```

Adds EXO-only members classified as live directory users to the Graph group membership via `New-MgGroupMemberByRef`.

### Remove orphan EXO member links

```powershell
AnalyzeAndFixGroupMembership `
  -GroupPrimarySmtpAddress 'group@example.org' `
  -DoFixRemoveUnresolvableEXOOnly
```

Removes only EXO-only member links classified as `Orphan` via `Remove-UnifiedGroupLinks -LinkType Members`.

The script does not remove non-user objects, soft-deleted users, or rows whose Graph lookup result is unknown.

### Subscribe members that are not subscribed

```powershell
AnalyzeAndFixGroupMembership `
  -GroupPrimarySmtpAddress 'group@example.org' `
  -DoFixSubscribeMembersNotSubscribed
```

Adds missing subscriber links for EXO members via `Add-UnifiedGroupLinks -LinkType Subscribers`.

### Combined reconciliation

```powershell
AnalyzeAndFixGroupMembership `
  -GroupPrimarySmtpAddress 'group@example.org' `
  -DoFixAddMissingAsMembers `
  -DoFixRemoveUnresolvableEXOOnly
```

A practical workflow is to run audit-only first, review the generated CSVs, and then run only the remediation switches you intend to apply.

## Output Files

CSV reports are written to the current directory with this prefix:

```text
GrpAudit_<GroupDisplayName>_<yyyyMMdd_HHmmss>_*.csv
```

Base reports include:

- `GraphMembers.csv`
- `GraphOwners.csv`
- `EXO_Members.csv`
- `EXO_Subscribers.csv`
- `EXO_Members_NotIn_Graph.csv`
- `Graph_Members_NotIn_EXO.csv`
- `EXO_Subscribers_NotIn_Graph.csv`
- `EXO_Members_NotSubscribed.csv`
- `EXOOnly_Both_MemberAndSubscriber.csv`
- `EXOOnly_MemberOnly_NotSubscriber.csv`
- `EXO_NullExternalId.csv`

When classification runs, these additional reports are exported:

- `Classification_ResolvableUsers.csv`
- `Classification_NonUserObjects.csv`
- `Classification_SoftDeletedUsers.csv`
- `Classification_UnknownLookups.csv`
- `Classification_OrphanLinks.csv`

## Safety Notes

- The default command is audit-only.
- The function requires a full group primary SMTP address and does not infer group identity from display name or alias.
- Rows classified as `Unknown` are intentionally not modified. Review `Classification_UnknownLookups.csv`, resolve the underlying lookup issue, and rerun before removing EXO-only links.
- Run the script from the directory where you want the CSV reports to be created.
