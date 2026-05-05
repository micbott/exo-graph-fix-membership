#Requires -Modules Microsoft.Graph.Groups, Microsoft.Graph.Users, ExchangeOnlineManagement

function AnalyzeAndFixGroupMembership {
<#
.SYNOPSIS
    Audits and optionally reconciles Microsoft 365 Group membership between Entra/Graph and Exchange Online.

.DESCRIPTION
    Pulls Graph members/owners and EXO members/subscribers for a Microsoft 365 Group and computes
    set-math deltas using LINQ to identify discrepancies between the two views:

      - EXO members not in Graph (split into "also subscribers" vs "not subscribers")
      - Graph members not in EXO
      - EXO subscribers not in Graph (and not EXO members)
      - EXO members lacking inbox subscription
      - EXO members with NULL ExternalDirectoryObjectId (Exchange-only objects)

    Counts are printed to the host along with a reconciliation matrix. Eleven base CSV reports
    are exported, plus five classification reports when a -DoFix* switch is set. All are
    written to the current directory using the prefix pattern:
        GrpAudit_<GroupName>_<yyyyMMdd_HHmmss>_*.csv

    Three opt-in remediation switches can mutate state. None run by default. Each operates only
    on the rows surfaced by the audit.

.PARAMETER GroupPrimarySmtpAddress
    Primary SMTP address of the Microsoft 365 Group. The script does not infer group
    identity from display name or alias; provide the complete group email address so
    Graph and Exchange Online resolve the same object.

.PARAMETER DoFixAddMissingAsMembers
    For each EXO-only member CLASSIFIED as a directory user (bucket: Resolvable), adds the
    user as a Graph member via New-MgGroupMemberByRef. Closes the EXO -> Graph delta.
    Non-user directory objects (contacts, groups, devices) are NEVER added.

.PARAMETER DoFixRemoveUnresolvableEXOOnly
    For each EXO-only member CLASSIFIED as Orphan (no live directory object, not in the
    directory recycle bin, no SMTP/UPN/proxyAddresses match), removes the EXO membership
    link via Remove-UnifiedGroupLinks -LinkType Members. Non-user directory objects
    (mail contacts, nested groups, devices) and soft-deleted users are NEVER removed.

.PARAMETER DoFixSubscribeMembersNotSubscribed
    For each EXO member without an inbox subscription, adds a Subscribers link via
    Add-UnifiedGroupLinks -LinkType Subscribers. Affects both EXO-only and EXO ∩ Graph members.

.EXAMPLE
    AnalyzeAndFixGroupMembership -GroupPrimarySmtpAddress 'ctao-it@cta-observatory.org'

    Audit-only run for the 'ctao-it@cta-observatory.org' group. Prints counts, the
    reconciliation matrix, and writes CSVs to the current directory. No state is changed.

.EXAMPLE
    AnalyzeAndFixGroupMembership -GroupPrimarySmtpAddress 'ctao-it@cta-observatory.org' -DoFixSubscribeMembersNotSubscribed

    Audits the group and subscribes any EXO members lacking an inbox subscription.

.EXAMPLE
    AnalyzeAndFixGroupMembership -GroupPrimarySmtpAddress 'ctao-it@cta-observatory.org' -DoFixAddMissingAsMembers -DoFixRemoveUnresolvableEXOOnly

    Audits the group and reconciles EXO-only members against Graph: resolvable users are
    promoted to Graph members; unresolvable links are removed from EXO.

.INPUTS
    None. The function does not accept pipeline input.

.OUTPUTS
    None. Results are written to the host and to CSV files in the current directory.

.NOTES
    Required Graph scopes : Group.ReadWrite.All, Directory.Read.All
    Required EXO role     : Recipient/Group management for Add-/Remove-UnifiedGroupLinks
    Connections           : Reuses existing Graph and Exchange Online sessions when present.
                            Connects only missing contexts, and disconnects only sessions
                            opened by this function.

    Classification of EXO-only members (when a -DoFix* switch is set) routes each row into:
      Resolvable    : directory user found via EDOI or SMTP/UPN/proxyAddresses
      NonUser       : directory object exists but is a contact/group/device (never modified)
      SoftDeleted   : user is in the directory recycle bin (never modified)
      Unknown       : a Graph lookup failed for non-404 reasons (auth/throttle/5xx/network).
                      Never auto-modified — investigate _Classification_UnknownLookups.csv
                      and re-run before applying -DoFixRemoveUnresolvableEXOOnly.
      Orphan        : confirmed 404 on EDOI AND no SMTP match (only bucket eligible for removal)

    Null-EDOI rows are also classified by SMTP fallback.
#>
    param(
        [Parameter(Mandatory=$true)]
        [ValidateNotNullOrEmpty()]
        [ValidatePattern('^[^@\s]+@[^@\s]+\.[^@\s]+$')]
        [string]$GroupPrimarySmtpAddress,
        [switch]$DoFixAddMissingAsMembers,          # Adds EXO-only resolvable users to Graph
        [switch]$DoFixRemoveUnresolvableEXOOnly,    # Removes EXO-only entries that don't exist in AAD
        [switch]$DoFixSubscribeMembersNotSubscribed # NEW: Subscribes EXO members who aren't subscribed
    )

    #$ErrorActionPreference = 'Stop'
    # Set-PSDebug -off # -trace 1 Enable PowerShell script tracing; use Set-PSDebug -Off to disable
    function Connect-Contexts {
        $state = [pscustomobject]@{
            GraphConnectedBefore    = $false
            ExchangeConnectedBefore = $false
            GraphOpenedByScript     = $false
            ExchangeOpenedByScript  = $false
        }

        try {
            $graphContext = Get-MgContext -ErrorAction SilentlyContinue
            if ($graphContext) {
                $state.GraphConnectedBefore = $true
                Write-Host "Microsoft Graph already connected; reusing existing context." -ForegroundColor Cyan
            } else {
                Write-Host "Connecting to Microsoft Graph (scopes: Group.ReadWrite.All, Directory.Read.All)..." -ForegroundColor Cyan
                Connect-MgGraph -Scopes "Group.ReadWrite.All","Directory.Read.All" -ErrorAction Stop | Out-Null
                $state.GraphOpenedByScript = $true
            }

            $exoConnected = $false
            try {
                $exoConnections = @(Get-ConnectionInformation -ErrorAction SilentlyContinue)
                $exoConnected = [bool]($exoConnections | Where-Object { $_.State -eq 'Connected' } | Select-Object -First 1)
            } catch {
                $exoConnected = $false
            }

            if ($exoConnected) {
                $state.ExchangeConnectedBefore = $true
                Write-Host "Exchange Online already connected; reusing existing context." -ForegroundColor Cyan
            } else {
                Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
                Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop | Out-Null
                $state.ExchangeOpenedByScript = $true
            }

            return $state
        }
        catch {
            Write-Host "Failed to connect to required services: $($_.Exception.Message)" -ForegroundColor Red
            if ($state.ExchangeOpenedByScript) {
                try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch {}
            }
            if ($state.GraphOpenedByScript) {
                try { Disconnect-MgGraph -ErrorAction SilentlyContinue } catch {}
            }
            throw
        }
    }

    function Resolve-GroupIds {
        param(
            [Parameter(Mandatory)]
            [ValidateNotNullOrEmpty()]
            [ValidatePattern('^[^@\s]+@[^@\s]+\.[^@\s]+$')]
            [string]$PrimarySmtpAddress
        )

        $escapedAddress = $PrimarySmtpAddress.Replace("'","''")

        $groups = @(
            Get-MgGroup -Filter "mail eq '$escapedAddress'" -ConsistencyLevel eventual -Top 2 -ErrorAction Stop
        )

        if ($groups.Count -eq 0) {
            throw "Failed to resolve group with primary SMTP address '$PrimarySmtpAddress' in Graph."
        }

        if ($groups.Count -gt 1) {
            $matches = $groups | ForEach-Object {
                "{0} <{1}> ({2})" -f $_.DisplayName, $_.Mail, $_.Id
            }
            throw "Multiple Graph groups found with primary SMTP address '$PrimarySmtpAddress': $($matches -join '; ')"
        }

        [pscustomobject]@{
            GroupId     = $groups[0].Id
            DisplayName = $groups[0].DisplayName
            Mail        = $groups[0].Mail
        }
    }

    function Get-GraphMembers {
        param([string]$GroupId)
        Get-MgGroupMember -GroupId $GroupId -All |
        ForEach-Object {
            [pscustomobject]@{
                Id             = $_.Id
                DisplayName    = $_.DisplayName
                Mail           = $_.Mail
                UPN            = $_.UserPrincipalName
                ODataType      = $_.AdditionalProperties.'@odata.type'
                AccountEnabled = $_.AccountEnabled
            }
        }
    }

    function Get-GraphOwners {
        param([string]$GroupId)
        Get-MgGroupOwner -GroupId $GroupId -All |
        ForEach-Object {
            [pscustomobject]@{
                Id          = $_.Id
                DisplayName = $_.DisplayName
                Mail        = $_.Mail
                UPN         = $_.UserPrincipalName
                ODataType   = $_.AdditionalProperties.'@odata.type'
            }
        }
    }

    function Get-EXOLinks {
        param(
            [Parameter(Mandatory=$true)]
            [ValidateNotNullOrEmpty()]
            [string]$Identity,
            
            [Parameter(Mandatory=$true)]
            [ValidateSet('Members', 'Subscribers', 'Owners')]
            [string]$LinkType
        )
        
        Get-UnifiedGroupLinks -Identity $Identity -LinkType $LinkType -ResultSize Unlimited |
        Select-Object @{n='Id';e={$_.ExternalDirectoryObjectId}},
                        Name, PrimarySmtpAddress, RecipientType, RecipientTypeDetails
    }

    function Export-Report {
        param([string]$Path,[object]$Data)
        if ($null -eq $Data) { $Data = @() }  # Null guard so Export-Csv doesn't choke
        $Data | Export-Csv -Path $Path -NoTypeInformation -Encoding UTF8
        Write-Host "Exported: $Path" -ForegroundColor Yellow
    }

    # Extract HTTP status code from a Graph SDK error. Returns $null if undeterminable
    # (which callers MUST treat as inconclusive — never as 404).
    function Get-HttpStatusFromError {
        param([System.Management.Automation.ErrorRecord]$ErrorRecord)
        $ex = $ErrorRecord.Exception
        while ($ex) {
            try {
                if ($ex.Response -and $ex.Response.StatusCode) {
                    return [int]$ex.Response.StatusCode
                }
            } catch {}
            $ex = $ex.InnerException
        }
        # Last-resort message inspection (Invoke-MgGraphRequest sometimes wraps without Response)
        $msg = [string]$ErrorRecord.Exception.Message
        if ($msg -match '\bStatus[:\s]+(\d{3})\b' -or $msg -match '\b(\d{3})\b\s*\(' ) {
            return [int]$Matches[1]
        }
        if ($msg -match '\bNotFound\b' -or $msg -match 'Resource .* does not exist') {
            return 404
        }
        return $null
    }

    $connectionState = $null

    try {
        $connectionState = Connect-Contexts

        $grp = Resolve-GroupIds -PrimarySmtpAddress $GroupPrimarySmtpAddress
        $groupId = $grp.GroupId
        Write-Host "Group: $($grp.DisplayName)  |  Id: $groupId  | Mail: $($grp.Mail)" -ForegroundColor Green

        # --- Pull data sets ---
        Write-Host "Fetching Graph Members/Owners..." -ForegroundColor Cyan
        $graphMembers = Get-GraphMembers -GroupId $groupId
        $graphOwners  = Get-GraphOwners  -GroupId $groupId

        Write-Host "Fetching EXO Members/Subscribers..." -ForegroundColor Cyan
        $exoMembers     = Get-EXOLinks -Identity $GroupPrimarySmtpAddress -LinkType Members
        $exoSubscribers = Get-EXOLinks -Identity $GroupPrimarySmtpAddress -LinkType Subscribers

        # --- Build ID arrays and cast to [string[]] for LINQ ---
        $gmIds         = @($graphMembers.Id     | Where-Object { $_ })
        $goIds         = @($graphOwners.Id      | Where-Object { $_ })
        $exoMemIds     = @($exoMembers.Id       | Where-Object { $_ })
        $exoSubIds     = @($exoSubscribers.Id   | Where-Object { $_ })

        $gmIdsStr      = [string[]]$gmIds
        $goIdsStr      = [string[]]$goIds
        $exoMemIdsStr  = [string[]]$exoMemIds
        $exoSubIdsStr  = [string[]]$exoSubIds

        # --- HashSets for quick lookups in the matrix ---
        $setG  = [System.Collections.Generic.HashSet[string]]::new($gmIdsStr)
        $setM  = [System.Collections.Generic.HashSet[string]]::new($exoMemIdsStr)
        $setS  = [System.Collections.Generic.HashSet[string]]::new($exoSubIdsStr)

        # --- Core deltas (EXO vs Graph) using LINQ ---
        # EXO_Members_NotIn_Graph     : EXO Members     \ Graph Members
        # Graph_Members_NotIn_EXO     : Graph Members   \ EXO Members
        # EXO_Subscribers_NotIn_Graph : EXO Subscribers \ Graph Members
        #   (e.g. external contacts, stale EXO-only links, or objects without a Graph member)
        $EXO_Members_NotIn_Graph = [System.Linq.Enumerable]::ToArray(
            [System.Linq.Enumerable]::Except($exoMemIdsStr, $gmIdsStr)
        )
        $Graph_Members_NotIn_EXO = [System.Linq.Enumerable]::ToArray(
            [System.Linq.Enumerable]::Except($gmIdsStr, $exoMemIdsStr)
        )
        $EXO_Subscribers_NotIn_Graph = [System.Linq.Enumerable]::ToArray(
            [System.Linq.Enumerable]::Except($exoSubIdsStr, $gmIdsStr)
        )

        # --- EXO members that lack subscription (EXO-only view) ---
        # These are users who are MEMBERS of the group in Exchange Online,
        # but do NOT have an inbox subscription link (LinkType Subscribers).
        # Computed as: EXO Members \ EXO Subscribers (no Graph involvement here).
        $EXO_Members_NotSubscribed = [System.Linq.Enumerable]::ToArray(
            [System.Linq.Enumerable]::Except($exoMemIdsStr, $exoSubIdsStr)
        )

        # --- Null/empty ExternalDirectoryObjectId (true EXO-only rows) ---
        $exoNullId = $exoMembers | Where-Object { -not $_.Id -or $_.Id -eq "" }

        # --- Reconciliation Matrix (EXO-only members that are not in Graph) ---
        # EXOOnly_Both_MemberAndSubscriber       : EXO-only members who ARE also subscribers in EXO
        # EXOOnly_MemberOnly_NotSubscriber       : EXO-only members who are NOT subscribers in EXO
        # SubscribersOnly_NotInGraph_NotMember   : EXO subscribers that are not EXO members AND not Graph members
        $EXOOnly_Both_MemberAndSubscriber = $EXO_Members_NotIn_Graph | Where-Object { $setS.Contains($_) }
        $EXOOnly_MemberOnly_NotSubscriber = $EXO_Members_NotIn_Graph | Where-Object { -not $setS.Contains($_) }
        $SubscribersOnly_NotInGraph_NotMember = $EXO_Subscribers_NotIn_Graph | Where-Object { -not $setM.Contains($_) }

        # Members present in BOTH EXO and Graph but lacking an EXO subscription.
        # Out of scope for the EXO-only matrix above, but surfaced so the unsubscribed
        # case is visible alongside the EXO/Graph delta breakdown.
        $EXOAndGraph_Members_NotSubscribed = $EXO_Members_NotSubscribed | Where-Object { $setG.Contains($_) }

        # --- Materialize rows for exports ---
        $exoOnlyMembersRows = $exoMembers     | Where-Object { $EXO_Members_NotIn_Graph -contains $_.Id }
        $graphOnlyRows      = $graphMembers   | Where-Object { $Graph_Members_NotIn_EXO -contains $_.Id }
        $subsOnlyRows       = $exoSubscribers | Where-Object { $EXO_Subscribers_NotIn_Graph -contains $_.Id }
        $exoBothRows        = $exoMembers     | Where-Object { $EXOOnly_Both_MemberAndSubscriber -contains $_.Id }
        $exoMemberOnlyRows  = $exoMembers     | Where-Object { $EXOOnly_MemberOnly_NotSubscriber -contains $_.Id }

        # --- Summary to screen ---
        Write-Host ""
        Write-Host "===== COUNTS =====" -ForegroundColor Magenta
        Write-Host ("Graph Members                         : {0}" -f $gmIdsStr.Count)
        Write-Host ("Graph Owners                          : {0}" -f $goIdsStr.Count)
        Write-Host ("EXO Members                           : {0}" -f $exoMemIdsStr.Count)
        Write-Host ("EXO Subscribers                       : {0}" -f $exoSubIdsStr.Count)
        Write-Host ("EXO members NOT in Graph              : {0}" -f $EXO_Members_NotIn_Graph.Count)
        Write-Host ("Graph members NOT in EXO              : {0}" -f $Graph_Members_NotIn_EXO.Count)
        Write-Host ("EXO subscribers NOT in Graph          : {0}" -f $EXO_Subscribers_NotIn_Graph.Count)
        Write-Host ("EXO members NOT subscribed (EXO only) : {0}" -f $EXO_Members_NotSubscribed.Count)
        Write-Host ("EXO members with NULL EDOI            : {0}" -f $exoNullId.Count)

        Write-Host "`n===== RECONCILIATION MATRIX (EXO-only vs Graph) =====" -ForegroundColor Magenta
        Write-Host ("EXO members not in Graph (total)      : {0}" -f $EXO_Members_NotIn_Graph.Count)
        Write-Host (" ├─ also subscribers (EXO)            : {0}" -f $EXOOnly_Both_MemberAndSubscriber.Count)
        Write-Host (" └─ NOT subscribers (EXO)             : {0}" -f $EXOOnly_MemberOnly_NotSubscriber.Count)
        Write-Host ("EXO subscribers not in Graph (not EXO members): {0}" -f $SubscribersOnly_NotInGraph_NotMember.Count)
        Write-Host ("EXO ∩ Graph members NOT subscribed     : {0}" -f @($EXOAndGraph_Members_NotSubscribed).Count)

        # --- Export CSVs to CURRENT DIRECTORY (your pattern) ---
        $safeGroupName = $grp.DisplayName -replace '[\\/:*?"<>|]', '_'  # Sanitize filename
        $prefix  = Join-Path $(Get-Location) ("GrpAudit_{0}_{1:yyyyMMdd_HHmmss}" -f $safeGroupName,(Get-Date))

        Export-Report -Path ($prefix + "_GraphMembers.csv")                         -Data @($graphMembers)
        Export-Report -Path ($prefix + "_GraphOwners.csv")                          -Data @($graphOwners)
        Export-Report -Path ($prefix + "_EXO_Members.csv")                          -Data @($exoMembers)
        Export-Report -Path ($prefix + "_EXO_Subscribers.csv")                      -Data @($exoSubscribers)

        Export-Report -Path ($prefix + "_EXO_Members_NotIn_Graph.csv")              -Data @($exoOnlyMembersRows)
        Export-Report -Path ($prefix + "_Graph_Members_NotIn_EXO.csv")              -Data @($graphOnlyRows)
        Export-Report -Path ($prefix + "_EXO_Subscribers_NotIn_Graph.csv")          -Data @($subsOnlyRows)
        Export-Report -Path ($prefix + "_EXO_Members_NotSubscribed.csv")            -Data @($EXO_Members_NotSubscribed | ForEach-Object { [pscustomobject]@{ Id = $_ } })

        Export-Report -Path ($prefix + "_EXOOnly_Both_MemberAndSubscriber.csv")     -Data @($exoBothRows)
        Export-Report -Path ($prefix + "_EXOOnly_MemberOnly_NotSubscriber.csv")     -Data @($exoMemberOnlyRows)
        Export-Report -Path ($prefix + "_EXO_NullExternalId.csv")                   -Data @($exoNullId)

        # --- Classification: route EXO-only members into typed buckets ---
        # Resolvable    : directory users (eligible for -DoFixAddMissingAsMembers)
        # NonUser       : contacts/groups/devices (NEVER auto-modified)
        # SoftDeleted   : in directory recycle bin (NEVER auto-modified)
        # Unknown       : a Graph lookup failed for non-404 reasons (auth/throttle/5xx/network).
        #                 NEVER auto-modified — operator must investigate before re-running.
        # Orphan        : confirmed 404 on EDOI AND no SMTP match (eligible for -DoFixRemoveUnresolvableEXOOnly)
        $resolvableUsers   = @()
        $nonUserObjects    = @()
        $softDeletedUsers  = @()
        $unknownLookups    = @()
        $orphanLinks       = @()

        if ($DoFixAddMissingAsMembers -or $DoFixRemoveUnresolvableEXOOnly) {
            Write-Host "`n=== Classifying EXO-only members against Graph ===" -ForegroundColor Cyan

            # Include null-EDOI rows so they are classified (and possibly cleaned up) too.
            $rowsToClassify = @($exoOnlyMembersRows) + @($exoNullId) |
                              Sort-Object -Property PrimarySmtpAddress -Unique

            foreach ($row in $rowsToClassify) {
                $bucket       = $null   # 'User' | 'NonUser' | 'SoftDeleted' | 'Unknown' | 'Orphan'
                $objectType   = $null
                $resolvedId   = $null
                $resolvedName = $null

                # 1) EDOI-first: typed answer in one shot.
                #    Only a confirmed 404 falls through to the next check; any other failure
                #    (401/403/429/5xx/network) classifies as Unknown so we never remove a row
                #    we couldn't actually look up.
                if ($row.Id) {
                    try {
                        $obj = Invoke-MgGraphRequest -Method GET -Uri "/v1.0/directoryObjects/$($row.Id)" -ErrorAction Stop
                        $objectType = [string]$obj.'@odata.type'
                        if ($objectType -eq '#microsoft.graph.user') {
                            $bucket       = 'User'
                            $resolvedId   = [string]$obj.id
                            $resolvedName = [string]$obj.displayName
                        } else {
                            $bucket = 'NonUser'   # contact, group, device, etc.
                        }
                    } catch {
                        $status = Get-HttpStatusFromError $_
                        if ($status -ne 404) {
                            $bucket     = 'Unknown'
                            $objectType = "EDOI lookup failed (status=$status): $($_.Exception.Message)"
                        }
                        # status -eq 404 -> fall through to soft-delete check
                    }

                    # 2) Soft-deleted check (only if EDOI lookup returned a 404)
                    if (-not $bucket) {
                        try {
                            $deleted = Invoke-MgGraphRequest -Method GET -Uri "/v1.0/directory/deletedItems/$($row.Id)" -ErrorAction Stop
                            if ($deleted) {
                                $bucket     = 'SoftDeleted'
                                $objectType = [string]$deleted.'@odata.type'
                            }
                        } catch {
                            $status = Get-HttpStatusFromError $_
                            if ($status -ne 404) {
                                $bucket     = 'Unknown'
                                $objectType = "DeletedItems lookup failed (status=$status): $($_.Exception.Message)"
                            }
                            # status -eq 404 -> fall through to SMTP check
                        }
                    }
                }

                # 3) SMTP fallback (covers null-EDOI rows and rows whose EDOI returned 404).
                #    Wrapped so a single throttled query doesn't abort the whole audit.
                if (-not $bucket -and $row.PrimarySmtpAddress) {
                    $smtp = $row.PrimarySmtpAddress.Replace("'","''")
                    try {
                        $u = Get-MgUser -Filter "mail eq '$smtp' or userPrincipalName eq '$smtp' or proxyAddresses/any(p:p eq 'smtp:$smtp' or p eq 'SMTP:$smtp')" `
                                        -ConsistencyLevel eventual -CountVariable _c -All -ErrorAction Stop |
                             Select-Object -First 1
                        if ($u) {
                            $bucket       = 'User'
                            $objectType   = '#microsoft.graph.user'
                            $resolvedId   = $u.Id
                            $resolvedName = $u.DisplayName
                        }
                    } catch {
                        $status = Get-HttpStatusFromError $_
                        if ($status -ne 404) {
                            $bucket     = 'Unknown'
                            $objectType = "SMTP lookup failed (status=$status): $($_.Exception.Message)"
                        }
                        # status -eq 404 (rare for filter queries) -> fall through to Orphan
                    }
                }

                # 4) Confirmed not-found everywhere -> true orphan
                if (-not $bucket) { $bucket = 'Orphan' }

                $entry = [pscustomobject]@{
                    PrimarySmtpAddress   = $row.PrimarySmtpAddress
                    EDOI                 = $row.Id
                    RecipientType        = $row.RecipientType
                    RecipientTypeDetails = $row.RecipientTypeDetails
                    ObjectType           = $objectType
                    GraphResolvedId      = $resolvedId
                    GraphDisplayName     = $resolvedName
                }

                switch ($bucket) {
                    'User'        { $resolvableUsers  += $entry }
                    'NonUser'     { $nonUserObjects   += $entry }
                    'SoftDeleted' { $softDeletedUsers += $entry }
                    'Unknown'     { $unknownLookups   += $entry }
                    'Orphan'      { $orphanLinks      += $entry }
                }
            }

            Write-Host ("  Resolvable users : {0}" -f $resolvableUsers.Count)
            Write-Host ("  Non-user objects : {0}  (contacts/groups/devices - will NOT be removed)" -f $nonUserObjects.Count)
            Write-Host ("  Soft-deleted     : {0}  (in directory recycle bin - will NOT be removed)" -f $softDeletedUsers.Count)
            if ($unknownLookups.Count -gt 0) {
                Write-Host ("  Unknown          : {0}  (lookup error - will NOT be removed; investigate before re-running)" -f $unknownLookups.Count) -ForegroundColor Yellow
            } else {
                Write-Host ("  Unknown          : 0")
            }
            Write-Host ("  Orphan links     : {0}  (confirmed 404 - eligible for removal)" -f $orphanLinks.Count)

            # Per-bucket CSVs for review
            Export-Report -Path ($prefix + "_Classification_ResolvableUsers.csv")  -Data @($resolvableUsers)
            Export-Report -Path ($prefix + "_Classification_NonUserObjects.csv")   -Data @($nonUserObjects)
            Export-Report -Path ($prefix + "_Classification_SoftDeletedUsers.csv") -Data @($softDeletedUsers)
            Export-Report -Path ($prefix + "_Classification_UnknownLookups.csv")   -Data @($unknownLookups)
            Export-Report -Path ($prefix + "_Classification_OrphanLinks.csv")      -Data @($orphanLinks)
        }

        # --- Optional FIX: promote classified-as-User EXO-only rows to Graph members ---
        if ($DoFixAddMissingAsMembers) {
            Write-Host "`n=== FIX: Adding resolvable EXO-only users as Graph members ===" -ForegroundColor Cyan

            foreach ($t in $resolvableUsers) {
                try {
                    $refBody = @{ "@odata.id" = "https://graph.microsoft.com/v1.0/directoryObjects/$($t.GraphResolvedId)" }
                    Write-Host ("Adding member {0} ({1})..." -f $t.GraphDisplayName,$t.PrimarySmtpAddress)
                    New-MgGroupMemberByRef -GroupId $groupId -BodyParameter $refBody -ErrorAction Stop | Out-Null
                } catch {
                    Write-Host ("Failed to add {0}: {1}" -f $t.PrimarySmtpAddress,$_.Exception.Message) -ForegroundColor Yellow
                }
            }
        }

        # --- Optional FIX: remove ORPHAN EXO-only links (no directory object at all) ---
        if ($DoFixRemoveUnresolvableEXOOnly) {
            Write-Host "`n=== FIX: Removing orphan EXO-only links (no directory match) ===" -ForegroundColor Cyan

            foreach ($r in $orphanLinks) {
                try {
                    if ($r.PrimarySmtpAddress) {
                        Write-Host ("Removing EXO member link for {0} (orphan)..." -f $r.PrimarySmtpAddress)
                        Remove-UnifiedGroupLinks -Identity $GroupPrimarySmtpAddress -LinkType Members -Links $r.PrimarySmtpAddress -Confirm:$false -ErrorAction Stop
                    } else {
                        Write-Host ("Skipping orphan with no SMTP (EDOI={0})" -f $r.EDOI) -ForegroundColor DarkYellow
                    }
                } catch {
                    Write-Host ("Failed to remove {0}: {1}" -f $r.PrimarySmtpAddress,$_.Exception.Message) -ForegroundColor Yellow
                }
            }
        }

        # --- NEW FIX: subscribe EXO members who aren't subscribed ---
        if ($DoFixSubscribeMembersNotSubscribed) {
            Write-Host "`n=== FIX: Subscribing EXO members lacking subscription ===" -ForegroundColor Cyan

            # Map EXO member IDs -> PrimarySmtpAddress, filter only those not subscribed
            $notSubRows = $exoMembers | Where-Object { $EXO_Members_NotSubscribed -contains $_.Id -and $_.PrimarySmtpAddress }

            foreach ($row in $notSubRows) {
                try {
                    Write-Host ("Subscribing {0}..." -f $row.PrimarySmtpAddress)
                    Add-UnifiedGroupLinks -Identity $GroupPrimarySmtpAddress -LinkType Subscribers -Links $row.PrimarySmtpAddress -ErrorAction Stop
                } catch {
                    Write-Host ("Failed to subscribe {0}: {1}" -f $row.PrimarySmtpAddress,$_.Exception.Message) -ForegroundColor Yellow
                }
            }
        }

        Write-Host "`nDone. Review the matrix and CSVs in the CURRENT folder." -ForegroundColor Green
        Write-Host ("Prefix: {0}" -f $prefix) -ForegroundColor Green

    } catch {
        Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
        throw
    } finally {
        Write-Host "Disconnecting sessions opened by this function..." -ForegroundColor Cyan
        if ($connectionState -and $connectionState.ExchangeOpenedByScript) {
            try { Disconnect-ExchangeOnline -Confirm:$false } catch {}
        }
        if ($connectionState -and $connectionState.GraphOpenedByScript) {
            try { Disconnect-MgGraph } catch {}
        }
    } 
}
