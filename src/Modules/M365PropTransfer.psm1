#Requires -Version 7.2

<#
.SYNOPSIS
    Core module for M365 User Property Transfer.
.DESCRIPTION
    Provides 3-phase safe M365 user property handover:
      Phase 1: Read-only discovery & manifest generation (Invoke-M365UserDiscovery)
      Phase 2: Pre-flight validation & SharedWithMe notice preview (Invoke-M365PreFlightCheck, New-M365SharedWithMeNotice)
      Phase 3: Idempotent, resumable execution & verification (Invoke-M365PropertyTransfer, Send-M365SharedWithMeNotice, Invoke-M365TransferVerification)
#>

#region State Helpers

function Get-M365TransferState {
    param([string]$StatePath)

    if ($StatePath -and (Test-Path $StatePath)) {
        $raw = Get-Content -Path $StatePath -Raw | ConvertFrom-Json -AsHashtable
        if (-not $raw.ContainsKey('completedActions')) { $raw['completedActions'] = @{} }
        if (-not $raw.ContainsKey('history')) { $raw['history'] = @() }
        return $raw
    }

    return @{
        schemaVersion    = '1.0'
        createdAt        = (Get-Date).ToString('o')
        updatedAt        = (Get-Date).ToString('o')
        completedActions = @{}
        history          = @()
    }
}

function Save-M365TransferState {
    param(
        [hashtable]$State,
        [string]$StatePath
    )

    if (-not $StatePath) { return }
    $State['updatedAt'] = (Get-Date).ToString('o')
    $dir = Split-Path -Path $StatePath -Parent
    if ($dir -and -not (Test-Path $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    $State | ConvertTo-Json -Depth 10 | Set-Content -Path $StatePath -Encoding UTF8
}

function Add-M365StateEntry {
    param(
        [hashtable]$State,
        [string]$ActionKey,
        [ValidateSet('Completed', 'Skipped', 'Failed', 'WhatIf')]
        [string]$Status,
        [string]$Details = ''
    )

    $entry = @{
        actionKey = $ActionKey
        status    = $Status
        details   = $Details
        timestamp = (Get-Date).ToString('o')
    }
    $State['history'] += $entry
    if ($Status -eq 'Completed') {
        $State['completedActions'][$ActionKey] = $entry
    }
}

#endregion

#region Connection & Discovery (Phase 1)

function Connect-M365TransferSession {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateSet('SoloAdmin', 'CorporateAdmin')]
        [string]$Mode,

        [string]$TenantId,
        [string]$ClientId,
        [string]$CertificateThumbprint,
        [switch]$UseDeviceCode,
        [switch]$ForceReauth,
        [switch]$IncludeExchange
    )

    $scopes = @(
        'User.Read.All',
        'Group.ReadWrite.All',
        'Files.Read.All',
        'Sites.Read.All',
        'Mail.Send',
        'Chat.ReadWrite',
        'Directory.Read.All'
    )

    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
        throw "Microsoft.Graph.Authentication module is not installed. Run: Install-Module Microsoft.Graph -Scope CurrentUser"
    }

    if ($Mode -eq 'CorporateAdmin' -and $ClientId -and $CertificateThumbprint -and $TenantId) {
        Write-Host "Connecting via App-Only certificate auth (CorporateAdmin)..." -ForegroundColor Cyan
        Connect-MgGraph -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint -NoWelcome
    }
    else {
        $connectParams = @{ Scopes = $scopes; NoWelcome = $true }
        if ($TenantId) { $connectParams['TenantId'] = $TenantId }
        if ($UseDeviceCode) { $connectParams['UseDeviceCode'] = $true }
        if ($ForceReauth) { $connectParams['ContextScope'] = 'Process' }
        Write-Host "Connecting to Microsoft Graph ($Mode)..." -ForegroundColor Cyan
        Connect-MgGraph @connectParams
    }

    if ($IncludeExchange) {
        if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
            Write-Warning "ExchangeOnlineManagement module not installed. Skipping Exchange connection."
        }
        else {
            Connect-ExchangeOnline -ShowBanner:$false
        }
    }
}

function Invoke-M365UserDiscovery {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateSet('SoloAdmin', 'CorporateAdmin')]
        [string]$Mode,

        [Parameter(Mandatory)]
        [string]$SourceUser,

        [Parameter(Mandatory)]
        [string[]]$TargetUsers,

        [string]$OutputPath = ".\output\transfer-manifest.json",

        [switch]$IncludeExternalShares
    )

    $ctx = Get-MgContext
    if (-not $ctx) {
        throw "Not connected to Microsoft Graph. Run Connect-M365TransferSession first."
    }

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $stepLog = {
        param([int]$Step, [int]$Total, [string]$Msg)
        $pct = [math]::Round(($Step / $Total) * 100)
        Write-Progress -Activity "M365 User Discovery ($SourceUser)" -Status $Msg -PercentComplete $pct
        Write-Host ("[{0}/{1}] ({2:mm\:ss}) {3}" -f $Step, $Total, $sw.Elapsed, $Msg) -ForegroundColor Cyan
    }

    & $stepLog 1 5 "Resolving source user: $SourceUser"
    $src = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/users/$SourceUser`?`$select=id,displayName,userPrincipalName,mail,proxyAddresses,assignedLicenses,accountEnabled"

    & $stepLog 2 5 "Resolving target user(s): $($TargetUsers -join ', ')"
    $targets = foreach ($t in $TargetUsers) {
        $u = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/users/$t`?`$select=id,displayName,userPrincipalName,mail,assignedLicenses,accountEnabled"
        [PSCustomObject]@{
            id                = $u.id
            userPrincipalName = $u.userPrincipalName
            displayName       = $u.displayName
            hasLicenses       = ($u.assignedLicenses.Count -gt 0)
        }
    }

    & $stepLog 3 5 "Discovering Group & Team ownerships/memberships..."
    $ownedObjects = (Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/users/$($src.id)/ownedObjects").value
    $memberOf = (Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/users/$($src.id)/memberOf").value

    & $stepLog 4 5 "Discovering OneDrive & SharedWithMe items..."
    $drive = $null
    $sharedWithMe = @()
    $isSelf = ($ctx.Account -and ($ctx.Account -ieq $src.userPrincipalName))

    try {
        $driveUri = if ($isSelf) {
            "https://graph.microsoft.com/v1.0/me/drive?`$select=id,webUrl,quota"
        } else {
            "https://graph.microsoft.com/v1.0/users/$($src.id)/drive?`$select=id,webUrl,quota"
        }
        $drive = Invoke-MgGraphRequest -Method GET -Uri $driveUri
        if ($drive.quota.used) {
            Write-Host ("      OneDrive size: {0} GB" -f [math]::Round($drive.quota.used / 1GB, 2)) -ForegroundColor DarkCyan
        }
    }
    catch {
        Write-Warning "Could not query OneDrive metadata for $SourceUser : $($_.Exception.Message)"
    }

    try {
        $extFlag = if ($IncludeExternalShares) { 'true' } else { 'false' }
        $nextUri = if ($isSelf) {
            "https://graph.microsoft.com/v1.0/me/drive/sharedWithMe?allowExternal=$extFlag&`$top=50"
        } else {
            "https://graph.microsoft.com/v1.0/users/$($src.id)/drive/sharedWithMe?allowExternal=$extFlag&`$top=50"
        }

        $allShared = [System.Collections.Generic.List[object]]::new()
        $page = 0
        while ($nextUri) {
            $page++
            Write-Progress -Activity "M365 User Discovery ($SourceUser)" -Status "Fetching SharedWithMe page $page ($($allShared.Count) items so far)..." -PercentComplete 80
            Write-Host ("      Fetching SharedWithMe page {0} (allowExternal={1})..." -f $page, $extFlag) -ForegroundColor DarkCyan
            $resp = Invoke-MgGraphRequest -Method GET -Uri $nextUri
            if ($resp.value) {
                foreach ($item in $resp.value) { $allShared.Add($item) }
            }
            $nextUri = $resp.'@odata.nextLink'
        }

        $sharedWithMe = $allShared | ForEach-Object {
            $ownerEmail = $_.remoteItem.shared.owner.user.email
            if (-not $ownerEmail) { $ownerEmail = $_.remoteItem.createdBy.user.email }
            [PSCustomObject]@{
                itemId     = $_.id
                name       = $_.name
                webUrl     = $_.webUrl
                ownerEmail = $ownerEmail
                ownerName  = $_.remoteItem.shared.owner.user.displayName
                include    = $true
                assignTo   = $TargetUsers[0]
            }
        }
    }
    catch {
        if ($_.Exception.Message -match 'Forbidden') {
            Write-Warning "SharedWithMe returned 403 Forbidden (signed in as '$($ctx.Account)'). Microsoft Graph requires signing in as '$SourceUser' (re-run with -UseDeviceCode -ForceReauth) or CorporateAdmin App-Only auth."
        }
        else {
            Write-Warning "Could not query SharedWithMe for $SourceUser : $($_.Exception.Message)"
        }
    }

    & $stepLog 5 5 "Building Transfer Manifest..."
    Write-Progress -Activity "M365 User Discovery ($SourceUser)" -Completed
    $manifest = [PSCustomObject]@{
        schemaVersion = '1.0'
        generatedAt   = (Get-Date).ToString('o')
        mode          = $Mode
        tenantId      = $ctx.TenantId
        sourceUser    = [PSCustomObject]@{
            id                = $src.id
            userPrincipalName = $src.userPrincipalName
            displayName       = $src.displayName
            accountEnabled    = $src.accountEnabled
            licenseCount      = $src.assignedLicenses.Count
            proxyAddresses    = $src.proxyAddresses
        }
        targetUsers   = @($targets)
        properties    = [PSCustomObject]@{
            oneDrive = [PSCustomObject]@{
                include   = $true
                assignTo  = $TargetUsers[0]
                driveId   = $drive.id
                webUrl    = $drive.webUrl
                usedBytes = $drive.quota.used
                usedGB    = if ($drive.quota.used) { [math]::Round($drive.quota.used / 1GB, 2) } else { 0 }
            }
            exchange = [PSCustomObject]@{
                convertToSharedMailbox = $true
                grantFullAccessTo      = @($TargetUsers[0])
                grantSendAsTo          = @($TargetUsers[0])
                forwardTo              = $TargetUsers[0]
                transferAliasesTo      = $TargetUsers[0]
            }
            sharedWithMe = @($sharedWithMe)
            ownedGroups  = @($ownedObjects | Where-Object { $_.'@odata.type' -eq '#microsoft.graph.group' } | ForEach-Object {
                [PSCustomObject]@{
                    id          = $_.id
                    displayName = $_.displayName
                    include     = $true
                    assignTo    = $TargetUsers[0]
                }
            })
            memberGroups = @($memberOf | Where-Object { $_.'@odata.type' -eq '#microsoft.graph.group' } | ForEach-Object {
                [PSCustomObject]@{
                    id          = $_.id
                    displayName = $_.displayName
                    include     = $false
                    assignTo    = $TargetUsers[0]
                }
            })
        }
    }

    $outDir = Split-Path -Path $OutputPath -Parent
    if ($outDir -and -not (Test-Path $outDir)) {
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    }

    $manifest | ConvertTo-Json -Depth 10 | Set-Content -Path $OutputPath -Encoding UTF8
    Write-Host "Manifest written to: $OutputPath" -ForegroundColor Green
    return $manifest
}

#endregion

#region Pre-Flight & Notification Preview (Phase 2)

function New-M365SharedWithMeNotice {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [psobject]$Manifest,

        [ValidateSet('Email', 'Teams')]
        [string]$Channel = 'Email'
    )

    $items = @($Manifest.properties.sharedWithMe | Where-Object { $_.include -and $_.ownerEmail })
    if ($items.Count -eq 0) {
        Write-Verbose "No SharedWithMe items with identifiable owners found."
        return @()
    }

    $grouped = $items | Group-Object -Property ownerEmail
    $notices = foreach ($g in $grouped) {
        $ownerEmail = $g.Name
        $ownerName = ($g.Group | Select-Object -First 1).ownerName
        $srcUpn = $Manifest.sourceUser.userPrincipalName

        $itemLines = $g.Group | ForEach-Object {
            "- $($_.name) ($($_.webUrl)) -> Proposed substitute: $($_.assignTo)"
        }

        $body = @"
Hello $($ownerName ?? $ownerEmail),

The Microsoft 365 account '$srcUpn' is being retired/consolidated.
You previously shared the following item(s) with '$srcUpn':

$($itemLines -join "`n")

Please consider sharing these item(s) with the proposed substitute account(s) listed above so collaboration continues without interruption.

Thank you!
"@

        [PSCustomObject]@{
            Channel   = $Channel
            Recipient = $ownerEmail
            ItemCount = $g.Count
            Subject   = "Action recommended: Re-share $($g.Count) file(s) from $srcUpn"
            Body      = $body
        }
    }

    return @($notices)
}

function Invoke-M365PreFlightCheck {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [psobject]$Manifest
    )

    $issues = [System.Collections.Generic.List[string]]::new()
    $warnings = [System.Collections.Generic.List[string]]::new()

    if (-not $Manifest.sourceUser.userPrincipalName) {
        $issues.Add("Source user UPN is missing in manifest.")
    }

    $validTargets = @($Manifest.targetUsers | ForEach-Object { $_.userPrincipalName })
    if ($validTargets.Count -eq 0) {
        $issues.Add("No target users defined in manifest.")
    }

    foreach ($t in $Manifest.targetUsers) {
        if (-not $t.hasLicenses) {
            $warnings.Add("Target user '$($t.userPrincipalName)' has no assigned M365 license (OneDrive/Mailbox transfer may fail).")
        }
    }

    foreach ($g in @($Manifest.properties.ownedGroups | Where-Object { $_.include })) {
        if (-not $g.assignTo) {
            $issues.Add("Owned group '$($g.displayName)' ($($g.id)) is included but has no 'assignTo' target.")
        }
        elseif ($validTargets -notcontains $g.assignTo) {
            $warnings.Add("Owned group '$($g.displayName)' assigns to '$($g.assignTo)' which is not in targetUsers list.")
        }
    }

    if ($Manifest.properties.oneDrive.include -and $Manifest.properties.oneDrive.usedGB -gt 50) {
        $warnings.Add("OneDrive contains $($Manifest.properties.oneDrive.usedGB) GB. Use server-side Site Collection Admin / SharePoint move rather than local download/re-upload.")
    }

    $notices = New-M365SharedWithMeNotice -Manifest $Manifest -Channel Email
    return [PSCustomObject]@{
        Passed            = ($issues.Count -eq 0)
        IssueCount        = $issues.Count
        WarningCount      = $warnings.Count
        Issues            = @($issues)
        Warnings          = @($warnings)
        PlannedNotices    = $notices.Count
        IncludedGroups    = (@($Manifest.properties.ownedGroups | Where-Object { $_.include })).Count
        IncludedMembers   = (@($Manifest.properties.memberGroups | Where-Object { $_.include })).Count
    }
}

#endregion

#region Execution & Verification (Phase 3)

function Send-M365SharedWithMeNotice {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [psobject]$Manifest,

        [ValidateSet('Email', 'Teams')]
        [string]$Channel = 'Email',

        [string]$StatePath = ".\output\transfer-state.json",

        [switch]$Force
    )

    $state = Get-M365TransferState -StatePath $StatePath
    $notices = New-M365SharedWithMeNotice -Manifest $Manifest -Channel $Channel
    $sentCount = 0
    $skippedCount = 0

    foreach ($n in $notices) {
        $actionKey = "sharedWithMeNotice:$($Channel.ToLower()):$($n.Recipient.ToLower())"
        if (-not $Force -and $state.completedActions.ContainsKey($actionKey)) {
            Write-Host "[SKIP] Notice already sent to $($n.Recipient) via $Channel" -ForegroundColor DarkGray
            $skippedCount++
            continue
        }

        if ($PSCmdlet.ShouldProcess($n.Recipient, "Send $Channel SharedWithMe notice ($($n.ItemCount) items)")) {
            $ctx = Get-MgContext
            if (-not $ctx) {
                throw "Not connected to Microsoft Graph. Connect before sending live notifications."
            }

            try {
                if ($Channel -eq 'Email') {
                    $payload = @{
                        message = @{
                            subject      = $n.Subject
                            body         = @{ contentType = 'Text'; content = $n.Body }
                            toRecipients = @(@{ emailAddress = @{ address = $n.Recipient } })
                        }
                        saveToSentItems = $true
                    }
                    Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/me/sendMail" -Body ($payload | ConvertTo-Json -Depth 6) -ContentType "application/json"
                }
                elseif ($Channel -eq 'Teams') {
                    $me = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/me?`$select=id"
                    $recipient = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/users/$($n.Recipient)?`$select=id"
                    $chatBody = @{
                        chatType = 'oneOnOne'
                        members  = @(
                            @{
                                '@odata.type'     = '#microsoft.graph.aadUserConversationMember'
                                roles             = @('owner')
                                'user@odata.bind' = "https://graph.microsoft.com/v1.0/users('$($me.id)')"
                            },
                            @{
                                '@odata.type'     = '#microsoft.graph.aadUserConversationMember'
                                roles             = @('owner')
                                'user@odata.bind' = "https://graph.microsoft.com/v1.0/users('$($recipient.id)')"
                            }
                        )
                    }
                    $chat = Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/chats" -Body ($chatBody | ConvertTo-Json -Depth 6) -ContentType "application/json"
                    $msgBody = @{ body = @{ content = $n.Body } }
                    Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/chats/$($chat.id)/messages" -Body ($msgBody | ConvertTo-Json -Depth 4) -ContentType "application/json" | Out-Null
                }

                Add-M365StateEntry -State $state -ActionKey $actionKey -Status 'Completed' -Details "Sent $($n.ItemCount) item notice via $Channel"
                Save-M365TransferState -State $state -StatePath $StatePath
                Write-Host "[SENT] $Channel notice to $($n.Recipient) ($($n.ItemCount) item(s))" -ForegroundColor Green
                $sentCount++
            }
            catch {
                Add-M365StateEntry -State $state -ActionKey $actionKey -Status 'Failed' -Details $_.Exception.Message
                Save-M365TransferState -State $state -StatePath $StatePath
                Write-Warning "[FAIL] Could not send $Channel notice to $($n.Recipient): $($_.Exception.Message)"
            }
        }
        else {
            Add-M365StateEntry -State $state -ActionKey $actionKey -Status 'WhatIf' -Details "Would send $($n.ItemCount) item notice via $Channel"
        }
    }

    return [PSCustomObject]@{
        Channel = $Channel
        Total   = $notices.Count
        Sent    = $sentCount
        Skipped = $skippedCount
    }
}

function Grant-M365OneDriveOwnership {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [psobject]$Manifest,

        [string]$StatePath = ".\output\transfer-state.json"
    )

    $od = $Manifest.properties.oneDrive
    if (-not $od -or -not $od.include) {
        Write-Host "[SKIP] OneDrive is not selected for transfer." -ForegroundColor DarkGray
        return
    }

    $srcUpn = $Manifest.sourceUser.userPrincipalName
    $targetUpn = $od.assignTo
    $actionKey = "oneDriveAdminGranted:$($srcUpn.ToLower()):$($targetUpn.ToLower())"
    $state = Get-M365TransferState -StatePath $StatePath

    if ($state.completedActions.ContainsKey($actionKey)) {
        Write-Host "[SKIP] OneDrive Site Collection Admin already granted: $srcUpn -> $targetUpn" -ForegroundColor DarkGray
        return $state
    }

    $siteUrl = if ($od.webUrl) { $od.webUrl -replace '/Documents/?$', '' } else { '' }
    $adminUrl = if ($siteUrl -match '^https://([^-]+)-my\.sharepoint\.com') { "https://$($Matches[1])-admin.sharepoint.com" } else { '' }

    if ($PSCmdlet.ShouldProcess($siteUrl, "Grant Site Collection Admin on $srcUpn OneDrive ($($od.usedGB) GB) to $targetUpn")) {
        $granted = $false
        if ($siteUrl -and (Get-Command Set-SPOUser -ErrorAction SilentlyContinue)) {
            try {
                if ($adminUrl) { Connect-SPOService -Url $adminUrl -ErrorAction SilentlyContinue }
                Set-SPOUser -Site $siteUrl -LoginName $targetUpn -IsSiteCollectionAdmin $true -ErrorAction Stop | Out-Null
                $granted = $true
            }
            catch {
                Write-Warning "Set-SPOUser failed: $($_.Exception.Message)"
            }
        }
        elseif ($siteUrl -and (Get-Command Set-PnPTenantSite -ErrorAction SilentlyContinue)) {
            try {
                Set-PnPTenantSite -Identity $siteUrl -Owners $targetUpn -ErrorAction Stop | Out-Null
                $granted = $true
            }
            catch {
                Write-Warning "Set-PnPTenantSite failed: $($_.Exception.Message)"
            }
        }

        if ($granted) {
            Add-M365StateEntry -State $state -ActionKey $actionKey -Status 'Completed' -Details "Granted Site Collection Admin on $siteUrl to $targetUpn"
            Save-M365TransferState -State $state -StatePath $StatePath
            Write-Host "[OK] Granted Site Collection Admin on $siteUrl -> $targetUpn" -ForegroundColor Green
            Write-Host "     Next: Open $siteUrl as $targetUpn and use 'Move to' / 'Copy to' in OneDrive Web (server-side, no local download), then run -Phase ConfirmOneDrive." -ForegroundColor Cyan
        }
        else {
            Write-Warning "SharePoint Admin PowerShell module (Microsoft.Online.SharePoint.PowerShell or PnP.PowerShell) is not connected."
            Write-Host "  Manual 1-click option:" -ForegroundColor Yellow
            Write-Host "    M365 Admin Center -> Users -> Active users -> $srcUpn -> OneDrive -> 'Create link to files'"
            if ($siteUrl) {
                Write-Host "  Or grant via SharePoint Online Management Shell:" -ForegroundColor Yellow
                Write-Host "    Connect-SPOService -Url $adminUrl; Set-SPOUser -Site '$siteUrl' -LoginName '$targetUpn' -IsSiteCollectionAdmin `$true"
            }
            Write-Host "  Once files are moved/copied server-side, run -Phase ConfirmOneDrive to unlock Verify." -ForegroundColor Cyan
        }
    }

    return $state
}

function Confirm-M365OneDriveTransfer {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [psobject]$Manifest,

        [string]$StatePath = ".\output\transfer-state.json",
        [string]$Note = "Confirmed server-side OneDrive transfer completed",
        [switch]$Force
    )

    $srcUpn = $Manifest.sourceUser.userPrincipalName
    $targetUpn = $Manifest.properties.oneDrive.assignTo
    $usedGB = $Manifest.properties.oneDrive.usedGB
    $state = Get-M365TransferState -StatePath $StatePath
    $actionKey = "oneDriveTransferred:$($srcUpn.ToLower())"

    if ($PSCmdlet.ShouldProcess("$srcUpn ($usedGB GB)", "Mark OneDrive transfer to $targetUpn as completed in state.json")) {
        Add-M365StateEntry -State $state -ActionKey $actionKey -Status 'Completed' -Details "$Note (target: $targetUpn, size: $usedGB GB)"
        Save-M365TransferState -State $state -StatePath $StatePath
        Write-Host "[OK] Marked OneDrive ($usedGB GB) transferred from $srcUpn -> $targetUpn" -ForegroundColor Green
    }

    return $state
}

function Invoke-M365PropertyTransfer {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [psobject]$Manifest,

        [string]$StatePath = ".\output\transfer-state.json",

        [ValidateSet('Email', 'Teams')]
        [string]$NotifyChannel = 'Email',

        [switch]$SendNotifications,
        [switch]$RemoveSourceOwner,
        [switch]$IncludeExchange,
        [switch]$IncludeOneDrive
    )

    $preflight = Invoke-M365PreFlightCheck -Manifest $Manifest
    if (-not $preflight.Passed) {
        throw "Pre-flight check failed with $($preflight.IssueCount) issue(s): $($preflight.Issues -join '; ')"
    }

    $state = Get-M365TransferState -StatePath $StatePath
    $targetIdByUpn = @{}
    foreach ($t in $Manifest.targetUsers) {
        $targetIdByUpn[$t.userPrincipalName.ToLower()] = $t.id
    }

    # 1. Group & Team Ownership Handover
    foreach ($grp in @($Manifest.properties.ownedGroups | Where-Object { $_.include })) {
        $targetUpn = $grp.assignTo
        $actionKey = "groupOwner:$($grp.id):$($targetUpn.ToLower())"

        if ($state.completedActions.ContainsKey($actionKey)) {
            Write-Host "[SKIP] Group owner already assigned: $($grp.displayName) -> $targetUpn" -ForegroundColor DarkGray
            continue
        }

        if ($PSCmdlet.ShouldProcess("$($grp.displayName) ($($grp.id))", "Add $targetUpn as Group Owner")) {
            $targetId = $targetIdByUpn[$targetUpn.ToLower()]
            if (-not $targetId) {
                $resolved = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/users/$targetUpn`?`$select=id"
                $targetId = $resolved.id
            }

            try {
                $refBody = @{ '@odata.id' = "https://graph.microsoft.com/v1.0/directoryObjects/$targetId" } | ConvertTo-Json
                Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/groups/$($grp.id)/owners/`$ref" -Body $refBody -ContentType "application/json"
                if ($RemoveSourceOwner -and $Manifest.sourceUser.id) {
                    Invoke-MgGraphRequest -Method DELETE -Uri "https://graph.microsoft.com/v1.0/groups/$($grp.id)/owners/$($Manifest.sourceUser.id)/`$ref"
                }
                Add-M365StateEntry -State $state -ActionKey $actionKey -Status 'Completed' -Details "Assigned $targetUpn as owner of $($grp.displayName)"
                Save-M365TransferState -State $state -StatePath $StatePath
                Write-Host "[OK] Group owner assigned: $($grp.displayName) -> $targetUpn" -ForegroundColor Green
            }
            catch {
                if ($_.Exception.Message -match 'already exist') {
                    Add-M365StateEntry -State $state -ActionKey $actionKey -Status 'Completed' -Details "Already an owner"
                    Save-M365TransferState -State $state -StatePath $StatePath
                    Write-Host "[OK] Already owner: $($grp.displayName) -> $targetUpn" -ForegroundColor Green
                }
                else {
                    Add-M365StateEntry -State $state -ActionKey $actionKey -Status 'Failed' -Details $_.Exception.Message
                    Save-M365TransferState -State $state -StatePath $StatePath
                    Write-Warning "[FAIL] Group owner $($grp.displayName): $($_.Exception.Message)"
                }
            }
        }
    }

    # 2. Group Membership Carry-Over
    foreach ($grp in @($Manifest.properties.memberGroups | Where-Object { $_.include })) {
        $targetUpn = $grp.assignTo
        $actionKey = "groupMember:$($grp.id):$($targetUpn.ToLower())"

        if ($state.completedActions.ContainsKey($actionKey)) {
            Write-Host "[SKIP] Group member already added: $($grp.displayName) -> $targetUpn" -ForegroundColor DarkGray
            continue
        }

        if ($PSCmdlet.ShouldProcess("$($grp.displayName) ($($grp.id))", "Add $targetUpn as Group Member")) {
            $targetId = $targetIdByUpn[$targetUpn.ToLower()]
            try {
                $refBody = @{ '@odata.id' = "https://graph.microsoft.com/v1.0/directoryObjects/$targetId" } | ConvertTo-Json
                Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/groups/$($grp.id)/members/`$ref" -Body $refBody -ContentType "application/json"
                Add-M365StateEntry -State $state -ActionKey $actionKey -Status 'Completed' -Details "Added $targetUpn to $($grp.displayName)"
                Save-M365TransferState -State $state -StatePath $StatePath
                Write-Host "[OK] Group member added: $($grp.displayName) -> $targetUpn" -ForegroundColor Green
            }
            catch {
                if ($_.Exception.Message -match 'already exist') {
                    Add-M365StateEntry -State $state -ActionKey $actionKey -Status 'Completed' -Details "Already a member"
                    Save-M365TransferState -State $state -StatePath $StatePath
                }
                else {
                    Add-M365StateEntry -State $state -ActionKey $actionKey -Status 'Failed' -Details $_.Exception.Message
                    Save-M365TransferState -State $state -StatePath $StatePath
                    Write-Warning "[FAIL] Group member $($grp.displayName): $($_.Exception.Message)"
                }
            }
        }
    }

    # 3. Exchange Online (Shared Mailbox Conversion & Delegation)
    if ($IncludeExchange -and $Manifest.properties.exchange) {
        $ex = $Manifest.properties.exchange
        $srcUpn = $Manifest.sourceUser.userPrincipalName

        if ($ex.convertToSharedMailbox) {
            $actionKey = "exchangeSharedMailbox:$($srcUpn.ToLower())"
            if (-not $state.completedActions.ContainsKey($actionKey)) {
                if ($PSCmdlet.ShouldProcess($srcUpn, "Convert mailbox to Shared Mailbox")) {
                    try {
                        Set-Mailbox -Identity $srcUpn -Type Shared -ErrorAction Stop
                        Add-M365StateEntry -State $state -ActionKey $actionKey -Status 'Completed' -Details "Converted $srcUpn to Shared Mailbox"
                        Save-M365TransferState -State $state -StatePath $StatePath
                        Write-Host "[OK] Converted $srcUpn to Shared Mailbox" -ForegroundColor Green
                    }
                    catch {
                        Add-M365StateEntry -State $state -ActionKey $actionKey -Status 'Failed' -Details $_.Exception.Message
                        Save-M365TransferState -State $state -StatePath $StatePath
                        Write-Warning "[FAIL] Convert Shared Mailbox: $($_.Exception.Message)"
                    }
                }
            }
        }

        foreach ($delegate in @($ex.grantFullAccessTo)) {
            $actionKey = "exchangeFullAccess:$($srcUpn.ToLower()):$($delegate.ToLower())"
            if (-not $state.completedActions.ContainsKey($actionKey)) {
                if ($PSCmdlet.ShouldProcess($srcUpn, "Grant FullAccess to $delegate")) {
                    try {
                        Add-MailboxPermission -Identity $srcUpn -User $delegate -AccessRights FullAccess -AutoMapping $true -ErrorAction Stop | Out-Null
                        Add-M365StateEntry -State $state -ActionKey $actionKey -Status 'Completed' -Details "Granted FullAccess to $delegate"
                        Save-M365TransferState -State $state -StatePath $StatePath
                        Write-Host "[OK] Granted FullAccess on $srcUpn -> $delegate" -ForegroundColor Green
                    }
                    catch {
                        Add-M365StateEntry -State $state -ActionKey $actionKey -Status 'Failed' -Details $_.Exception.Message
                        Save-M365TransferState -State $state -StatePath $StatePath
                        Write-Warning "[FAIL] FullAccess $delegate : $($_.Exception.Message)"
                    }
                }
            }
        }
    }

    # 4. OneDrive Site Collection Admin Grant (server-side ownership)
    if ($IncludeOneDrive -and $Manifest.properties.oneDrive -and $Manifest.properties.oneDrive.include) {
        Grant-M365OneDriveOwnership -Manifest $Manifest -StatePath $StatePath -WhatIf:$WhatIfPreference | Out-Null
    }

    # 5. SharedWithMe Owner Notifications (strict opt-in guardrail)
    if ($SendNotifications) {
        Send-M365SharedWithMeNotice -Manifest $Manifest -Channel $NotifyChannel -StatePath $StatePath -WhatIf:$WhatIfPreference | Out-Null
    }
    else {
        Write-Host "[INFO] Skipping live SharedWithMe notifications (pass -SendNotifications to send)." -ForegroundColor Yellow
    }

    return $state
}

function Invoke-M365TransferVerification {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [psobject]$Manifest,

        [string]$StatePath = ".\output\transfer-state.json",
        [string]$ReportPath = ".\output\verification-report.json"
    )

    $state = Get-M365TransferState -StatePath $StatePath
    $checks = [System.Collections.Generic.List[psobject]]::new()

    # Check 1: Owned Groups
    $includedOwned = @($Manifest.properties.ownedGroups | Where-Object { $_.include })
    $missingOwned = @($includedOwned | Where-Object {
        -not $state.completedActions.ContainsKey("groupOwner:$($_.id):$($_.assignTo.ToLower())")
    })
    $checks.Add([PSCustomObject]@{
        Category = 'OwnedGroups'
        Status   = if ($missingOwned.Count -eq 0) { 'PASS' } else { 'BLOCKED' }
        Details  = "$($includedOwned.Count - $missingOwned.Count)/$($includedOwned.Count) owned group(s) reassigned"
    })

    # Check 2: Member Groups
    $includedMember = @($Manifest.properties.memberGroups | Where-Object { $_.include })
    $missingMember = @($includedMember | Where-Object {
        -not $state.completedActions.ContainsKey("groupMember:$($_.id):$($_.assignTo.ToLower())")
    })
    $checks.Add([PSCustomObject]@{
        Category = 'MemberGroups'
        Status   = if ($missingMember.Count -eq 0) { 'PASS' } else { 'BLOCKED' }
        Details  = "$($includedMember.Count - $missingMember.Count)/$($includedMember.Count) group membership(s) carried over"
    })

    # Check 3: OneDrive Data Accountability
    $od = $Manifest.properties.oneDrive
    if ($od.include -and $od.usedGB -gt 0) {
        $srcLower = $Manifest.sourceUser.userPrincipalName.ToLower()
        $tgtLower = if ($od.assignTo) { $od.assignTo.ToLower() } else { '' }
        $odDone = $state.completedActions.ContainsKey("oneDriveTransferred:$srcLower")
        $odAdmin = $state.completedActions.ContainsKey("oneDriveAdminGranted:$srcLower`:$tgtLower")
        $odDetail = if ($odDone) {
            "OneDrive ($($od.usedGB) GB) confirmed transferred to $($od.assignTo)"
        }
        elseif ($odAdmin) {
            "Site Collection Admin granted to $($od.assignTo); complete server-side Move/Copy of $($od.usedGB) GB then run -Phase ConfirmOneDrive"
        }
        else {
            "OneDrive has $($od.usedGB) GB not yet transferred (run -Phase Execute -IncludeOneDrive to grant Site Collection Admin, move server-side, then -Phase ConfirmOneDrive)"
        }
        $checks.Add([PSCustomObject]@{
            Category = 'OneDrive'
            Status   = if ($odDone) { 'PASS' } else { 'BLOCKED' }
            Details  = $odDetail
        })
    }
    else {
        $checks.Add([PSCustomObject]@{
            Category = 'OneDrive'
            Status   = 'PASS'
            Details  = 'No OneDrive data selected for transfer'
        })
    }

    # Check 4: SharedWithMe Owner Outreach
    $notices = New-M365SharedWithMeNotice -Manifest $Manifest -Channel Email
    $sentNotices = @($notices | Where-Object {
        $state.completedActions.ContainsKey("sharedWithMeNotice:email:$($_.Recipient.ToLower())") -or
        $state.completedActions.ContainsKey("sharedWithMeNotice:teams:$($_.Recipient.ToLower())")
    })
    $checks.Add([PSCustomObject]@{
        Category = 'SharedWithMeNotices'
        Status   = if ($notices.Count -eq 0 -or $sentNotices.Count -eq $notices.Count) { 'PASS' } else { 'WARN' }
        Details  = "$($sentNotices.Count)/$($notices.Count) file owner(s) notified"
    })

    # Check 5: Exchange Shared Mailbox
    if ($Manifest.properties.exchange -and $Manifest.properties.exchange.convertToSharedMailbox) {
        $mbxDone = $state.completedActions.ContainsKey("exchangeSharedMailbox:$($Manifest.sourceUser.userPrincipalName.ToLower())")
        $checks.Add([PSCustomObject]@{
            Category = 'ExchangeMailbox'
            Status   = if ($mbxDone) { 'PASS' } else { 'BLOCKED' }
            Details  = if ($mbxDone) { 'Converted to Shared Mailbox' } else { 'Mailbox not yet converted to Shared Mailbox' }
        })
    }

    $blockedCount = (@($checks | Where-Object { $_.Status -eq 'BLOCKED' })).Count
    $warnCount = (@($checks | Where-Object { $_.Status -eq 'WARN' })).Count
    $verdict = if ($blockedCount -eq 0) { 'SAFE_TO_DEACTIVATE' } else { 'BLOCKED_PENDING_ITEMS' }

    $report = [PSCustomObject]@{
        schemaVersion = '1.0'
        verifiedAt    = (Get-Date).ToString('o')
        sourceUser    = $Manifest.sourceUser.userPrincipalName
        verdict       = $verdict
        blockedCount  = $blockedCount
        warningCount  = $warnCount
        checks        = @($checks)
    }

    if ($ReportPath) {
        $dir = Split-Path -Path $ReportPath -Parent
        if ($dir -and -not (Test-Path $dir)) {
            New-Item -ItemType Directory -Path $dir -Force | Out-Null
        }
        $report | ConvertTo-Json -Depth 10 | Set-Content -Path $ReportPath -Encoding UTF8
    }

    return $report
}

#endregion

Export-ModuleMember -Function @(
    'Connect-M365TransferSession',
    'Invoke-M365UserDiscovery',
    'New-M365SharedWithMeNotice',
    'Invoke-M365PreFlightCheck',
    'Send-M365SharedWithMeNotice',
    'Grant-M365OneDriveOwnership',
    'Confirm-M365OneDriveTransfer',
    'Invoke-M365PropertyTransfer',
    'Invoke-M365TransferVerification'
)
