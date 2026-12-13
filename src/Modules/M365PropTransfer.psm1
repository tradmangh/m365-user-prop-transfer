#Requires -Version 7.2

<#
.SYNOPSIS
    Core module for M365 User Property Transfer.
.DESCRIPTION
    Provides read-only discovery, transfer manifest generation, and consolidated
    SharedWithMe owner notification previews for SoloAdmin and CorporateAdmin modes.
#>

function Connect-M365TransferSession {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateSet('SoloAdmin', 'CorporateAdmin')]
        [string]$Mode,

        [string]$TenantId,
        [string]$ClientId,
        [string]$CertificateThumbprint,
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
        Write-Verbose "Connecting via App-Only certificate auth (CorporateAdmin)..."
        Connect-MgGraph -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint -NoWelcome
    }
    else {
        $connectParams = @{ Scopes = $scopes; NoWelcome = $true }
        if ($TenantId) { $connectParams['TenantId'] = $TenantId }
        Write-Verbose "Connecting via interactive delegated auth ($Mode)..."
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

    return (Get-MgContext)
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

        [string]$OutputPath = ".\output\transfer-manifest.json"
    )

    $ctx = Get-MgContext
    if (-not $ctx) {
        throw "Not connected to Microsoft Graph. Run Connect-M365TransferSession first."
    }

    Write-Host "[1/5] Resolving source user: $SourceUser" -ForegroundColor Cyan
    $src = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/users/$SourceUser`?`$select=id,displayName,userPrincipalName,mail,proxyAddresses,assignedLicenses,accountEnabled"

    Write-Host "[2/5] Resolving target user(s): $($TargetUsers -join ', ')" -ForegroundColor Cyan
    $targets = foreach ($t in $TargetUsers) {
        $u = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/users/$t`?`$select=id,displayName,userPrincipalName,mail,assignedLicenses,accountEnabled"
        [PSCustomObject]@{
            id                = $u.id
            userPrincipalName = $u.userPrincipalName
            displayName       = $u.displayName
            hasLicenses       = ($u.assignedLicenses.Count -gt 0)
        }
    }

    Write-Host "[3/5] Discovering Group & Team ownerships/memberships..." -ForegroundColor Cyan
    $ownedObjects = (Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/users/$($src.id)/ownedObjects").value
    $memberOf = (Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/users/$($src.id)/memberOf").value

    Write-Host "[4/5] Discovering OneDrive & SharedWithMe items..." -ForegroundColor Cyan
    $drive = $null
    $sharedWithMe = @()
    try {
        $drive = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/users/$($src.id)/drive"
        $sharedRaw = (Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/users/$($src.id)/drive/sharedWithMe").value
        $sharedWithMe = $sharedRaw | ForEach-Object {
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
        Write-Warning "Could not query OneDrive for $SourceUser : $($_.Exception.Message)"
    }

    Write-Host "[5/5] Building Transfer Manifest..." -ForegroundColor Cyan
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
                include          = $true
                assignTo         = $TargetUsers[0]
                driveId          = $drive.id
                webUrl           = $drive.webUrl
                usedBytes        = $drive.quota.used
                usedGB           = if ($drive.quota.used) { [math]::Round($drive.quota.used / 1GB, 2) } else { 0 }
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
        Write-Host "No SharedWithMe items with identifiable owners found." -ForegroundColor Yellow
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

    return $notices
}

Export-ModuleMember -Function Connect-M365TransferSession, Invoke-M365UserDiscovery, New-M365SharedWithMeNotice
