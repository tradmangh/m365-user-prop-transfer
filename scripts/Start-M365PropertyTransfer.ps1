#Requires -Version 7.2
<#
.SYNOPSIS
    CLI entry point for M365 User Property Transfer.
.EXAMPLE
    pwsh ./scripts/Start-M365PropertyTransfer.ps1 -Mode SoloAdmin -SourceUser "old@domain.com" -TargetUsers "new@domain.com" -Phase Discover
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [ValidateSet('SoloAdmin', 'CorporateAdmin')]
    [string]$Mode,

    [Parameter(Mandatory)]
    [ValidateSet('Discover', 'DryRun')]
    [string]$Phase,

    [string]$TenantId,
    [string]$ClientId,
    [string]$CertificateThumbprint,

    [Parameter(Mandatory)]
    [string]$SourceUser,

    [Parameter(Mandatory)]
    [string[]]$TargetUsers,

    [string]$ManifestPath = ".\output\transfer-manifest.json",

    [ValidateSet('Email', 'Teams')]
    [string]$NotifyChannel = 'Email'
)

$ErrorActionPreference = 'Stop'
$modulePath = Join-Path $PSScriptRoot "..\src\Modules\M365PropTransfer.psd1"
Import-Module $modulePath -Force

if ($Phase -eq 'Discover') {
    Connect-M365TransferSession -Mode $Mode -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint | Out-Null
    $manifest = Invoke-M365UserDiscovery -Mode $Mode -SourceUser $SourceUser -TargetUsers $TargetUsers -OutputPath $ManifestPath

    Write-Host "`n=== Discovery Summary ===" -ForegroundColor Cyan
    Write-Host "OneDrive Used     : $($manifest.properties.oneDrive.usedGB) GB"
    Write-Host "SharedWithMe Items: $($manifest.properties.sharedWithMe.Count)"
    Write-Host "Owned Groups      : $($manifest.properties.ownedGroups.Count)"
    Write-Host "Member Groups     : $($manifest.properties.memberGroups.Count)"
    Write-Host "`nReview and edit '$ManifestPath', then run -Phase DryRun to preview notifications and changes."
}
elseif ($Phase -eq 'DryRun') {
    if (-not (Test-Path $ManifestPath)) {
        throw "Manifest not found at '$ManifestPath'. Run -Phase Discover first."
    }
    $manifest = Get-Content -Path $ManifestPath -Raw | ConvertFrom-Json
    $notices = New-M365SharedWithMeNotice -Manifest $manifest -Channel $NotifyChannel
    Write-Host "`n=== Dry-Run: SharedWithMe Owner Notifications ($NotifyChannel) ===" -ForegroundColor Cyan
    foreach ($n in $notices) {
        Write-Host "`nTo: $($n.Recipient) ($($n.ItemCount) item(s))" -ForegroundColor Yellow
        Write-Host "Subject: $($n.Subject)"
        Write-Host $n.Body
        Write-Host ("-" * 60)
    }
}
