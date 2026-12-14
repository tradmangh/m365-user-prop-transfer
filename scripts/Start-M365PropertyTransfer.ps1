#Requires -Version 7.2
<#
.SYNOPSIS
    CLI entry point for M365 User Property Transfer (Discover -> DryRun -> Execute -> Verify).
.EXAMPLE
    pwsh ./scripts/Start-M365PropertyTransfer.ps1 -Mode SoloAdmin -SourceUser "old@domain.com" -TargetUsers "new@domain.com" -Phase Discover
.EXAMPLE
    pwsh ./scripts/Start-M365PropertyTransfer.ps1 -Mode SoloAdmin -Phase DryRun -ManifestPath ".\output\transfer-manifest.json"
.EXAMPLE
    pwsh ./scripts/Start-M365PropertyTransfer.ps1 -Mode SoloAdmin -Phase Execute -ManifestPath ".\output\transfer-manifest.json" -WhatIf
.EXAMPLE
    pwsh ./scripts/Start-M365PropertyTransfer.ps1 -Mode SoloAdmin -Phase Verify -ManifestPath ".\output\transfer-manifest.json"
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [ValidateSet('SoloAdmin', 'CorporateAdmin')]
    [string]$Mode,

    [Parameter(Mandatory)]
    [ValidateSet('Discover', 'DryRun', 'Execute', 'ConfirmOneDrive', 'Verify')]
    [string]$Phase,

    [string]$TenantId,
    [string]$ClientId,
    [string]$CertificateThumbprint,

    [string]$SourceUser,
    [string[]]$TargetUsers,

    [string]$ManifestPath = ".\output\transfer-manifest.json",
    [string]$StatePath = ".\output\transfer-state.json",
    [string]$ReportPath = ".\output\verification-report.json",

    [ValidateSet('Email', 'Teams')]
    [string]$NotifyChannel = 'Email',

    [switch]$UseDeviceCode,
    [switch]$ForceReauth,
    [switch]$IncludeExternalShares,
    [switch]$SendNotifications,
    [switch]$RemoveSourceOwner,
    [switch]$IncludeExchange,
    [switch]$IncludeOneDrive
)

$ErrorActionPreference = 'Stop'
$modulePath = Join-Path $PSScriptRoot "..\src\Modules\M365PropTransfer.psd1"
Import-Module $modulePath -Force

switch ($Phase) {
    'Discover' {
        if (-not $SourceUser -or -not $TargetUsers) {
            throw "-SourceUser and -TargetUsers are required for -Phase Discover."
        }
        Connect-M365TransferSession -Mode $Mode -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint -UseDeviceCode:$UseDeviceCode -ForceReauth:$ForceReauth -IncludeExchange:$IncludeExchange
        $manifest = Invoke-M365UserDiscovery -Mode $Mode -SourceUser $SourceUser -TargetUsers $TargetUsers -OutputPath $ManifestPath -IncludeExternalShares:$IncludeExternalShares

        Write-Host "`n=== Discovery Summary ===" -ForegroundColor Cyan
        Write-Host "OneDrive Used     : $($manifest.properties.oneDrive.usedGB) GB"
        Write-Host "SharedWithMe Items: $($manifest.properties.sharedWithMe.Count)"
        Write-Host "Owned Groups      : $($manifest.properties.ownedGroups.Count)"
        Write-Host "Member Groups     : $($manifest.properties.memberGroups.Count)"
        Write-Host "`nReview and edit '$ManifestPath', then run -Phase DryRun."
    }

    'DryRun' {
        if (-not (Test-Path $ManifestPath)) {
            throw "Manifest not found at '$ManifestPath'. Run -Phase Discover first."
        }
        $manifest = Get-Content -Path $ManifestPath -Raw | ConvertFrom-Json
        $pre = Invoke-M365PreFlightCheck -Manifest $manifest

        Write-Host "`n=== Phase 2: Pre-Flight Validation ===" -ForegroundColor Cyan
        Write-Host "Passed         : $($pre.Passed)"
        Write-Host "Included Groups: $($pre.IncludedGroups) owned, $($pre.IncludedMembers) member"
        Write-Host "Owner Notices  : $($pre.PlannedNotices) consolidated message(s)"
        foreach ($i in $pre.Issues)   { Write-Host "  [ISSUE] $i" -ForegroundColor Red }
        foreach ($w in $pre.Warnings) { Write-Host "  [WARN]  $w" -ForegroundColor Yellow }

        $notices = New-M365SharedWithMeNotice -Manifest $manifest -Channel $NotifyChannel
        Write-Host "`n=== Phase 2: SharedWithMe Owner Notifications Preview ($NotifyChannel) ===" -ForegroundColor Cyan
        foreach ($n in $notices) {
            Write-Host "`nTo: $($n.Recipient) ($($n.ItemCount) item(s))" -ForegroundColor Yellow
            Write-Host "Subject: $($n.Subject)"
            Write-Host $n.Body
            Write-Host ("-" * 60)
        }
    }

    'Execute' {
        if (-not (Test-Path $ManifestPath)) {
            throw "Manifest not found at '$ManifestPath'. Run -Phase Discover first."
        }
        $manifest = Get-Content -Path $ManifestPath -Raw | ConvertFrom-Json

        if (-not $WhatIfPreference) {
            Connect-M365TransferSession -Mode $Mode -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint -UseDeviceCode:$UseDeviceCode -ForceReauth:$ForceReauth -IncludeExchange:$IncludeExchange
        }

        Write-Host "`n=== Phase 3: Executing Property Transfer ($Mode) ===" -ForegroundColor Cyan
        Invoke-M365PropertyTransfer `
            -Manifest $manifest `
            -StatePath $StatePath `
            -NotifyChannel $NotifyChannel `
            -SendNotifications:$SendNotifications `
            -RemoveSourceOwner:$RemoveSourceOwner `
            -IncludeExchange:$IncludeExchange `
            -IncludeOneDrive:$IncludeOneDrive `
            -WhatIf:$WhatIfPreference | Out-Null

        Write-Host "`nExecution pass finished. Run -Phase Verify to check readiness before stripping licenses." -ForegroundColor Green
    }

    'ConfirmOneDrive' {
        if (-not (Test-Path $ManifestPath)) {
            throw "Manifest not found at '$ManifestPath'. Run -Phase Discover first."
        }
        $manifest = Get-Content -Path $ManifestPath -Raw | ConvertFrom-Json
        Confirm-M365OneDriveTransfer -Manifest $manifest -StatePath $StatePath -WhatIf:$WhatIfPreference | Out-Null
        Write-Host "Run -Phase Verify to confirm updated readiness status." -ForegroundColor Cyan
    }

    'Verify' {
        if (-not (Test-Path $ManifestPath)) {
            throw "Manifest not found at '$ManifestPath'. Run -Phase Discover first."
        }
        $manifest = Get-Content -Path $ManifestPath -Raw | ConvertFrom-Json
        $report = Invoke-M365TransferVerification -Manifest $manifest -StatePath $StatePath -ReportPath $ReportPath

        Write-Host "`n=== Phase 3: Post-Transfer Verification ($($report.sourceUser)) ===" -ForegroundColor Cyan
        $report.checks | Format-Table -AutoSize
        $color = if ($report.verdict -eq 'SAFE_TO_DEACTIVATE') { 'Green' } else { 'Yellow' }
        Write-Host "Verdict: $($report.verdict) (Blocked: $($report.blockedCount), Warnings: $($report.warningCount))" -ForegroundColor $color
        Write-Host "Report saved to: $ReportPath"
    }
}
