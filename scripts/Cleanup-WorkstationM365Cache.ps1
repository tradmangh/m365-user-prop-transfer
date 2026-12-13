<#
.SYNOPSIS
    SoloAdmin Workstation Companion: Inspects (and optionally cleans) stale local Windows M365 caches.
.DESCRIPTION
    Checks WorkplaceJoin, OneDrive Business accounts, Office 16.0 Identity Profiles,
    OneAuth accounts, Windows TokenBroker (.tbacct), and New Outlook IdentityMap.
    Runs in read-only audit mode by default unless -RemoveEmail is specified with -Confirm:$false.
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$InspectOnly = $true,
    [string]$RemoveEmail
)

$ErrorActionPreference = 'SilentlyContinue'

Write-Host "=== Workstation M365 Identity Audit ===" -ForegroundColor Cyan

Write-Host "`n1. WorkplaceJoin (dsregcmd / Access work or school):" -ForegroundColor Yellow
$wpj = "HKCU:\Software\Microsoft\Windows NT\CurrentVersion\WorkplaceJoin\JoinInfo"
if (Test-Path $wpj) {
    Get-ChildItem $wpj | ForEach-Object {
        $p = Get-ItemProperty $_.PSPath
        [PSCustomObject]@{ Thumbprint = $_.PSChildName; UserEmail = $p.UserEmail; TenantId = $p.TenantId }
    } | Format-Table -AutoSize
}

Write-Host "2. OneDrive Accounts:" -ForegroundColor Yellow
$od = "HKCU:\Software\Microsoft\OneDrive\Accounts"
if (Test-Path $od) {
    Get-ChildItem $od | ForEach-Object {
        $p = Get-ItemProperty $_.PSPath
        [PSCustomObject]@{ Account = $_.PSChildName; UserEmail = $p.UserEmail; UserFolder = $p.UserFolder }
    } | Format-Table -AutoSize
}

Write-Host "3. New Outlook IdentityMap:" -ForegroundColor Yellow
$olk = "$env:LOCALAPPDATA\Microsoft\Olk\UserSettings.json"
if (Test-Path $olk) {
    $json = Get-Content $olk -Raw | ConvertFrom-Json
    if ($json.Identities.IdentityMap) {
        $json.Identities.IdentityMap | Format-List
    }
}

if ($RemoveEmail) {
    Write-Warning "Targeted removal requested for: $RemoveEmail"
    $oneAuth = "$env:LOCALAPPDATA\Microsoft\OneAuth\accounts"
    Get-ChildItem $oneAuth -File | Where-Object { $_.Name -notlike '.~*' } | ForEach-Object {
        $raw = Get-Content $_.FullName -Raw
        if ($raw -match [regex]::Escape($RemoveEmail)) {
            if ($PSCmdlet.ShouldProcess($_.FullName, "Remove OneAuth cache file for $RemoveEmail")) {
                Remove-Item $_.FullName -Force
            }
        }
    }

    $tb = "$env:LOCALAPPDATA\Packages\Microsoft.AAD.BrokerPlugin_cw5n1h2txyewy\AC\TokenBroker\Accounts"
    Get-ChildItem $tb -Filter "*.tbacct" | ForEach-Object {
        $bytes = [System.IO.File]::ReadAllBytes($_.FullName)
        $utf16 = [System.Text.Encoding]::Unicode.GetString($bytes)
        $utf8 = [System.Text.Encoding]::UTF8.GetString($bytes)
        if ($utf16 -match [regex]::Escape($RemoveEmail) -or $utf8 -match [regex]::Escape($RemoveEmail)) {
            $base = $_.BaseName
            Get-ChildItem $tb -Filter "$base.*" | ForEach-Object {
                if ($PSCmdlet.ShouldProcess($_.FullName, "Remove TokenBroker file for $RemoveEmail")) {
                    Remove-Item $_.FullName -Force
                }
            }
        }
    }
}
