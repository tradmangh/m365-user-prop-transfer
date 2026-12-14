# M365 User Property Transfer (`m365-user-prop-transfer`)

A safe, auditable PowerShell 7 toolkit for **Microsoft 365 user property & ownership handover** before an old account is license-stripped, deactivated, or deleted.

Built to prevent the most common M365 offboarding failures: stranded OneDrive data, broken Power Automate flows, orphaned Teams/Groups, lost SMTP aliases, and coworkers wondering why shared files disappeared.

---

## Two Operational Modes

| Feature | `SoloAdmin` | `CorporateAdmin` |
|---|---|---|
| **Target Audience** | Solopreneurs & small-business Global Admins (often migrating their own old account) | Enterprise / MSP Global Admins managing offboardings, consolidations, or role splits |
| **Authentication** | Interactive browser / device-code login (no App Registration required) | Delegated Admin or **App-Only** (Entra App + Certificate) with explicit `-TenantId` |
| **Target Mapping** | Guided 1-to-1 handover with sensible defaults | Manifest-driven **1-to-many** role splits (e.g., OneDrive -> User A, Aliases -> User B) |
| **Notifications** | Interactive preview before sending | Mandatory dry-run diff + approval gate + audit log |
| **Extras** | Includes **Workstation SSO/Cache Cleanup Companion** (`scripts/Cleanup-WorkstationM365Cache.ps1`) | Designed for ticketing/change-control pipelines |

---

## 3-Phase Safety Workflow

1. **Phase 1 — `Discover` (Read-Only)**
   - Scans the source user across Entra ID, Exchange Online, OneDrive/SharePoint, Teams, and Power Platform.
   - Queries **files shared *with* the old account** (`/drive/sharedWithMe`) and groups them **by owner** so owners receive one consolidated message instead of spam.
   - Outputs an editable JSON **Transfer Manifest** where individual items or categories can be toggled on/off.
2. **Phase 2 — `DryRun` (Pre-Flight & Preview)**
   - Validates target user licenses, quotas, and SMTP alias collisions.
   - Previews the exact Email or Teams messages that will be sent to file owners.
3. **Phase 3 — `Execute` & `Verify`**
   - Runs idempotent, resumable transfers (`state.json`) and generates a **Post-Transfer Verification Report** confirming it is safe to strip licenses or deactivate the source account.

---

## What It Covers

- **OneDrive & SharePoint:** Server-side file ownership/migration planning, `sharedWithMe` owner outreach (Email/Teams), files shared *by* the old user, and SharePoint Site Collection Admin / Group ownership reassignment.
- **Exchange Online & Calendar:** Secondary SMTP aliases (`ProxyAddresses`), mailbox-to-Shared-Mailbox conversion, `FullAccess` / `SendAs` delegation, forwarding/OOF, and future recurring meetings organized by the source user.
- **Teams & Power Platform:** Team/Channel ownership reassignment and Power Automate flow / Power App ownership inventory (so scheduled flows don't silently break).
- **Entra ID & Workstation:** App Registration ownership checks, license/retention warnings, and an optional local Windows M365 cache cleanup script (`WorkplaceJoin`, `OneAuth`, `TokenBroker`, New Outlook `IdentityMap`).

---

## Prerequisites

- **PowerShell 7.2+** (`pwsh`)
- Required PowerShell modules (install as needed):
  ```powershell
  Install-Module Microsoft.Graph -Scope CurrentUser
  Install-Module ExchangeOnlineManagement -Scope CurrentUser
  Install-Module PnP.PowerShell -Scope CurrentUser
  ```

---

## Quick Start

```powershell
# Phase 1: Read-only discovery (SoloAdmin)
pwsh ./scripts/Start-M365PropertyTransfer.ps1 -Mode SoloAdmin -SourceUser "old@domain.com" -TargetUsers "new@domain.com" -Phase Discover

# Phase 2: Pre-flight validation & SharedWithMe notification preview
pwsh ./scripts/Start-M365PropertyTransfer.ps1 -Mode SoloAdmin -Phase DryRun -ManifestPath "./output/transfer-manifest.json" -NotifyChannel Email

# Phase 3a: Execute transfer (use -WhatIf first; add -IncludeOneDrive / -IncludeExchange / -SendNotifications)
pwsh ./scripts/Start-M365PropertyTransfer.ps1 -Mode SoloAdmin -Phase Execute -ManifestPath "./output/transfer-manifest.json" -IncludeExchange -IncludeOneDrive -WhatIf

# Phase 3b: After server-side OneDrive Move/Copy finishes, confirm it in state.json
pwsh ./scripts/Start-M365PropertyTransfer.ps1 -Mode SoloAdmin -Phase ConfirmOneDrive -ManifestPath "./output/transfer-manifest.json"

# Phase 3c: Verify readiness before stripping licenses / deactivating the old account
pwsh ./scripts/Start-M365PropertyTransfer.ps1 -Mode SoloAdmin -Phase Verify -ManifestPath "./output/transfer-manifest.json"
```

---

## Project Status

- [x] Architecture & `SoloAdmin` / `CorporateAdmin` mode design
- [x] Phase 1: Read-Only Discovery (`Invoke-M365UserDiscovery`) & Manifest export
- [x] Phase 2: Pre-Flight Validation (`Invoke-M365PreFlightCheck`) & `SharedWithMe` digest preview (`New-M365SharedWithMeNotice`)
- [x] Phase 3: Resumable `Execute` (`Invoke-M365PropertyTransfer`, `Send-M365SharedWithMeNotice`) & `Verify` (`Invoke-M365TransferVerification`) with `state.json`
- [x] Workstation M365 Cache Cleanup Companion (`Cleanup-WorkstationM365Cache.ps1`)
- [ ] Extended Discovery: Exchange recurring meetings, outbound OneDrive shares, and Power Automate flow ownership
