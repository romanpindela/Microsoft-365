# Manage-ExchangeDistributionLists

[![PowerShell](https://img.shields.io/badge/PowerShell-5.1%20%7C%207%2B-blue.svg)](https://microsoft.com/powershell)
[![Exchange Online](https://img.shields.io/badge/Exchange%20Online-v3.0%2B-0078D4.svg)](https://learn.microsoft.com/powershell/exchange/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](https://opensource.org/licenses/MIT)
[![Version](https://img.shields.io/badge/Version-1.0.0-brightgreen.svg)](#changelog)

Enterprise-grade Exchange Online PowerShell automation script to **audit, inspect, and manage** Distribution Lists, Mail-Enabled Security Groups, Microsoft 365 / Teams Groups, and Dynamic Distribution Lists — including full member tables and **Outlook edit delegation via Owner (`ManagedBy`) management**.

---

## Overview

`Manage-ExchangeDistributionLists.ps1` provides a unified, safety-first CLI for Exchange Online administrators:

- **Unified Tabular Inventory (`-ListAll`)**: Lists Distribution Lists, Mail-Enabled Security Groups, Microsoft 365 Groups, Microsoft Teams-connected Groups, and Dynamic Distribution Lists in a single clean summary table with member/owner counts, external sender policy, and GAL visibility.
- **Deep Detailed Inspection (`-Detailed` / `-GroupIdentity`)**: Displays complete group metadata, dedicated **Owners (`ManagedBy`)** tables, and full **Members** tables — including live preview resolution for Dynamic Distribution Lists (`Get-DynamicDistributionGroupMember` / `RecipientPreviewFilter`).
- **Member Lifecycle Management (`-AddMember`, `-RemoveMember`)**: Supports single or batch multi-user operations with pre-flight identity validation, duplicate protection, `-WhatIf` dry runs, and `-Force` unattended bypass.
- **Outlook Edit Delegation (`-AddOwner`, `-RemoveOwner`)**: Safely appends or removes **Owners (`ManagedBy`)** using `@{ Add = ... }` / `@{ Remove = ... }` (preserving existing owners) so delegated users can edit distribution lists such as `biuro@elektrimont.pl` directly in Microsoft Outlook. Includes orphan-owner protection for Microsoft 365 / Teams Groups.
- **Enterprise Hygiene**: Active session reuse, Interactive MFA & App-Only X.509 certificate authentication, `Write-Progress` indicators, structured `[PSCustomObject]` pipeline output (`-PassThru`), UTF-8 BOM CSV export (`-ExportCsv`), and execution logging to `C:\Logs\`.

---

## Technical Architecture

### Execution Flow

```mermaid
flowchart TD
    A[Start Script] --> B{Help or 0 Args?}
    B -- Yes --> C[Show-ScriptHelp & Exit 0]
    B -- No --> D[Initialize C:\Logs\ Log File]
    D --> E{Active EXO Session?}
    E -- Yes --> F[Reuse Session]
    E -- No --> G[Connect-ExchangeOnline Interactive / App-Only]
    F --> H{ParameterSet}
    G --> H
    H -- List --> I[Query DL / MailSec / M365 & Teams / Dynamic]
    I --> J[Resolve Owners & Members with Write-Progress]
    J --> K[Render Tabular Summary + Optional Detailed Member Tables]
    H -- Inspect --> L[Resolve Single Group + Owners + Members]
    L --> M[Render Detailed Group Card & Tables]
    H -- Modify --> N[Validate Group & User Identities]
    N --> O[Execute Add/Remove Member or Owner with ShouldProcess]
    K --> P[Optional CSV Export & PassThru]
    M --> P
    O --> P
    P --> Q[Finally: Session Cleanup & Close Log]
```

### Directory Layout

```text
Manage-ExchangeDistributionLists/
├── Manage-ExchangeDistributionLists.ps1   # Main script (UTF-8 with BOM)
├── README.md                              # Documentation (UTF-8)
└── assets/                                # Console screenshots & visual references
```

---

## Prerequisites

1. **PowerShell**: Windows PowerShell 5.1 or PowerShell 7+.
2. **Exchange Online Management Module (v3.0+)**:
   ```powershell
   Install-Module -Name ExchangeOnlineManagement -Scope CurrentUser -Force
   ```
   *(The script automatically attempts to install the module for `CurrentUser` if missing.)*
3. **Permissions**: Exchange Administrator (or Global Administrator) role in Microsoft 365, or an Entra ID App Registration with Exchange Online `Exchange.ManageAsApp` permissions for App-Only certificate authentication.
4. **Unblock Downloaded Script**:
   ```powershell
   Unblock-File -Path ".\Manage-ExchangeDistributionLists.ps1"
   ```

---

## Parameters

| Parameter | Type | Aliases | Mandatory | Description |
| :--- | :--- | :--- | :---: | :--- |
| `-ListAll` | `[switch]` | `-List`, `-l` | List | Lists all matching groups in tabular summary format. |
| `-GroupType` | `[string]` | `-Type` | No | Filter: `All` (default), `Distribution`, `MailSecurity`, `Microsoft365`, `Teams`, `Dynamic`. |
| `-Search` | `[string]` | `-Filter` | No | Wildcard/substring filter on DisplayName, Alias, or PrimarySmtpAddress. |
| `-Detailed` | `[switch]` | `-IncludeMembers`, `-d` | No | Expands output to show full Owners and Members tables for every listed group. |
| `-GroupIdentity` | `[string]` | `-Identity`, `-Group`, `-g` | Inspect / Modify | Target group SMTP address, DisplayName, Alias, or GUID. |
| `-UserIdentity` | `[string[]]` | `-User`, `-Member`, `-u` | Modify | One or more target users (UPN, SMTP, or Alias). |
| `-AddMember` | `[switch]` | `-Add` | No | Adds `-UserIdentity` to `-GroupIdentity` as Member(s). |
| `-RemoveMember` | `[switch]` | `-Remove` | No | Removes `-UserIdentity` from `-GroupIdentity` Members. |
| `-AddOwner` | `[switch]` | `-GrantOwner` | No | Grants Owner (`ManagedBy`) rights (enables editing distribution lists in Outlook). |
| `-RemoveOwner` | `[switch]` | `-RevokeOwner` | No | Revokes Owner (`ManagedBy`) rights. |
| `-ExportCsv` | `[string]` | `-CsvPath` | No | Exports summary or flattened detailed membership rows to UTF-8 BOM CSV. |
| `-PassThru` | `[switch]` | — | No | Emits structured `[PSCustomObject]` objects to the pipeline. |
| `-Force` | `[switch]` | — | No | Bypasses interactive `[Y/N]` confirmation prompts. |
| `-WhatIf` | `[switch]` | — | No | Simulates modification actions without applying changes (`SupportsShouldProcess`). |
| `-UserPrincipalName` | `[string]` | `-AdminUpn` | No | Admin UPN hint for interactive MFA sign-in. |
| `-AppId` | `[string]` | — | No | Entra ID App ID for App-Only X.509 certificate authentication. |
| `-CertificateThumbprint` | `[string]` | — | No | X.509 certificate thumbprint for App-Only authentication. |
| `-Organization` | `[string]` | — | No | Tenant domain (e.g., `contoso.onmicrosoft.com`) for App-Only authentication. |
| `-DisconnectOnExit` | `[switch]` | — | No | Explicitly disconnects the Exchange Online session on exit. |
| `-LogPath` | `[string]` | — | No | Custom log directory (default: `C:\Logs`). |
| `-Help` | `[switch]` | `-h` | No | Displays built-in console help screen and exits cleanly. |

---

## Usage Examples

### 1. List All Groups in Tabular Format

```powershell
.\Manage-ExchangeDistributionLists.ps1 -ListAll
```

### 2. List Only Microsoft Teams or Dynamic Distribution Lists with Full Member Tables

```powershell
.\Manage-ExchangeDistributionLists.ps1 -ListAll -GroupType Teams -Detailed
.\Manage-ExchangeDistributionLists.ps1 -ListAll -GroupType Dynamic -Detailed
```

### 3. Inspect a Specific Distribution List (Metadata, Owners, and All Members)

```powershell
.\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl"
```

### 4. Add or Remove Employees from a Distribution List

```powershell
# Add single or multiple employees
.\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl" -UserIdentity "jan.kowalski@elektrimont.pl" -AddMember
.\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl" -UserIdentity "jan.kowalski@elektrimont.pl","anna.nowak@elektrimont.pl" -AddMember -Force

# Remove employee (dry-run first with -WhatIf)
.\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl" -UserIdentity "jan.kowalski@elektrimont.pl" -RemoveMember -WhatIf
.\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl" -UserIdentity "jan.kowalski@elektrimont.pl" -RemoveMember
```

### 5. Grant a User Permission to Edit a Distribution List in Outlook (`ManagedBy` / Owner)

```powershell
# Adds user as Owner without overwriting existing owners
.\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl" -UserIdentity "anna.nowak@elektrimont.pl" -AddOwner

# Revoke Owner rights
.\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl" -UserIdentity "anna.nowak@elektrimont.pl" -RemoveOwner
```

### 6. Export Full Membership Audit to CSV

```powershell
.\Manage-ExchangeDistributionLists.ps1 -ListAll -Detailed -ExportCsv "C:\Reports\Exchange-Groups-Detailed.csv"
```

### 7. Unattended App-Only Execution (X.509 Certificate)

```powershell
.\Manage-ExchangeDistributionLists.ps1 -ListAll -AppId "00000000-0000-0000-0000-000000000000" -CertificateThumbprint "A1B2C3D4..." -Organization "elektrimont.onmicrosoft.com" -ExportCsv "C:\Reports\Groups.csv"
```

---

## Assets

Store execution screenshots or console capture examples inside the [`assets/`](./assets/) directory.

---

## Logging & Troubleshooting

- **Log Location**: Every operational run creates a timestamped log file in `C:\Logs\`:
  ```text
  C:\Logs\<yyyyMMdd-HHmmss>-Manage-ExchangeDistributionLists-<COMPUTERNAME>-<USERNAME>.logs
  ```
- **Dynamic Distribution Lists**: Manual member addition/removal is intentionally blocked by Exchange Online because membership is calculated dynamically via `RecipientFilter`. Use `-GroupIdentity <ddg>` to inspect the active `RecipientFilter` and live resolved members.
- **Outlook Edit Propagation**: After granting `-AddOwner`, Outlook Desktop may take up to 24 hours (or an Offline Address Book refresh) to reflect edit permissions; Outlook on the Web (OWA) reflects changes within minutes.
- **Orphan Protection**: Removing the sole owner of a Microsoft 365 / Teams group is automatically blocked. Assign another owner with `-AddOwner` first.

---

## Changelog

### v1.0.0 (2026-11-26)
- Initial production release.
- Added unified tabular and detailed member/owner auditing for Distribution Lists, Mail-Enabled Security Groups, Microsoft 365 / Teams Groups, and Dynamic Distribution Lists.
- Added `-AddMember`, `-RemoveMember`, `-AddOwner`, and `-RemoveOwner` (`ManagedBy`) with `-WhatIf`, `-Force`, orphan protection, CSV export, and `C:\Logs\` logging.

---

## Author

| Field | Details |
| :--- | :--- |
| **Author** | Roman Pindela |
| **Email** | roman.pindela@gmail.com |
| **GitHub** | [https://github.com/romanpindela](https://github.com/romanpindela) |
