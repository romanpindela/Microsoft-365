# New-ExchangeSharedMailbox

[![PowerShell](https://img.shields.io/badge/PowerShell-5.1%20%7C%207%2B-blue.svg)](https://microsoft.com/powershell)
[![Exchange Online](https://img.shields.io/badge/Exchange%20Online-v3.0%2B-0078D4.svg)](https://learn.microsoft.com/powershell/exchange/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](https://opensource.org/licenses/MIT)
[![Version](https://img.shields.io/badge/Version-1.0.0-brightgreen.svg)](#changelog)

Enterprise-grade Exchange Online PowerShell automation script to **provision license-free Shared Mailboxes (up to 50 GB)** and delegate **`FullAccess` (with Outlook AutoMapping enabled by default)**, **`SendAs`**, and **`SendOnBehalf`** permissions to designated users.

---

## Overview

`New-ExchangeSharedMailbox.ps1` provides a universal, idempotent, safety-first CLI for Exchange Online administrators provisioning shared mailboxes such as `security@elektrimont.pl`:

- **License-Free Shared Mailbox Provisioning**: Creates a new Exchange Online Shared Mailbox (`New-Mailbox -Shared`, up to 50 GB without requiring a Microsoft 365 license) or safely reuses an existing Shared Mailbox when re-run to add delegates or update settings.
- **Automatic Replication Polling**: Waits with a `Write-Progress` indicator until Exchange Online finishes replicating the newly created mailbox before assigning permissions, preventing transient object-not-found errors.
- **Automatic Outlook Appearance (`AutoMapping`)**: Grants `FullAccess` with `-AutoMapping $true` by default so the shared mailbox automatically appears in delegated users' Microsoft Outlook clients (with an optional `-DisableAutoMapping` switch).
- **Flexible Delegation (`FullAccess`, `SendAs`, `SendOnBehalf`)**: Pre-validates every target user against Exchange Online before making changes, supports `-GrantSendAsToFullAccess` for single-pass setup, and automatically enables `MessageCopyForSentAsEnabled` / `MessageCopyForSendOnBehalfEnabled` so sent messages are retained in the Shared Mailbox Sent Items folder.
- **Enterprise Hygiene**: Active session reuse, Interactive MFA & App-Only X.509 certificate authentication, `-WhatIf` dry-run support (`SupportsShouldProcess`), `-Force` unattended bypass, structured `[PSCustomObject]` pipeline output (`-PassThru`), and full execution logging to `C:\Logs\`.

---

## Technical Architecture

### Execution Flow

```mermaid
flowchart TD
    A[Start Script] --> B{Help or 0 Args?}
    B -- Yes --> C[Show-ScriptHelp & Exit 0]
    B -- No --> D["Initialize C:\Logs\ Log File"]
    D --> E{Active EXO Session?}
    E -- Yes --> F[Reuse Session]
    E -- No --> G["Connect-ExchangeOnline (Interactive MFA / App-Only)"]
    F --> H[Pre-Flight Validate Target Users]
    G --> H
    H --> I{Shared Mailbox Exists?}
    I -- No --> J["New-Mailbox -Shared (ShouldProcess)"]
    J --> K[Wait-MailboxReplication with Write-Progress]
    I -- Yes --> L[Verify RecipientTypeDetails == SharedMailbox]
    K --> M[Configure Optional GAL Visibility & Sent Items Copy]
    L --> M
    M --> N["Grant FullAccess (AutoMapping), SendAs, SendOnBehalf"]
    N --> O[Render Console Summary & Optional PassThru Object]
    O --> P[Finally: Optional Disconnect & Close Log]
```

### Directory Layout

```text
New-ExchangeSharedMailbox/
├── New-ExchangeSharedMailbox.ps1   # Main script (UTF-8 with BOM)
├── README.md                       # Documentation (UTF-8)
└── assets/                         # Console screenshots & visual references
```

---

## Prerequisites

1. **PowerShell**: Windows PowerShell 5.1 or PowerShell 7+.
2. **Exchange Online Management Module (v3.0+)**:
   ```powershell
   Install-Module -Name ExchangeOnlineManagement -Scope CurrentUser -Repository PSGallery -Force
   ```
   *(The script automatically attempts to install the module for `CurrentUser` if missing.)*
3. **Permissions**: **Exchange Administrator** (or Global Administrator) role in Microsoft 365, or an Entra ID App Registration with `Exchange.ManageAsApp` permissions and an X.509 certificate for App-Only authentication.
4. **Unblock Downloaded Script**:
   ```powershell
   Unblock-File -Path ".\New-ExchangeSharedMailbox.ps1"
   ```

---

## Parameters

| Parameter | Type | Aliases | Mandatory | Description |
| :--- | :--- | :--- | :---: | :--- |
| `-PrimarySmtpAddress` | `[string]` | `-Email`, `-Mailbox`, `-Identity` | Yes | Primary SMTP email address of the Shared Mailbox (e.g., `security@elektrimont.pl`). |
| `-DisplayName` | `[string]` | — | No | Display name shown in Outlook and GAL. Defaults to the resolved Alias if omitted. |
| `-Alias` | `[string]` | — | No | Exchange alias (`a-z`, `0-9`, `.`, `_`, `-`). Auto-derived from `-PrimarySmtpAddress` if omitted. |
| `-FullAccessUsers` | `[string[]]` | `-Users`, `-Members`, `-Delegates` | No | One or more users to grant `FullAccess` permission (appears automatically in Outlook). |
| `-DisableAutoMapping` | `[switch]` | — | No | Disables Outlook AutoMapping (`-AutoMapping $false`) for `FullAccess` grants. |
| `-SendAsUsers` | `[string[]]` | — | No | One or more users to grant `SendAs` permission. |
| `-GrantSendAsToFullAccess` | `[switch]` | `-GrantSendAs` | No | Grants `SendAs` to all users specified in `-FullAccessUsers`. |
| `-SendOnBehalfUsers` | `[string[]]` | — | No | One or more users to grant `SendOnBehalf` permission (appends without overwriting existing delegates). |
| `-SkipSentItemsCopy` | `[switch]` | — | No | Skips enabling `MessageCopyForSentAsEnabled` and `MessageCopyForSendOnBehalfEnabled`. |
| `-HideFromAddressLists` | `[switch]` | `-HideFromGAL` | No | Hides the Shared Mailbox from the Exchange Global Address List (GAL). |
| `-ReplicationTimeoutSeconds` | `[int]` | — | No | Max wait time (10–300 s) for Exchange Online replication after creation. Default: `90`. |
| `-PassThru` | `[switch]` | — | No | Emits a structured `[PSCustomObject]` summary to the PowerShell pipeline. |
| `-Force` | `[switch]` | — | No | Bypasses interactive `[Y/N]` confirmation prompts. |
| `-WhatIf` | `[switch]` | — | No | Simulates creation and delegation without applying changes (`SupportsShouldProcess`). |
| `-UserPrincipalName` | `[string]` | `-AdminUpn` | No | Administrator UPN hint for interactive MFA sign-in. |
| `-AppId` | `[string]` | — | No | Entra ID App ID for App-Only X.509 certificate authentication. |
| `-CertificateThumbprint` | `[string]` | — | No | Local X.509 certificate thumbprint for App-Only authentication. |
| `-Organization` | `[string]` | — | No | Tenant domain (e.g., `elektrimont.onmicrosoft.com`) for App-Only authentication. |
| `-DisconnectOnExit` | `[switch]` | — | No | Explicitly disconnects the Exchange Online session on exit. |
| `-LogPath` | `[string]` | — | No | Custom directory for execution log files. Default: `C:\Logs`. |
| `-Help` | `[switch]` | `-h` | No | Displays built-in console help screen and exits cleanly. |

---

## Usage Examples

### 1. Create `security@elektrimont.pl` and Auto-Map It in Outlook

```powershell
.\New-ExchangeSharedMailbox.ps1 `
    -PrimarySmtpAddress "security@elektrimont.pl" `
    -DisplayName "Security & Phishing Reports" `
    -FullAccessUsers "roman.pindela@elektrimont.pl"
```

### 2. Provision `security@elektrimont.pl` for Multiple Users with `FullAccess` + `SendAs` (Unattended)

```powershell
.\New-ExchangeSharedMailbox.ps1 `
    -PrimarySmtpAddress "security@elektrimont.pl" `
    -DisplayName "Security & Phishing Reports" `
    -FullAccessUsers "roman.pindela@elektrimont.pl","it.support@elektrimont.pl" `
    -GrantSendAsToFullAccess `
    -Force
```

### 3. Dry-Run Simulation (`-WhatIf`) Before Applying Changes

```powershell
.\New-ExchangeSharedMailbox.ps1 `
    -PrimarySmtpAddress "security@elektrimont.pl" `
    -DisplayName "Security & Phishing Reports" `
    -FullAccessUsers "roman.pindela@elektrimont.pl" `
    -WhatIf
```

### 4. Hide from Global Address List & Return Structured Pipeline Object (`-PassThru`)

```powershell
$result = .\New-ExchangeSharedMailbox.ps1 `
    -PrimarySmtpAddress "security@elektrimont.pl" `
    -DisplayName "Security & Phishing Reports" `
    -FullAccessUsers "roman.pindela@elektrimont.pl" `
    -HideFromAddressLists `
    -PassThru

$result | Format-List
```

### 5. Unattended Execution Using App-Only X.509 Certificate Authentication

```powershell
.\New-ExchangeSharedMailbox.ps1 `
    -PrimarySmtpAddress "security@elektrimont.pl" `
    -DisplayName "Security & Phishing Reports" `
    -FullAccessUsers "roman.pindela@elektrimont.pl" `
    -AppId "00000000-0000-0000-0000-000000000000" `
    -CertificateThumbprint "A1B2C3D4E5F6..." `
    -Organization "elektrimont.onmicrosoft.com" `
    -Force `
    -DisconnectOnExit
```

---

## Assets

### Built-in Console Help (Standard Run / `-Help`)
![Standard run help output](assets/Standard_run.jpg)

### Provisioning `security@elektrimont.pl` Shared Mailbox
![Creating security@elektrimont.pl shared mailbox](assets/Creating_sucurity_sharedInbox.jpg)

---

## Logging & Troubleshooting

- **Execution Logs**: Every run creates a timestamped log file at:
  ```text
  C:\Logs\<yyyyMMdd-HHmmss>-New-ExchangeSharedMailbox-<COMPUTERNAME>-<USERNAME>.logs
  ```
- **Outlook AutoMapping Delay**: After `FullAccess` with AutoMapping is granted, Microsoft Outlook Desktop and New Outlook typically display the shared mailbox automatically within **15–60 minutes** (restarting Outlook can speed up discovery).
- **Outlook on the Web (OWA)**: Shared mailboxes do not auto-map in OWA; users add them once via right-clicking **Folders** → **Add shared folder or mailbox** → `security@elektrimont.pl`.
- **Replication Timeout**: If Exchange Online takes longer than 90 seconds to replicate a brand-new mailbox, increase `-ReplicationTimeoutSeconds` (up to `300`) or simply re-run the same command — the script is idempotent and will detect the existing mailbox and apply permissions.
- **Address Conflict Protection**: If the target SMTP address already belongs to a `UserMailbox` or distribution group, the script aborts safely with an explicit error instead of modifying an unrelated recipient.

---

## Changelog

### v1.0.0 (2026-12-16)
- Initial production release with license-free Shared Mailbox provisioning, Exchange Online replication polling, `FullAccess` (with Outlook AutoMapping), `SendAs`, `SendOnBehalf`, Sent Items copy configuration, GAL visibility control, Interactive MFA & App-Only certificate authentication, `-WhatIf` support, `-PassThru`, and `C:\Logs\` execution logging.

---

## Author

- **Author**: Roman Pindela
- **Email**: [roman.pindela@gmail.com](mailto:roman.pindela@gmail.com)
- **GitHub**: [https://github.com/romanpindela](https://github.com/romanpindela)
