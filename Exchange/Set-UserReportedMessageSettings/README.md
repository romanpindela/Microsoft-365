# Set-UserReportedMessageSettings

[![PowerShell](https://img.shields.io/badge/PowerShell-5.1%20%7C%207%2B-blue.svg)](https://microsoft.com/powershell)
[![Exchange Online](https://img.shields.io/badge/Exchange%20Online-v3.0%2B-0078D4.svg)](https://learn.microsoft.com/powershell/exchange/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](https://opensource.org/licenses/MIT)
[![Version](https://img.shields.io/badge/Version-1.0.0-brightgreen.svg)](#changelog)

Enterprise-grade Exchange Online PowerShell automation script to **audit and configure Microsoft Defender for Office 365 User Reported Message settings** — controlling whether Outlook user-reported phishing, junk, and not-junk emails go directly to **Microsoft only**, to **both Microsoft and an internal reporting mailbox** (e.g., `security@elektrimont.pl`), or to a **custom mailbox only**.

---

## Overview

`Set-UserReportedMessageSettings.ps1` provides a unified, safety-first CLI for managing `ReportSubmissionPolicy` (`DefaultReportSubmissionPolicy`) and `ReportSubmissionRule` (`DefaultReportSubmissionRule`):

- **Read-Only Audit (`-ShowCurrent`)**: Displays the effective destination mode, Microsoft submission flag, custom reporting addresses (Phish / Junk / NotJunk), and submission rule state in a summary mirroring the Microsoft Defender portal (`https://security.microsoft.com/userSubmissionsReportMessage`).
- **Direct to Microsoft Only (`-Destination MicrosoftOnly`)**: Enables `-EnableReportToMicrosoft $true`, consistently disables all three custom reporting flags (`ReportPhishToCustomizedAddress`, `ReportJunkToCustomizedAddress`, `ReportNotJunkToCustomizedAddress`), clears custom addresses (`$null`), and removes any legacy `DefaultReportSubmissionRule`.
- **Microsoft + Internal Shared Mailbox (`-Destination MicrosoftAndCustomMailbox`)**: Pre-validates the target reporting mailbox (e.g., `security@elektrimont.pl`) in Exchange Online, enables both Microsoft telemetry and internal reporting, and idempotently creates or updates `DefaultReportSubmissionRule`.
- **Custom Mailbox Only (`-Destination CustomMailboxOnly`)**: Routes user-reported messages exclusively to a validated internal reporting mailbox while disabling direct submission to Microsoft.
- **Enterprise Hygiene**: Active session reuse, Interactive MFA & App-Only X.509 certificate authentication, `-WhatIf` dry-run support (`SupportsShouldProcess`), `-Force` unattended bypass, structured `[PSCustomObject]` pipeline output (`-PassThru`), and full execution logging to `C:\Logs\`.

---

## Technical Architecture

### Execution Flow

```mermaid
flowchart TD
    A[Start Script] --> B{Help or 0 Args?}
    B -- Yes --> C[Show-ScriptHelp & Exit 0]
    B -- No --> D["Initialize C:\Logs\ Log File"]
    D --> E[Cross-Validate Parameters]
    E --> F{Active EXO Session?}
    F -- Yes --> G[Reuse Session]
    F -- No --> H["Connect-ExchangeOnline (Interactive MFA / App-Only)"]
    G --> I[Query Current ReportSubmissionPolicy & Rule]
    H --> I
    I --> J{ParameterSet}
    J -- Audit --> K[Render Current Settings Summary & Optional PassThru]
    J -- Configure --> L{Requires Custom Mailbox?}
    L -- Yes --> M[Pre-Flight Validate Custom Mailbox via Get-EXORecipient]
    L -- No --> N[Confirm Action / ShouldProcess]
    M --> N
    N --> O["Apply Set-ReportSubmissionPolicy + Rule Create/Update/Remove"]
    O --> P[Re-Read Policy & Render Verification Summary]
    P --> Q[Finally: Optional Disconnect & Close Log]
```

### Directory Layout

```text
Set-UserReportedMessageSettings/
├── Set-UserReportedMessageSettings.ps1   # Main script (UTF-8 with BOM)
├── README.md                             # Documentation (UTF-8)
└── assets/                               # Console screenshots & visual references
```

---

## Prerequisites

1. **PowerShell**: Windows PowerShell 5.1 or PowerShell 7+.
2. **Exchange Online Management Module (v3.0+)**:
   ```powershell
   Install-Module -Name ExchangeOnlineManagement -Scope CurrentUser -Repository PSGallery -Force
   ```
   *(The script automatically attempts to install the module for `CurrentUser` if missing.)*
3. **Permissions**: **Security Administrator**, **Exchange Administrator**, or **Global Administrator** role in Microsoft 365, or an Entra ID App Registration with `Exchange.ManageAsApp` permissions and an X.509 certificate for App-Only authentication.
4. **Unblock Downloaded Script**:
   ```powershell
   Unblock-File -Path ".\Set-UserReportedMessageSettings.ps1"
   ```

---

## Parameters

| Parameter | Type | Aliases | Mandatory | Description |
| :--- | :--- | :--- | :---: | :--- |
| `-ShowCurrent` | `[switch]` | `-Audit`, `-Status`, `-Current` | Audit | Displays current User Reported Message policy and rule without making changes. |
| `-Destination` | `[string]` | `-Mode` | Configure | Target routing mode: `MicrosoftOnly`, `MicrosoftAndCustomMailbox`, or `CustomMailboxOnly`. |
| `-CustomReportingMailbox` | `[string]` | `-ReportingMailbox`, `-Mailbox`, `-Email` | Conditional | Internal reporting mailbox SMTP address (e.g., `security@elektrimont.pl`). Required for `MicrosoftAndCustomMailbox` and `CustomMailboxOnly`. |
| `-PolicyIdentity` | `[string]` | — | No | Report submission policy name. Default: `DefaultReportSubmissionPolicy`. |
| `-RuleIdentity` | `[string]` | — | No | Report submission rule name. Default: `DefaultReportSubmissionRule`. |
| `-PassThru` | `[switch]` | — | No | Emits a structured `[PSCustomObject]` snapshot to the PowerShell pipeline. |
| `-Force` | `[switch]` | — | No | Bypasses interactive `[Y/N]` confirmation prompts. |
| `-WhatIf` | `[switch]` | — | No | Simulates policy and rule changes without applying them (`SupportsShouldProcess`). |
| `-UserPrincipalName` | `[string]` | `-AdminUpn` | No | Administrator UPN hint for interactive MFA sign-in. |
| `-AppId` | `[string]` | — | No | Entra ID App ID for App-Only X.509 certificate authentication. |
| `-CertificateThumbprint` | `[string]` | — | No | Local X.509 certificate thumbprint for App-Only authentication. |
| `-Organization` | `[string]` | — | No | Tenant domain (e.g., `elektrimont.onmicrosoft.com`) for App-Only authentication. |
| `-DisconnectOnExit` | `[switch]` | — | No | Explicitly disconnects the Exchange Online session on exit. |
| `-LogPath` | `[string]` | — | No | Custom directory for execution log files. Default: `C:\Logs`. |
| `-Help` | `[switch]` | `-h` | No | Displays built-in console help screen and exits cleanly. |

---

## Usage Examples

### 1. Audit Current User Reported Message Configuration

```powershell
.\Set-UserReportedMessageSettings.ps1 -ShowCurrent
```

### 2. Route All User-Reported Phishing & Junk Directly to Microsoft Only

```powershell
.\Set-UserReportedMessageSettings.ps1 -Destination MicrosoftOnly
```

### 3. Route User Reports to Both Microsoft and `security@elektrimont.pl`

```powershell
.\Set-UserReportedMessageSettings.ps1 `
    -Destination MicrosoftAndCustomMailbox `
    -CustomReportingMailbox "security@elektrimont.pl"
```

### 4. Dry-Run Simulation (`-WhatIf`) Before Applying Changes

```powershell
.\Set-UserReportedMessageSettings.ps1 `
    -Destination MicrosoftAndCustomMailbox `
    -CustomReportingMailbox "security@elektrimont.pl" `
    -WhatIf
```

### 5. Unattended Switch to `MicrosoftOnly` with Pipeline Output (`-PassThru`)

```powershell
$state = .\Set-UserReportedMessageSettings.ps1 `
    -Destination MicrosoftOnly `
    -Force `
    -PassThru `
    -DisconnectOnExit

$state | Format-List
```

### 6. Unattended Execution Using App-Only X.509 Certificate Authentication

```powershell
.\Set-UserReportedMessageSettings.ps1 `
    -Destination MicrosoftAndCustomMailbox `
    -CustomReportingMailbox "security@elektrimont.pl" `
    -AppId "00000000-0000-0000-0000-000000000000" `
    -CertificateThumbprint "A1B2C3D4E5F6..." `
    -Organization "elektrimont.onmicrosoft.com" `
    -Force `
    -DisconnectOnExit
```

---

## Assets

Place console execution screenshots and visual verification artifacts in the [`assets/`](assets/) directory.

---

## Logging & Troubleshooting

- **Execution Logs**: Every run creates a timestamped log file at:
  ```text
  C:\Logs\<yyyyMMdd-HHmmss>-Set-UserReportedMessageSettings-<COMPUTERNAME>-<USERNAME>.logs
  ```
- **Visual Verification in Microsoft Defender**: After running the script, you can confirm the active setting in the Microsoft Defender portal under **Settings → Email & collaboration → User reported settings**:
  - https://security.microsoft.com/userSubmissionsReportMessage
- **Custom Mailbox Prerequisites**: When using `MicrosoftAndCustomMailbox` or `CustomMailboxOnly`, the target mailbox (e.g., `security@elektrimont.pl`) must already exist in Exchange Online. You can provision a license-free Shared Mailbox using [`New-ExchangeSharedMailbox.ps1`](../New-ExchangeSharedMailbox/README.md).
- **Flag Consistency Rule**: Exchange Online requires `ReportPhishToCustomizedAddress`, `ReportJunkToCustomizedAddress`, and `ReportNotJunkToCustomizedAddress` to be updated consistently in a single `Set-ReportSubmissionPolicy` call — this script enforces that constraint automatically.

---

## Changelog

### v1.0.0 (2026-12-16)
- Initial production release supporting `-ShowCurrent` auditing and `-Destination` configuration (`MicrosoftOnly`, `MicrosoftAndCustomMailbox`, `CustomMailboxOnly`) across `ReportSubmissionPolicy` and `ReportSubmissionRule`, with custom mailbox pre-flight validation, Interactive MFA & App-Only certificate authentication, `-WhatIf`, `-Force`, `-PassThru`, and `C:\Logs\` execution logging.

---

## Author

- **Author**: Roman Pindela
- **Email**: [roman.pindela@gmail.com](mailto:roman.pindela@gmail.com)
- **GitHub**: [https://github.com/romanpindela](https://github.com/romanpindela)
