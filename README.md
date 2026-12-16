# Microsoft-365 Automation & Management

A collection of professional PowerShell scripts designed to automate routine administrative tasks, audit tenant security posture, manage identities and licensing, streamline mailflow and collaboration governance, and handle large-scale cloud file transfers across **Microsoft Entra ID**, **Exchange Online**, **SharePoint Online**, **OneDrive for Business**, and **Microsoft Teams**.

---

## 📋 Table of Contents (All Scripts)

Sorted alphabetically by standardized script name (`Verb-Noun`).

| Script Name | Description | Problem Solved | Category Tag | Permissions |
| :--- | :--- | :--- | :--- | :--- |
| [Audit-EntraIDSecuritySummary](EntraID/Audit-EntraIDSecuritySummary/README.md) | Performs a read-only Entra ID security posture audit aligned with CIS Microsoft 365 Foundations Benchmark with an interactive HTML executive dashboard. | Surfaces risky app consent, guest access, legacy auth, Conditional Access, and break-glass Global Admin gaps. | Security & Audit | Global Reader / Entra ID Admin |
| [Audit-ExchangeSecuritySummary](Exchange/Audit-ExchangeSecuritySummary/README.md) | Runs a non-intrusive Exchange Online security posture audit covering modern auth, mail routing exfiltration, auditing, delegations, and RBAC with HTML reporting. | Exposes silent external forwarding, weak auth baselines, and excessive mailbox/RBAC delegation sprawl. | Security & Audit | Exchange Admin / Global Reader |
| [Audit-SharePoint-Site](SharePoint/Audit-SharePoint-Site/README.md) | Audits SharePoint Online site, library, folder, and item-level permissions with broken inheritance detection, nested group expansion, and CSV/JSON export. | Uncovers overshared libraries, unique item-level permissions, and nested group access across sites. | Security & Audit | SharePoint Admin / Site Admin |
| [Audit-SharePointSecuritySummary](SharePoint/Audit-SharePointSecuritySummary/README.md) | Evaluates tenant-wide SharePoint Online security posture (external sharing, anonymous links, legacy auth, access governance) with an HTML dashboard. | Identifies permissive guest/anonymous sharing policies and governance blind spots across the tenant. | Security & Audit | SharePoint Admin / Global Reader |
| [Enable-OnlineArchive](Exchange/Enable-OnlineArchive/README.md) | Provisions Exchange Online In-Place Archive mailboxes, inspects archive status, and triggers Managed Folder Assistant processing. | Eliminates manual archive enablement and accelerates mailbox offloading for users near quota limits. | Exchange Online | Exchange Admin |
| [Get-M365LicenseReport](EntraID/Get-M365LicenseReport/README.md) | Audits tenant-wide Microsoft 365 SKUs, quota utilization, commercial product names, and `Direct` vs `Inherited` group licensing with CSV/JSON/HTML exports. | Prevents license waste and over-allocation by mapping raw technical SKUs to real user consumption. | Entra ID | Global Reader / License Admin |
| [Get-M365MessageTrace](Exchange/Get-M365MessageTrace/README.md) | Queries Exchange Online Message Trace delivery logs, spam verdicts, and quarantine entries with interactive diagnostics. | Rapidly isolates undelivered, delayed, or quarantined emails without navigating multiple admin portals. | Exchange Online | Exchange Admin |
| [Get-M365UserAccessAudit](EntraID/Get-M365UserAccessAudit/README.md) | Builds a cross-workload user access matrix spanning Entra ID groups, directory roles, PIM, Teams, SharePoint sites, and Exchange mailbox delegations. | Eliminates manual cross-portal correlation during offboarding, role changes, and compliance reviews. | Security & Audit | Global Reader / Exchange Admin |
| [Get-M365Users](EntraID/Get-M365Users/README.md) | Lists and audits licensed Microsoft 365 users via Microsoft Graph and Exchange Online in a grouped, executive-friendly tabular format. | Provides a quick, unified snapshot of active licensed accounts, assigned SKUs, and mailbox status. | Entra ID | Global Reader / User Admin |
| [Get-MailboxSizeAndArchiveDetails](Exchange/Get-MailboxSizeAndArchiveDetails/README.md) | Audits primary and In-Place Archive mailbox sizes, item counts, quotas, and Auto-Expanding Archive telemetry grouped by User vs Shared Mailbox. | Spots mailboxes approaching storage limits before mail delivery failures occur. | Exchange Online | Exchange Admin |
| [Get-SharePointSitesAndUsers](SharePoint/Get-SharePointSitesAndUsers/README.md) | Audits SharePoint Online site collections and aggregates user access into 4 standardized tiers (Site Admins, Owners, Members, Visitors). | Standardizes tenant-wide SharePoint access inventories with pipeline-friendly output. | SharePoint Online | SharePoint Admin |
| [Get-TeamsAndUsers](Teams/Get-TeamsAndUsers/README.md) | Inventories Microsoft Teams, underlying M365 Unified Groups, privacy settings, linked SharePoint URLs, and Owner/Member/Guest hierarchies. | Surfaces Teams sprawl, orphaned teams without active owners, and unmonitored external guests. | Microsoft Teams | Teams Admin / Global Reader |
| [Manage-AutomaticRepliesMailbox](Exchange/Manage-AutomaticRepliesMailbox/README.md) | Audits, schedules, updates, and disables internal/external Out-Of-Office (OOF) automatic replies on Exchange Online mailboxes. | Automates OOF setup for unplanned absences or offboarded employees without signing into their mailbox. | Exchange Online | Exchange Admin |
| [Manage-EntraUserLicenses](EntraID/Manage-EntraUserLicenses/README.md) | Inspects, assigns, and removes Microsoft Entra ID user licenses, displays service plans, and generates SKU utilization reports via Microsoft Graph. | Streamlines day-to-day license lifecycle changes and SKU capacity checks from the command line. | Entra ID | License Admin / User Admin |
| [Manage-ExchangeDistributionLists](Exchange/Manage-ExchangeDistributionLists/README.md) | Audits, inspects, and manages Distribution Lists, Mail-Enabled Security Groups, M365/Teams Groups, and Dynamic Lists including Members and Outlook Owners (`ManagedBy`). | Centralizes group membership and owner delegation workflows across all Exchange group types. | Exchange Online | Exchange Admin |
| [Manage-M365Groups](EntraID/Manage-M365Groups/README.md) | Lists M365 Unified Groups, Distribution Lists, and Security Groups (with Teams status) and adds or removes members and owners. | Reduces repetitive portal clicks when maintaining group memberships across Entra ID and Exchange. | Entra ID | Groups Admin / Exchange Admin |
| [Manage-M365TenantFilterList](Exchange/Manage-M365TenantFilterList/README.md) | Audits, searches, adds, and removes allowed/blocked senders and domains across Anti-Spam inbound policies and Tenant Allow/Block Lists (TABL). | Speeds up phishing domain blocking and false-positive allowlisting across Defender/EXO policies. | Exchange Online | Exchange Admin / Security Admin |
| [Manage-M365UserAccount](EntraID/Manage-M365UserAccount/README.md) | Performs password resets, sign-in blocking/unblocking, active session revocation, email alias management, and user account auditing via Graph. | Consolidates urgent account containment and helpdesk user lifecycle actions into one script. | Entra ID | User Admin / Helpdesk Admin |
| [Manage-MailboxUserAccess](Exchange/Manage-MailboxUserAccess/README.md) | Grants, revokes, and audits `FullAccess` and `SendAs` mailbox delegations with `AutoMapping` and `-Force` controls. | Eliminates manual PowerShell syntax errors and unwanted Outlook AutoMapping when delegating mailboxes. | Exchange Online | Exchange Admin |
| [Manage-MailflowRules](Exchange/Manage-MailflowRules/README.md) | Audits, toggles, and creates Exchange Online Transport (Mail Flow) rules including BCC (`UDW`) redirection rules. | Simplifies mail routing audits and standardized transport rule deployment with clean logging. | Exchange Online | Exchange Admin |
| [Manage-SharePoint-Site](SharePoint/Manage-SharePoint-Site/README.md) | Lists SharePoint sites, audits categorized permissions (Owners, Editors, Viewers), updates user roles, adds users, and safely removes access. | Automates routine SharePoint permission administration without navigating legacy classic settings pages. | SharePoint Online | SharePoint Admin / Site Admin |
| [New-ExchangeSharedMailbox](Exchange/New-ExchangeSharedMailbox/README.md) | Provisions license-free Exchange Online Shared Mailboxes (up to 50 GB) with replication polling and automated `FullAccess` (Outlook AutoMapping), `SendAs`, and `SendOnBehalf` delegation. | Eliminates manual portal provisioning and transient replication failures when creating shared mailboxes and delegating Outlook access. | Exchange Online | Exchange Admin |
| [New-GraphCertificate](EntraID/New-GraphCertificate/New-GraphCertificate.ps1) | Generates self-signed X.509 certificates (`.cer` / `.pfx`) for headless Entra ID App-Only Microsoft Graph authentication. | Eliminates manual `New-SelfSignedCertificate` and export boilerplate when setting up daemon scripts. | Entra ID | User / Local Admin |
| [New-M365User](EntraID/New-M365User/README.md) | Automates Entra ID user provisioning, secure password generation, friendly license assignment, and Microsoft Teams group onboarding. | Standardizes new-hire M365 onboarding into a single repeatable, error-checked workflow. | Entra ID | User Admin / License Admin |
| [New-SharePoint-Site](SharePoint/New-SharePoint-Site/README.md) | Provisions modern Company-Wide preview sites or isolated Empty Sites with designated owners, members, and visitors. | Enforces consistent site templates and initial permission hygiene during SharePoint site creation. | SharePoint Online | SharePoint Admin |
| [Reset-TeamsIdentityCache](Teams/Reset-TeamsIdentityCache/README.md) | Purges New Teams (MSIX) and Classic Teams caches, OneAuth tokens, WAM broker state, and Credential Manager entries with `-WhatIf` support. | Resolves persistent Teams sign-in loops (`AADSTS`, WAM `0x80070002`), stale tenants, and cache corruption. | Microsoft Teams | User / Local Admin |
| [Send-M365Mail](Exchange/Send-M365Mail/README.md) | Sends HTML/text emails with Base64 MIME attachments via Microsoft Graph API using X.509 App-Only certificate or interactive MFA auth. | Replaces deprecated Basic Auth SMTP relay for automated alerts, reports, and scheduled tasks. | Exchange Online | Graph `Mail.Send` / App-Only |
| [set-Mailbox1YearArchivePolicy](Exchange/set-Mailbox1YearArchivePolicy/README.md) | Enables Online Archive (if disabled) and assigns a 1-year archive retention policy to a target Exchange Online mailbox. | Automates retention policy enforcement to keep primary mailboxes below storage thresholds. | Exchange Online | Exchange Admin |
| [Set-UserReportedMessageSettings](Exchange/Set-UserReportedMessageSettings/README.md) | Audits and configures Microsoft Defender / Exchange Online User Reported Message destinations (`MicrosoftOnly`, `MicrosoftAndCustomMailbox`, `CustomMailboxOnly`) across `ReportSubmissionPolicy` and `ReportSubmissionRule`. | Stops phishing reports from flooding personal admin inboxes by routing Outlook user submissions directly to Microsoft and/or a dedicated security shared mailbox. | Security & Audit | Security Admin / Exchange Admin |
| [Sync-OneDriveFolderAndNotify](OneDrive/Sync-OneDriveFolderAndNotify/README.md) | Synchronizes local folders and OneDrive for Business (`TwoWay`, `Upload`, `Download`) with chunked uploads, progress bars, logging, and notifications. | Enables headless or scheduled OneDrive folder synchronization without relying on the GUI sync client. | OneDrive | Graph `Files.ReadWrite` / App-Only |
| [Sync-SharePointLibrary](SharePoint/Sync-SharePointLibrary/README.md) | Maps and synchronizes SharePoint Online document libraries to Windows File Explorer via `odopen://sync?` with tenant auto-discovery and OAuth2 Device Code. | Automates SharePoint library mapping for endpoints without requiring heavy PnP/Graph modules. | SharePoint Online | User / Local Admin |
| [Upload-LargeFilesSession](OneDrive/Upload-LargeFilesSession/README.md) | Uploads large files (up to 250 GB), directory trees, and wildcard sets to OneDrive via Microsoft Graph `createUploadSession` chunking with ETA and App-Only auth. | Overcomes standard 4 MB Graph upload limits for resilient, unattended large backup and archive transfers. | OneDrive | Graph `Files.ReadWrite` / App-Only |

---

## 🚀 Key Features

* **Cross-Workload Automation:** Modular PowerShell tools spanning **Entra ID**, **Exchange Online**, **SharePoint Online**, **OneDrive for Business**, and **Microsoft Teams**.
* **Security & Compliance Auditing:** Read-only enterprise auditing scripts aligned with CIS Benchmark and Microsoft Best Practices, producing standalone interactive HTML executive dashboards.
* **Headless & Interactive Auth:** Supports interactive MFA / OAuth2 Device Code flows as well as unattended Entra ID App-Only (X.509 certificate / client secret) automation for scheduled tasks.
* **Admin-Friendly Standards:** Consistent `Verb-Noun` naming, Comment-Based Help (`Get-Help`), `-WhatIf` dry-run support where applicable, structured logging to `C:\Logs`, and EN/PL operational compatibility.

## 🛠️ Prerequisites

* **PowerShell:** Windows PowerShell 5.1+ or PowerShell 7+ (Core)
* **Core Modules:** Install the required Microsoft 365 modules for the domains you manage:
  ```powershell
  # Microsoft Graph SDK (Entra ID, Licensing, Mail, OneDrive, Teams)
  Install-Module -Name Microsoft.Graph -Scope CurrentUser -Repository PSGallery -Force

  # Exchange Online Management v3+
  Install-Module -Name ExchangeOnlineManagement -Scope CurrentUser -Repository PSGallery -Force

  # SharePoint Online (PnP.PowerShell / SPO Management Shell, as required by specific scripts)
  Install-Module -Name PnP.PowerShell -Scope CurrentUser -Repository PSGallery -Force
  ```
* **Execution Policy:** Must allow local script execution (e.g., `RemoteSigned` for `CurrentUser`):
  ```powershell
  Set-ExecutionPolicy RemoteSigned -Scope CurrentUser
  ```

## 📦 Getting Started

1. **Clone the repository:**
   ```bash
   git clone https://github.com/romanpindela/Microsoft-365.git
   cd Microsoft-365
   ```

2. **Unblock downloaded scripts if needed:**
   ```powershell
   Get-ChildItem -Path . -Filter *.ps1 -Recurse | Unblock-File
   ```

---

## ☁️ Featured Scripts & Tools

### [Manage-EntraUserLicenses](EntraID/Manage-EntraUserLicenses/README.md)
* **Script:** [`Manage-EntraUserLicenses.ps1`](EntraID/Manage-EntraUserLicenses/Manage-EntraUserLicenses.ps1)
* **Author:** Roman Pindela (`roman.pindela@gmail.com`)
* **Description:** Microsoft Graph utility for inspecting user licenses (`Direct` vs `Group` inherited), viewing component service plans, assigning/removing SKUs, and generating tenant license utilization reports.
* **Quick Example:**
  ```powershell
  .\EntraID\Manage-EntraUserLicenses\Manage-EntraUserLicenses.ps1 -UserPrincipalName "john.doe@domain.com" -ShowServicePlans
  ```

### [Manage-ExchangeDistributionLists](Exchange/Manage-ExchangeDistributionLists/README.md)
* **Script:** [`Manage-ExchangeDistributionLists.ps1`](Exchange/Manage-ExchangeDistributionLists/Manage-ExchangeDistributionLists.ps1)
* **Author:** Roman Pindela (`roman.pindela@gmail.com`)
* **Description:** Comprehensive Exchange Online tool to audit, inspect, and manage Distribution Lists, Mail-Enabled Security Groups, Microsoft 365 / Teams Groups, and Dynamic Distribution Lists, including Members and Outlook Owners (`ManagedBy`).
* **Quick Example:**
  ```powershell
  .\Exchange\Manage-ExchangeDistributionLists\Manage-ExchangeDistributionLists.ps1 -ListAll
  .\Exchange\Manage-ExchangeDistributionLists\Manage-ExchangeDistributionLists.ps1 -ListAll -GroupType Teams -Detailed
  ```

### [Get-M365UserAccessAudit](EntraID/Get-M365UserAccessAudit/README.md)
* **Script:** [`Get-M365UserAccessAudit.ps1`](EntraID/Get-M365UserAccessAudit/Get-M365UserAccessAudit.ps1)
* **Author:** Roman Pindela (`roman.pindela@gmail.com`)
* **Description:** Enterprise-grade cross-workload user access audit mapping direct/transitive Entra ID groups, directory roles, PIM eligible roles, Teams, SharePoint sites, and Exchange mailbox delegations into CSV and interactive HTML reports.
* **Quick Example:**
  ```powershell
  .\EntraID\Get-M365UserAccessAudit\Get-M365UserAccessAudit.ps1 -UserPrincipalName "anna.nowak@contoso.com" -IncludeExchangePermissions -IncludePIM
  ```

### [Upload-LargeFilesSession](OneDrive/Upload-LargeFilesSession/README.md)
* **Script:** [`Upload-LargeFilesSession.ps1`](OneDrive/Upload-LargeFilesSession/Upload-LargeFilesSession.ps1)
* **Author:** Roman Pindela (`roman.pindela@gmail.com`)
* **Description:** High-performance resilient uploader for files up to 250 GB, directory trees, and wildcard sets to OneDrive for Business via Microsoft Graph `createUploadSession` chunking with real-time MB/s/ETA progress and App-Only certificate auth.
* **Quick Example:**
  ```powershell
  .\OneDrive\Upload-LargeFilesSession\Upload-LargeFilesSession.ps1 -UserPrincipalName "john.doe@company.com" -TargetFolder "Backups" -Path "C:\Data\database_backup.vhdx"
  ```

### [Manage-SharePoint-Site](SharePoint/Manage-SharePoint-Site/README.md)
* **Script:** [`Manage-SharePoint-Site.ps1`](SharePoint/Manage-SharePoint-Site/Manage-SharePoint-Site.ps1)
* **Author:** Roman Pindela (`roman.pindela@gmail.com`)
* **Description:** SharePoint Online site administration tool for inventory listing, categorized permission auditing (Owners, Editors, Viewers), role modification, user onboarding, and safe access removal.
* **Quick Example:**
  ```powershell
  .\SharePoint\Manage-SharePoint-Site\Manage-SharePoint-Site.ps1 -ListSites
  ```

### Security Audit Suite (`Audit-*`)
* [Audit-EntraIDSecuritySummary](EntraID/Audit-EntraIDSecuritySummary/README.md) (`.\EntraID\Audit-EntraIDSecuritySummary\Audit-EntraIDSecuritySummary.ps1 -OpenReport`)
* [Audit-ExchangeSecuritySummary](Exchange/Audit-ExchangeSecuritySummary/README.md) (`.\Exchange\Audit-ExchangeSecuritySummary\Audit-ExchangeSecuritySummary.ps1 -OpenReport`)
* [Audit-SharePoint-Site](SharePoint/Audit-SharePoint-Site/README.md) (`.\SharePoint\Audit-SharePoint-Site\Audit-SharePoint-Site.ps1 -SiteUrl "https://contoso.sharepoint.com/sites/finance" -Interactive`)
* [Audit-SharePointSecuritySummary](SharePoint/Audit-SharePointSecuritySummary/README.md) (`.\SharePoint\Audit-SharePointSecuritySummary\Audit-SharePointSecuritySummary.ps1 -AdminUrl "https://contoso-admin.sharepoint.com" -Interactive -GenerateHtmlReport`)
