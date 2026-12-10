<#
.SYNOPSIS
    Audits, inspects, and manages Exchange Online Distribution Lists, Mail-Enabled Security Groups,
    Microsoft 365 / Teams Groups, and Dynamic Distribution Lists, including Members and Outlook Owners (ManagedBy).

.DESCRIPTION
    Enterprise-grade Exchange Online PowerShell automation tool engineered for Microsoft 365 administrators.
    Provides unified visibility and lifecycle management across all mail-enabled group types in Exchange Online:
      - Distribution Lists (MailUniversalDistributionGroup)
      - Mail-Enabled Security Groups (MailUniversalSecurityGroup)
      - Microsoft 365 Groups & Microsoft Teams-connected Groups (UnifiedGroup)
      - Dynamic Distribution Lists (DynamicDistributionGroup)

    Key capabilities:
      1. Tabular inventory (-ListAll) with filtering by group type (-GroupType) and search keyword (-Search).
      2. Deep detailed inspection (-Detailed or -GroupIdentity) displaying full metadata, Owners (ManagedBy),
         and complete Member tables (including live preview resolution for Dynamic Distribution Lists).
      3. Member management (-AddMember / -RemoveMember) with multi-user batch support, pre-flight identity validation,
         duplicate prevention, -WhatIf support, and -Force automation bypass.
      4. Owner delegation (-AddOwner / -RemoveOwner) to grant or revoke ManagedBy rights so designated users can
         edit distribution list membership directly in Microsoft Outlook (e.g., biuro@elektrimont.pl), preserving
         existing owners and preventing orphaned Microsoft 365 groups.
      5. Structured [PSCustomObject] pipeline output (-PassThru) and UTF-8 CSV reporting (-ExportCsv).
      6. Dual authentication (Interactive MFA & App-Only X.509 Certificate), active session reuse,
         Write-Progress reporting, and full execution logging to C:\Logs\.

.PARAMETER ListAll
    Switch parameter. Lists all matching mail-enabled groups in tabular format.
    Aliases: -List, -l.

.PARAMETER GroupType
    Filters listed groups by category. Valid values: All (default), Distribution, MailSecurity,
    Microsoft365, Teams, Dynamic.
    Alias: -Type.

.PARAMETER Search
    Optional substring or wildcard filter matched against DisplayName, Alias, and PrimarySmtpAddress.
    Alias: -Filter.

.PARAMETER Detailed
    Switch parameter. Expands output to display detailed group metadata, Owners (ManagedBy),
    and complete Member tables for each group.
    Aliases: -IncludeMembers, -d.

.PARAMETER GroupIdentity
    Target group identity (Primary SMTP address, DisplayName, Alias, or GUID) to inspect or modify.
    Aliases: -Identity, -Group, -g.

.PARAMETER UserIdentity
    One or more user identities (UPN, Primary SMTP address, or Alias) to add or remove as Member or Owner.
    Aliases: -User, -Member, -u.

.PARAMETER AddMember
    Switch parameter. Adds the specified user(s) to the target group as Member(s).
    Alias: -Add.

.PARAMETER RemoveMember
    Switch parameter. Removes the specified user(s) from the target group Members.
    Alias: -Remove.

.PARAMETER AddOwner
    Switch parameter. Grants the Owner (ManagedBy) role to the specified user(s), enabling them to
    manage distribution list membership directly in Microsoft Outlook without overwriting existing owners.
    Alias: -GrantOwner.

.PARAMETER RemoveOwner
    Switch parameter. Revokes the Owner (ManagedBy) role from the specified user(s).
    Alias: -RevokeOwner.

.PARAMETER ExportCsv
    Optional file path to export either the summary table or flattened detailed membership records to CSV (UTF-8 BOM).
    Alias: -CsvPath.

.PARAMETER PassThru
    Switch parameter. Emits structured [PSCustomObject] results to the PowerShell pipeline.

.PARAMETER Force
    Switch parameter. Bypasses interactive confirmation prompts for unattended automation.

.PARAMETER UserPrincipalName
    Optional administrator UPN hint for interactive Exchange Online MFA authentication.
    Alias: -AdminUpn.

.PARAMETER AppId
    Entra ID Application (Client) ID for App-Only X.509 certificate authentication.

.PARAMETER CertificateThumbprint
    Local X.509 certificate thumbprint for App-Only authentication.

.PARAMETER Organization
    Microsoft 365 tenant domain (e.g., contoso.onmicrosoft.com) required for App-Only authentication.

.PARAMETER DisconnectOnExit
    Switch parameter. Explicitly disconnects the Exchange Online session during cleanup in the finally block.

.PARAMETER LogPath
    Directory path for execution log files. Defaults to C:\Logs.

.PARAMETER Help
    Displays custom console help, syntax examples, and author metadata, then exits cleanly.
    Alias: -h.

.EXAMPLE
    .\Manage-ExchangeDistributionLists.ps1 -ListAll
    Displays a tabular summary of all Distribution Lists, Mail-Enabled Security Groups, M365/Teams Groups, and Dynamic Lists.

.EXAMPLE
    .\Manage-ExchangeDistributionLists.ps1 -ListAll -GroupType Teams -Detailed
    Displays detailed metadata, Owners, and full Member lists for all Microsoft Teams-connected groups.

.EXAMPLE
    .\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl"
    Displays detailed properties, Owners (ManagedBy), and full Member table for biuro@elektrimont.pl.

.EXAMPLE
    .\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl" -UserIdentity "jan.kowalski@elektrimont.pl" -AddMember
    Adds jan.kowalski@elektrimont.pl as a member of biuro@elektrimont.pl.

.EXAMPLE
    .\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl" -UserIdentity "anna.nowak@elektrimont.pl" -AddOwner
    Grants Owner (ManagedBy) rights to anna.nowak@elektrimont.pl so she can edit biuro@elektrimont.pl in Outlook.

.EXAMPLE
    .\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl" -UserIdentity "jan.kowalski@elektrimont.pl" -RemoveMember -WhatIf
    Simulates removing jan.kowalski@elektrimont.pl from biuro@elektrimont.pl without making changes.

.EXAMPLE
    .\Manage-ExchangeDistributionLists.ps1 -ListAll -Detailed -ExportCsv "C:\Reports\EXO-Groups-Members.csv"
    Audits all groups with full membership details and exports a flattened CSV report.

.NOTES
    Author: Roman Pindela
    Email: roman.pindela@gmail.com
    GitHub: https://github.com/romanpindela
    Version: 1.0.0
    Last Modified: 2026-11-26
    Compatibility: Windows PowerShell 5.1 & PowerShell 7+
    Required Module: ExchangeOnlineManagement (v3.0.0+)
#>

[CmdletBinding(DefaultParameterSetName = 'Help', SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(ParameterSetName = 'List', Mandatory = $true)]
    [Alias('List', 'l')]
    [switch]$ListAll,

    [Parameter(ParameterSetName = 'List')]
    [Alias('Type')]
    [ValidateSet('All', 'Distribution', 'MailSecurity', 'Microsoft365', 'Teams', 'Dynamic')]
    [string]$GroupType = 'All',

    [Parameter(ParameterSetName = 'List')]
    [Alias('Filter')]
    [string]$Search,

    [Parameter(ParameterSetName = 'List')]
    [Parameter(ParameterSetName = 'Inspect')]
    [Alias('IncludeMembers', 'd')]
    [switch]$Detailed,

    [Parameter(ParameterSetName = 'Inspect', Mandatory = $true, Position = 0)]
    [Parameter(ParameterSetName = 'Modify', Mandatory = $true, Position = 0)]
    [Alias('Identity', 'Group', 'g')]
    [ValidateNotNullOrEmpty()]
    [string]$GroupIdentity,

    [Parameter(ParameterSetName = 'Modify', Mandatory = $true, Position = 1)]
    [Alias('User', 'Member', 'u')]
    [ValidateNotNullOrEmpty()]
    [string[]]$UserIdentity,

    [Parameter(ParameterSetName = 'Modify')]
    [Alias('Add')]
    [switch]$AddMember,

    [Parameter(ParameterSetName = 'Modify')]
    [Alias('Remove')]
    [switch]$RemoveMember,

    [Parameter(ParameterSetName = 'Modify')]
    [Alias('GrantOwner')]
    [switch]$AddOwner,

    [Parameter(ParameterSetName = 'Modify')]
    [Alias('RevokeOwner')]
    [switch]$RemoveOwner,

    [Parameter(ParameterSetName = 'List')]
    [Parameter(ParameterSetName = 'Inspect')]
    [Alias('CsvPath')]
    [ValidateNotNullOrEmpty()]
    [string]$ExportCsv,

    [Parameter(ParameterSetName = 'List')]
    [Parameter(ParameterSetName = 'Inspect')]
    [Parameter(ParameterSetName = 'Modify')]
    [switch]$PassThru,

    [Parameter(ParameterSetName = 'Modify')]
    [switch]$Force,

    [Parameter(ParameterSetName = 'List')]
    [Parameter(ParameterSetName = 'Inspect')]
    [Parameter(ParameterSetName = 'Modify')]
    [Alias('AdminUpn')]
    [string]$UserPrincipalName,

    [Parameter(ParameterSetName = 'List')]
    [Parameter(ParameterSetName = 'Inspect')]
    [Parameter(ParameterSetName = 'Modify')]
    [string]$AppId,

    [Parameter(ParameterSetName = 'List')]
    [Parameter(ParameterSetName = 'Inspect')]
    [Parameter(ParameterSetName = 'Modify')]
    [string]$CertificateThumbprint,

    [Parameter(ParameterSetName = 'List')]
    [Parameter(ParameterSetName = 'Inspect')]
    [Parameter(ParameterSetName = 'Modify')]
    [string]$Organization,

    [Parameter(ParameterSetName = 'List')]
    [Parameter(ParameterSetName = 'Inspect')]
    [Parameter(ParameterSetName = 'Modify')]
    [switch]$DisconnectOnExit,

    [Parameter(ParameterSetName = 'List')]
    [Parameter(ParameterSetName = 'Inspect')]
    [Parameter(ParameterSetName = 'Modify')]
    [ValidateNotNullOrEmpty()]
    [string]$LogPath = 'C:\Logs',

    [Parameter(ParameterSetName = 'Help')]
    [Alias('h')]
    [switch]$Help
)

begin {
    Set-StrictMode -Version Latest
    $ErrorActionPreference = 'Stop'

    $script:ScriptName = 'Manage-ExchangeDistributionLists'
    $script:ScriptVersion = '1.0.0'
    $script:LogFile = $null
    $script:SessionOpenedByScript = $false
    $script:RecipientCache = @{}

    #region Helper Functions

    function Show-ScriptHelp {
        [CmdletBinding()]
        param()

        $helpText = @"
================================================================================
  SCRIPT  : Manage-ExchangeDistributionLists.ps1
  VERSION : 1.0.0
  AUTHOR  : Roman Pindela
  CONTACT : roman.pindela@gmail.com | https://github.com/romanpindela
================================================================================

DESCRIPTION:
    Audits, inspects, and manages Exchange Online Distribution Lists,
    Mail-Enabled Security Groups, Microsoft 365 / Teams Groups, and Dynamic
    Distribution Lists. Supports tabular summaries, deep member/owner listings,
    adding/removing members, and delegating Outlook edit rights via Owners (ManagedBy).

USAGE PATTERNS:
    1. List all groups (tabular summary):
       .\Manage-ExchangeDistributionLists.ps1 -ListAll

    2. Filter by type & search keyword (All | Distribution | MailSecurity | Microsoft365 | Teams | Dynamic):
       .\Manage-ExchangeDistributionLists.ps1 -ListAll -GroupType Distribution -Search "biuro"

    3. Detailed inventory with complete member & owner tables:
       .\Manage-ExchangeDistributionLists.ps1 -ListAll -Detailed

    4. Inspect a single group (metadata, Owners, full Members list):
       .\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl"

    5. Add or remove member(s):
       .\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl" -UserIdentity "user@domain.com" -AddMember
       .\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl" -UserIdentity "user@domain.com" -RemoveMember

    6. Grant or revoke Owner (ManagedBy) for Outlook editing:
       .\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl" -UserIdentity "manager@domain.com" -AddOwner
       .\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl" -UserIdentity "manager@domain.com" -RemoveOwner

    7. Export report to CSV / Dry-Run with -WhatIf:
       .\Manage-ExchangeDistributionLists.ps1 -ListAll -Detailed -ExportCsv "C:\Reports\Groups.csv"
       .\Manage-ExchangeDistributionLists.ps1 -GroupIdentity "biuro@elektrimont.pl" -UserIdentity "u@d.com" -RemoveMember -WhatIf

AUTHENTICATION:
    - Reuses an active Exchange Online PowerShell v3+ session automatically.
    - Interactive MFA: pass optional -UserPrincipalName "admin@domain.com".
    - App-Only Certificate: pass -AppId, -CertificateThumbprint, and -Organization.

LOGGING:
    All operational runs are logged to:
    C:\Logs\<yyyyMMdd-HHmmss>-Manage-ExchangeDistributionLists-<COMPUTER>-<USER>.logs
================================================================================
"@
        Write-Information -MessageData $helpText -InformationAction Continue
    }

    function Initialize-LogFile {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [string]$DirectoryPath
        )

        if (-not (Test-Path -Path $DirectoryPath -PathType Container)) {
            $null = New-Item -Path $DirectoryPath -ItemType Directory -Force
        }

        $timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
        $computerName = $env:COMPUTERNAME
        $userName = $env:USERNAME
        $fileName = '{0}-{1}-{2}-{3}.logs' -f $timestamp, $script:ScriptName, $computerName, $userName
        $script:LogFile = Join-Path -Path $DirectoryPath -ChildPath $fileName

        $header = @(
            '================================================================================'
            "Log Initialized : $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
            "Script          : $($script:ScriptName).ps1 (v$($script:ScriptVersion))"
            "Host / User     : $computerName / $userName"
            "PowerShell      : $($PSVersionTable.PSVersion)"
            '================================================================================'
        )
        Set-Content -Path $script:LogFile -Value $header -Encoding UTF8
    }

    function Write-Log {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [string]$Message,

            [Parameter(Mandatory = $false)]
            [ValidateSet('INFO', 'SUCCESS', 'WARNING', 'ERROR', 'DEBUG')]
            [string]$Level = 'INFO',

            [Parameter(Mandatory = $false)]
            [switch]$Silent
        )

        $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        $logEntry = '[{0}] [{1}] {2}' -f $timestamp, $Level, $Message

        if ($script:LogFile) {
            try {
                Add-Content -Path $script:LogFile -Value $logEntry -Encoding UTF8
            }
            catch {
                Write-Warning "Failed to write to log file '$($script:LogFile)': $($_.Exception.Message)"
            }
        }

        if (-not $Silent) {
            switch ($Level) {
                'INFO'    { Write-Information -MessageData "[*] $Message" -InformationAction Continue }
                'SUCCESS' { Write-Information -MessageData "[+] $Message" -InformationAction Continue }
                'WARNING' { Write-Warning $Message }
                'ERROR'   { Write-Error $Message -ErrorAction Continue }
                'DEBUG'   { Write-Verbose $Message }
            }
        }
    }

    function Get-SafePropertyValue {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $false)]
            [object]$InputObject,

            [Parameter(Mandatory = $true)]
            [string]$PropertyName,

            [Parameter(Mandatory = $false)]
            [object]$DefaultValue = $null
        )

        if ($null -eq $InputObject) {
            return $DefaultValue
        }

        $prop = $InputObject.PSObject.Properties[$PropertyName]
        if ($null -ne $prop -and $null -ne $prop.Value) {
            return $prop.Value
        }

        return $DefaultValue
    }

    function Connect-ExchangeOnlineSession {
        [CmdletBinding()]
        param(
            [string]$AdminUpn,
            [string]$ClientAppId,
            [string]$CertThumbprint,
            [string]$TenantOrg
        )

        $module = Get-Module -ListAvailable -Name 'ExchangeOnlineManagement' | Sort-Object Version -Descending | Select-Object -First 1
        if ($null -eq $module) {
            Write-Log -Message 'ExchangeOnlineManagement module not found. Installing for CurrentUser...' -Level 'WARNING'
            Install-Module -Name 'ExchangeOnlineManagement' -Scope CurrentUser -Force -AllowClobber
        }

        Import-Module -Name 'ExchangeOnlineManagement' -ErrorAction Stop

        # Check for an existing active Exchange Online v3+ session
        $hasActiveSession = $false
        if (Get-Command -Name 'Get-ConnectionInformation' -ErrorAction SilentlyContinue) {
            $connections = @(Get-ConnectionInformation | Where-Object { $_.State -eq 'Connected' })
            if ($connections.Count -gt 0) {
                $hasActiveSession = $true
                $orgName = Get-SafePropertyValue -InputObject $connections[0] -PropertyName 'Organization' -DefaultValue 'Active Tenant'
                Write-Log -Message "Reusing active Exchange Online session ($orgName)." -Level 'SUCCESS'
            }
        }

        if (-not $hasActiveSession) {
            $connectParams = @{
                ShowBanner = $false
            }

            $isAppOnly = (-not [string]::IsNullOrWhiteSpace($ClientAppId)) -or (-not [string]::IsNullOrWhiteSpace($CertThumbprint))
            if ($isAppOnly) {
                if ([string]::IsNullOrWhiteSpace($ClientAppId) -or [string]::IsNullOrWhiteSpace($CertThumbprint) -or [string]::IsNullOrWhiteSpace($TenantOrg)) {
                    throw 'App-Only authentication requires -AppId, -CertificateThumbprint, and -Organization.'
                }
                Write-Log -Message "Connecting to Exchange Online using App-Only X.509 Certificate (Org: $TenantOrg)..." -Level 'INFO'
                $connectParams['AppId'] = $ClientAppId
                $connectParams['CertificateThumbprint'] = $CertThumbprint
                $connectParams['Organization'] = $TenantOrg
            }
            else {
                Write-Log -Message 'Connecting to Exchange Online via Interactive MFA...' -Level 'INFO'
                if (-not [string]::IsNullOrWhiteSpace($AdminUpn)) {
                    $connectParams['UserPrincipalName'] = $AdminUpn
                }
            }

            Connect-ExchangeOnline @connectParams
            $script:SessionOpenedByScript = $true
            Write-Log -Message 'Connected to Exchange Online successfully.' -Level 'SUCCESS'
        }
    }

    function Resolve-RecipientDisplay {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [string]$Identity
        )

        if ([string]::IsNullOrWhiteSpace($Identity)) {
            return $null
        }

        $key = $Identity.Trim().ToLowerInvariant()
        if ($script:RecipientCache.ContainsKey($key)) {
            return $script:RecipientCache[$key]
        }

        try {
            $recipient = Get-EXORecipient -Identity $Identity -ErrorAction Stop
            $resolved = [PSCustomObject]@{
                DisplayName        = [string](Get-SafePropertyValue -InputObject $recipient -PropertyName 'DisplayName' -DefaultValue $Identity)
                PrimarySmtpAddress = [string](Get-SafePropertyValue -InputObject $recipient -PropertyName 'PrimarySmtpAddress' -DefaultValue $Identity)
                RecipientType      = [string](Get-SafePropertyValue -InputObject $recipient -PropertyName 'RecipientTypeDetails' -DefaultValue 'Unknown')
            }
            $script:RecipientCache[$key] = $resolved
            return $resolved
        }
        catch {
            $fallback = [PSCustomObject]@{
                DisplayName        = $Identity
                PrimarySmtpAddress = $Identity
                RecipientType      = 'Unresolved'
            }
            $script:RecipientCache[$key] = $fallback
            return $fallback
        }
    }

    function Get-GroupOwnerDetails {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [PSCustomObject]$GroupRecord
        )

        $owners = [System.Collections.Generic.List[PSCustomObject]]::new()

        if ($GroupRecord.Category -in @('Microsoft365', 'Teams')) {
            $rawOwners = @(Get-UnifiedGroupLinks -Identity $GroupRecord.PrimarySmtpAddress -LinkType Owners -ResultSize Unlimited -ErrorAction SilentlyContinue)
            foreach ($owner in $rawOwners) {
                $owners.Add([PSCustomObject]@{
                    DisplayName        = [string](Get-SafePropertyValue -InputObject $owner -PropertyName 'DisplayName' -DefaultValue $owner.Name)
                    PrimarySmtpAddress = [string](Get-SafePropertyValue -InputObject $owner -PropertyName 'PrimarySmtpAddress' -DefaultValue '')
                    RecipientType      = [string](Get-SafePropertyValue -InputObject $owner -PropertyName 'RecipientTypeDetails' -DefaultValue 'UserMailbox')
                })
            }
        }
        else {
            $managedByList = @(Get-SafePropertyValue -InputObject $GroupRecord.RawObject -PropertyName 'ManagedBy' -DefaultValue @())
            foreach ($mgr in $managedByList) {
                $mgrStr = [string]$mgr
                if (-not [string]::IsNullOrWhiteSpace($mgrStr)) {
                    $resolved = Resolve-RecipientDisplay -Identity $mgrStr
                    if ($null -ne $resolved) {
                        $owners.Add($resolved)
                    }
                }
            }
        }

        return @($owners)
    }

    function Get-GroupMemberDetails {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [PSCustomObject]$GroupRecord,

            [Parameter(Mandatory = $false)]
            [PSCustomObject[]]$Owners = @()
        )

        $ownerEmails = @{}
        foreach ($own in @($Owners)) {
            if (-not [string]::IsNullOrWhiteSpace($own.PrimarySmtpAddress)) {
                $ownerEmails[$own.PrimarySmtpAddress.ToLowerInvariant()] = $true
            }
        }

        $members = [System.Collections.Generic.List[PSCustomObject]]::new()

        switch ($GroupRecord.Category) {
            { $_ -in @('Distribution', 'MailSecurity') } {
                $rawMembers = @(Get-DistributionGroupMember -Identity $GroupRecord.PrimarySmtpAddress -ResultSize Unlimited -ErrorAction SilentlyContinue)
                foreach ($m in $rawMembers) {
                    $smtp = [string](Get-SafePropertyValue -InputObject $m -PropertyName 'PrimarySmtpAddress' -DefaultValue '')
                    $isOwner = (-not [string]::IsNullOrWhiteSpace($smtp)) -and $ownerEmails.ContainsKey($smtp.ToLowerInvariant())
                    $members.Add([PSCustomObject]@{
                        DisplayName        = [string](Get-SafePropertyValue -InputObject $m -PropertyName 'DisplayName' -DefaultValue $m.Name)
                        PrimarySmtpAddress = $smtp
                        RecipientType      = [string](Get-SafePropertyValue -InputObject $m -PropertyName 'RecipientTypeDetails' -DefaultValue (Get-SafePropertyValue -InputObject $m -PropertyName 'RecipientType' -DefaultValue 'Unknown'))
                        Role               = if ($isOwner) { 'Owner & Member' } else { 'Member' }
                    })
                }
            }
            { $_ -in @('Microsoft365', 'Teams') } {
                $rawMembers = @(Get-UnifiedGroupLinks -Identity $GroupRecord.PrimarySmtpAddress -LinkType Members -ResultSize Unlimited -ErrorAction SilentlyContinue)
                foreach ($m in $rawMembers) {
                    $smtp = [string](Get-SafePropertyValue -InputObject $m -PropertyName 'PrimarySmtpAddress' -DefaultValue '')
                    $isOwner = (-not [string]::IsNullOrWhiteSpace($smtp)) -and $ownerEmails.ContainsKey($smtp.ToLowerInvariant())
                    $members.Add([PSCustomObject]@{
                        DisplayName        = [string](Get-SafePropertyValue -InputObject $m -PropertyName 'DisplayName' -DefaultValue $m.Name)
                        PrimarySmtpAddress = $smtp
                        RecipientType      = [string](Get-SafePropertyValue -InputObject $m -PropertyName 'RecipientTypeDetails' -DefaultValue 'UserMailbox')
                        Role               = if ($isOwner) { 'Owner & Member' } else { 'Member' }
                    })
                }
            }
            'Dynamic' {
                $rawMembers = @()
                if (Get-Command -Name 'Get-DynamicDistributionGroupMember' -ErrorAction SilentlyContinue) {
                    $rawMembers = @(Get-DynamicDistributionGroupMember -Identity $GroupRecord.PrimarySmtpAddress -ResultSize Unlimited -ErrorAction SilentlyContinue)
                }
                else {
                    $filter = Get-SafePropertyValue -InputObject $GroupRecord.RawObject -PropertyName 'RecipientFilter'
                    if (-not [string]::IsNullOrWhiteSpace($filter)) {
                        $rawMembers = @(Get-Recipient -RecipientPreviewFilter $filter -ResultSize Unlimited -ErrorAction SilentlyContinue)
                    }
                }

                foreach ($m in $rawMembers) {
                    $smtp = [string](Get-SafePropertyValue -InputObject $m -PropertyName 'PrimarySmtpAddress' -DefaultValue '')
                    $members.Add([PSCustomObject]@{
                        DisplayName        = [string](Get-SafePropertyValue -InputObject $m -PropertyName 'DisplayName' -DefaultValue $m.Name)
                        PrimarySmtpAddress = $smtp
                        RecipientType      = [string](Get-SafePropertyValue -InputObject $m -PropertyName 'RecipientTypeDetails' -DefaultValue (Get-SafePropertyValue -InputObject $m -PropertyName 'RecipientType' -DefaultValue 'Unknown'))
                        Role               = 'Dynamic Member'
                    })
                }
            }
        }

        return @($members | Sort-Object -Property DisplayName)
    }

    function Get-ExchangeGroupCatalog {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [string]$TypeFilter,

            [Parameter(Mandatory = $false)]
            [string]$SearchPattern
        )

        $catalog = [System.Collections.Generic.List[PSCustomObject]]::new()

        # 1. Distribution Lists & Mail-Enabled Security Groups
        if ($TypeFilter -in @('All', 'Distribution', 'MailSecurity')) {
            Write-Progress -Activity 'Querying Exchange Online Groups' -Status 'Fetching Distribution & Mail-Enabled Security Groups...' -PercentComplete 15
            Write-Log -Message 'Querying Distribution Lists and Mail-Enabled Security Groups...' -Level 'INFO'

            $distGroups = @(Get-DistributionGroup -ResultSize Unlimited)
            foreach ($dg in $distGroups) {
                $recType = [string](Get-SafePropertyValue -InputObject $dg -PropertyName 'RecipientTypeDetails' -DefaultValue '')
                $isSec = ($recType -eq 'MailUniversalSecurityGroup')
                $category = if ($isSec) { 'MailSecurity' } else { 'Distribution' }
                $label = if ($isSec) { 'Mail-Enabled Security' } else { 'Distribution List' }

                if ($TypeFilter -eq 'Distribution' -and $category -ne 'Distribution') { continue }
                if ($TypeFilter -eq 'MailSecurity' -and $category -ne 'MailSecurity') { continue }

                $catalog.Add([PSCustomObject]@{
                    Category                       = $category
                    GroupType                      = $label
                    DisplayName                    = [string]$dg.DisplayName
                    Alias                          = [string]$dg.Alias
                    PrimarySmtpAddress             = [string]$dg.PrimarySmtpAddress
                    TeamsEnabled                   = $false
                    ExternalSendersAllowed         = -not [bool](Get-SafePropertyValue -InputObject $dg -PropertyName 'RequireSenderAuthenticationEnabled' -DefaultValue $true)
                    HiddenFromGAL                  = [bool](Get-SafePropertyValue -InputObject $dg -PropertyName 'HiddenFromAddressListsEnabled' -DefaultValue $false)
                    ModerationEnabled              = [bool](Get-SafePropertyValue -InputObject $dg -PropertyName 'ModerationEnabled' -DefaultValue $false)
                    RecipientFilter                = $null
                    RawObject                      = $dg
                })
            }
        }

        # 2. Microsoft 365 Groups & Teams-connected Groups
        if ($TypeFilter -in @('All', 'Microsoft365', 'Teams')) {
            Write-Progress -Activity 'Querying Exchange Online Groups' -Status 'Fetching Microsoft 365 & Teams Groups...' -PercentComplete 50
            Write-Log -Message 'Querying Microsoft 365 and Teams-connected Groups...' -Level 'INFO'

            $unifiedGroups = @(Get-UnifiedGroup -ResultSize Unlimited)
            foreach ($ug in $unifiedGroups) {
                $provOptions = @(Get-SafePropertyValue -InputObject $ug -PropertyName 'ResourceProvisioningOptions' -DefaultValue @())
                $isTeams = $provOptions -contains 'Team'
                $category = if ($isTeams) { 'Teams' } else { 'Microsoft365' }
                $label = if ($isTeams) { 'Teams (M365 Group)' } else { 'Microsoft 365 Group' }

                if ($TypeFilter -eq 'Teams' -and (-not $isTeams)) { continue }

                $catalog.Add([PSCustomObject]@{
                    Category                       = $category
                    GroupType                      = $label
                    DisplayName                    = [string]$ug.DisplayName
                    Alias                          = [string]$ug.Alias
                    PrimarySmtpAddress             = [string]$ug.PrimarySmtpAddress
                    TeamsEnabled                   = $isTeams
                    ExternalSendersAllowed         = -not [bool](Get-SafePropertyValue -InputObject $ug -PropertyName 'RequireSenderAuthenticationEnabled' -DefaultValue $true)
                    HiddenFromGAL                  = [bool](Get-SafePropertyValue -InputObject $ug -PropertyName 'HiddenFromAddressListsEnabled' -DefaultValue $false)
                    ModerationEnabled              = [bool](Get-SafePropertyValue -InputObject $ug -PropertyName 'ModerationEnabled' -DefaultValue $false)
                    RecipientFilter                = $null
                    RawObject                      = $ug
                })
            }
        }

        # 3. Dynamic Distribution Lists
        if ($TypeFilter -in @('All', 'Dynamic')) {
            Write-Progress -Activity 'Querying Exchange Online Groups' -Status 'Fetching Dynamic Distribution Lists...' -PercentComplete 80
            Write-Log -Message 'Querying Dynamic Distribution Lists...' -Level 'INFO'

            $dynGroups = @(Get-DynamicDistributionGroup -ResultSize Unlimited)
            foreach ($ddg in $dynGroups) {
                $catalog.Add([PSCustomObject]@{
                    Category                       = 'Dynamic'
                    GroupType                      = 'Dynamic Distribution'
                    DisplayName                    = [string]$ddg.DisplayName
                    Alias                          = [string]$ddg.Alias
                    PrimarySmtpAddress             = [string]$ddg.PrimarySmtpAddress
                    TeamsEnabled                   = $false
                    ExternalSendersAllowed         = -not [bool](Get-SafePropertyValue -InputObject $ddg -PropertyName 'RequireSenderAuthenticationEnabled' -DefaultValue $true)
                    HiddenFromGAL                  = [bool](Get-SafePropertyValue -InputObject $ddg -PropertyName 'HiddenFromAddressListsEnabled' -DefaultValue $false)
                    ModerationEnabled              = [bool](Get-SafePropertyValue -InputObject $ddg -PropertyName 'ModerationEnabled' -DefaultValue $false)
                    RecipientFilter                = [string](Get-SafePropertyValue -InputObject $ddg -PropertyName 'RecipientFilter' -DefaultValue '')
                    RawObject                      = $ddg
                })
            }
        }

        Write-Progress -Activity 'Querying Exchange Online Groups' -Completed

        $results = @($catalog)
        if (-not [string]::IsNullOrWhiteSpace($SearchPattern)) {
            $pattern = if ($SearchPattern -match '\*') { $SearchPattern } else { "*$SearchPattern*" }
            $results = @(
                $results | Where-Object {
                    $_.DisplayName -like $pattern -or
                    $_.PrimarySmtpAddress -like $pattern -or
                    $_.Alias -like $pattern
                }
            )
        }

        return @($results | Sort-Object -Property GroupType, DisplayName)
    }

    function Resolve-SingleExchangeGroup {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [string]$Identity
        )

        # 1. Try DistributionGroup / Mail-Enabled Security Group
        try {
            $dg = Get-DistributionGroup -Identity $Identity -ErrorAction Stop
            $recType = [string](Get-SafePropertyValue -InputObject $dg -PropertyName 'RecipientTypeDetails' -DefaultValue '')
            $isSec = ($recType -eq 'MailUniversalSecurityGroup')
            return [PSCustomObject]@{
                Category               = if ($isSec) { 'MailSecurity' } else { 'Distribution' }
                GroupType              = if ($isSec) { 'Mail-Enabled Security' } else { 'Distribution List' }
                DisplayName            = [string]$dg.DisplayName
                Alias                  = [string]$dg.Alias
                PrimarySmtpAddress     = [string]$dg.PrimarySmtpAddress
                TeamsEnabled           = $false
                ExternalSendersAllowed = -not [bool](Get-SafePropertyValue -InputObject $dg -PropertyName 'RequireSenderAuthenticationEnabled' -DefaultValue $true)
                HiddenFromGAL          = [bool](Get-SafePropertyValue -InputObject $dg -PropertyName 'HiddenFromAddressListsEnabled' -DefaultValue $false)
                ModerationEnabled      = [bool](Get-SafePropertyValue -InputObject $dg -PropertyName 'ModerationEnabled' -DefaultValue $false)
                RecipientFilter        = $null
                RawObject              = $dg
            }
        }
        catch {
            Write-Log -Message "Group '$Identity' not found as DistributionGroup. Checking UnifiedGroup..." -Level 'DEBUG' -Silent
        }

        # 2. Try Microsoft 365 / Teams UnifiedGroup
        try {
            $ug = Get-UnifiedGroup -Identity $Identity -ErrorAction Stop
            $provOptions = @(Get-SafePropertyValue -InputObject $ug -PropertyName 'ResourceProvisioningOptions' -DefaultValue @())
            $isTeams = $provOptions -contains 'Team'
            return [PSCustomObject]@{
                Category               = if ($isTeams) { 'Teams' } else { 'Microsoft365' }
                GroupType              = if ($isTeams) { 'Teams (M365 Group)' } else { 'Microsoft 365 Group' }
                DisplayName            = [string]$ug.DisplayName
                Alias                  = [string]$ug.Alias
                PrimarySmtpAddress     = [string]$ug.PrimarySmtpAddress
                TeamsEnabled           = $isTeams
                ExternalSendersAllowed = -not [bool](Get-SafePropertyValue -InputObject $ug -PropertyName 'RequireSenderAuthenticationEnabled' -DefaultValue $true)
                HiddenFromGAL          = [bool](Get-SafePropertyValue -InputObject $ug -PropertyName 'HiddenFromAddressListsEnabled' -DefaultValue $false)
                ModerationEnabled      = [bool](Get-SafePropertyValue -InputObject $ug -PropertyName 'ModerationEnabled' -DefaultValue $false)
                RecipientFilter        = $null
                RawObject              = $ug
            }
        }
        catch {
            Write-Log -Message "Group '$Identity' not found as UnifiedGroup. Checking DynamicDistributionGroup..." -Level 'DEBUG' -Silent
        }

        # 3. Try DynamicDistributionGroup
        try {
            $ddg = Get-DynamicDistributionGroup -Identity $Identity -ErrorAction Stop
            return [PSCustomObject]@{
                Category               = 'Dynamic'
                GroupType              = 'Dynamic Distribution'
                DisplayName            = [string]$ddg.DisplayName
                Alias                  = [string]$ddg.Alias
                PrimarySmtpAddress     = [string]$ddg.PrimarySmtpAddress
                TeamsEnabled           = $false
                ExternalSendersAllowed = -not [bool](Get-SafePropertyValue -InputObject $ddg -PropertyName 'RequireSenderAuthenticationEnabled' -DefaultValue $true)
                HiddenFromGAL          = [bool](Get-SafePropertyValue -InputObject $ddg -PropertyName 'HiddenFromAddressListsEnabled' -DefaultValue $false)
                ModerationEnabled      = [bool](Get-SafePropertyValue -InputObject $ddg -PropertyName 'ModerationEnabled' -DefaultValue $false)
                RecipientFilter        = [string](Get-SafePropertyValue -InputObject $ddg -PropertyName 'RecipientFilter' -DefaultValue '')
                RawObject              = $ddg
            }
        }
        catch {
            throw "Target group '$Identity' was not found across Distribution Lists, Mail-Enabled Security Groups, Microsoft 365/Teams Groups, or Dynamic Distribution Lists."
        }
    }

    function Format-GroupDetailedView {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [PSCustomObject]$EnrichedGroup
        )

        $divider = '=' * 86
        $subDivider = '-' * 86

        Write-Information -MessageData "`n$divider" -InformationAction Continue
        Write-Information -MessageData ("  GROUP       : {0}  [{1}]" -f $EnrichedGroup.DisplayName, $EnrichedGroup.GroupType) -InformationAction Continue
        Write-Information -MessageData ("  SMTP        : {0}  (Alias: {1})" -f $EnrichedGroup.PrimarySmtpAddress, $EnrichedGroup.Alias) -InformationAction Continue
        Write-Information -MessageData ("  SETTINGS    : ExternalSenders={0} | HiddenFromGAL={1} | Moderated={2} | Teams={3}" -f $EnrichedGroup.ExternalSendersAllowed, $EnrichedGroup.HiddenFromGAL, $EnrichedGroup.ModerationEnabled, $EnrichedGroup.TeamsEnabled) -InformationAction Continue
        Write-Information -MessageData ("  COUNTS      : Owners={0} | Members={1}" -f $EnrichedGroup.OwnerCount, $EnrichedGroup.MemberCount) -InformationAction Continue

        if (-not [string]::IsNullOrWhiteSpace($EnrichedGroup.RecipientFilter)) {
            Write-Information -MessageData ("  DYN FILTER  : {0}" -f $EnrichedGroup.RecipientFilter) -InformationAction Continue
        }

        Write-Information -MessageData $subDivider -InformationAction Continue
        Write-Information -MessageData '  OWNERS (ManagedBy - Outlook Edit Access):' -InformationAction Continue
        if (@($EnrichedGroup.OwnerObjects).Count -gt 0) {
            $ownerTable = ($EnrichedGroup.OwnerObjects | Format-Table -Property DisplayName, PrimarySmtpAddress, RecipientType -AutoSize | Out-String).TrimEnd()
            Write-Information -MessageData $ownerTable -InformationAction Continue
        }
        else {
            Write-Information -MessageData '    (No owners assigned)' -InformationAction Continue
        }

        Write-Information -MessageData $subDivider -InformationAction Continue
        Write-Information -MessageData '  MEMBERS:' -InformationAction Continue
        if (@($EnrichedGroup.MemberObjects).Count -gt 0) {
            $memberTable = ($EnrichedGroup.MemberObjects | Format-Table -Property DisplayName, PrimarySmtpAddress, RecipientType, Role -AutoSize | Out-String).TrimEnd()
            Write-Information -MessageData $memberTable -InformationAction Continue
        }
        else {
            Write-Information -MessageData '    (No members found)' -InformationAction Continue
        }
    }

    function Export-ReportToCsv {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [string]$Path,

            [Parameter(Mandatory = $true)]
            [PSCustomObject[]]$EnrichedGroups,

            [Parameter(Mandatory = $false)]
            [switch]$IncludeMemberRows
        )

        $parentDir = Split-Path -Path $Path -Parent
        if (-not [string]::IsNullOrWhiteSpace($parentDir) -and (-not (Test-Path -Path $parentDir -PathType Container))) {
            $null = New-Item -Path $parentDir -ItemType Directory -Force
        }

        $exportRows = [System.Collections.Generic.List[PSCustomObject]]::new()

        if ($IncludeMemberRows) {
            foreach ($grp in $EnrichedGroups) {
                if (@($grp.MemberObjects).Count -eq 0) {
                    $exportRows.Add([PSCustomObject]@{
                        GroupType              = $grp.GroupType
                        GroupDisplayName       = $grp.DisplayName
                        GroupSmtp              = $grp.PrimarySmtpAddress
                        Owners                 = $grp.Owners
                        ExternalSendersAllowed = $grp.ExternalSendersAllowed
                        HiddenFromGAL          = $grp.HiddenFromGAL
                        MemberDisplayName      = '(None)'
                        MemberSmtp             = ''
                        MemberRecipientType    = ''
                        MemberRole             = ''
                    })
                }
                else {
                    foreach ($m in $grp.MemberObjects) {
                        $exportRows.Add([PSCustomObject]@{
                            GroupType              = $grp.GroupType
                            GroupDisplayName       = $grp.DisplayName
                            GroupSmtp              = $grp.PrimarySmtpAddress
                            Owners                 = $grp.Owners
                            ExternalSendersAllowed = $grp.ExternalSendersAllowed
                            HiddenFromGAL          = $grp.HiddenFromGAL
                            MemberDisplayName      = $m.DisplayName
                            MemberSmtp             = $m.PrimarySmtpAddress
                            MemberRecipientType    = $m.RecipientType
                            MemberRole             = $m.Role
                        })
                    }
                }
            }
        }
        else {
            foreach ($grp in $EnrichedGroups) {
                $exportRows.Add([PSCustomObject]@{
                    GroupType              = $grp.GroupType
                    DisplayName            = $grp.DisplayName
                    PrimarySmtpAddress     = $grp.PrimarySmtpAddress
                    Alias                  = $grp.Alias
                    MemberCount            = $grp.MemberCount
                    OwnerCount             = $grp.OwnerCount
                    Owners                 = $grp.Owners
                    ExternalSendersAllowed = $grp.ExternalSendersAllowed
                    HiddenFromGAL          = $grp.HiddenFromGAL
                    TeamsEnabled           = $grp.TeamsEnabled
                    RecipientFilter        = $grp.RecipientFilter
                })
            }
        }

        $csvLines = @($exportRows | ConvertTo-Csv -NoTypeInformation)
        $utf8Bom = New-Object System.Text.UTF8Encoding($true)
        [System.IO.File]::WriteAllLines($Path, $csvLines, $utf8Bom)
        Write-Log -Message "Exported $($exportRows.Count) row(s) to CSV: $Path" -Level 'SUCCESS'
    }

    function Confirm-InteractiveAction {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [string]$PromptMessage,

            [Parameter(Mandatory = $false)]
            [switch]$Bypass
        )

        if ($Bypass) {
            return $true
        }

        $answer = Read-Host -Prompt "$PromptMessage [Y/N]"
        return ($answer -match '^(Y|Yes|T|Tak)$')
    }

    #endregion Helper Functions

    # Show help and exit cleanly when -Help is specified or no parameters are supplied
    if ($Help -or $PSBoundParameters.Count -eq 0) {
        Show-ScriptHelp
        exit 0
    }

    # Validate Modify action switches before opening Exchange Online session
    if ($PSCmdlet.ParameterSetName -eq 'Modify') {
        $actionCount = @($AddMember, $RemoveMember, $AddOwner, $RemoveOwner | Where-Object { $_ }).Count
        if ($actionCount -eq 0) {
            throw 'When specifying -UserIdentity, you must also specify one action switch: -AddMember, -RemoveMember, -AddOwner, or -RemoveOwner.'
        }
        if ($AddMember -and $RemoveMember) {
            throw 'Cannot specify both -AddMember and -RemoveMember in the same invocation.'
        }
        if ($AddOwner -and $RemoveOwner) {
            throw 'Cannot specify both -AddOwner and -RemoveOwner in the same invocation.'
        }
    }

    Initialize-LogFile -DirectoryPath $LogPath
    Write-Log -Message "Execution started. ParameterSet: $($PSCmdlet.ParameterSetName)" -Level 'INFO'
}

process {
    try {
        Connect-ExchangeOnlineSession -AdminUpn $UserPrincipalName -ClientAppId $AppId -CertThumbprint $CertificateThumbprint -TenantOrg $Organization

        switch ($PSCmdlet.ParameterSetName) {
            'List' {
                $rawCatalog = @(Get-ExchangeGroupCatalog -TypeFilter $GroupType -SearchPattern $Search)
                Write-Log -Message "Found $($rawCatalog.Count) matching group(s)." -Level 'INFO'

                if ($rawCatalog.Count -eq 0) {
                    Write-Log -Message 'No groups matched the specified criteria.' -Level 'WARNING'
                    return
                }

                $enrichedList = [System.Collections.Generic.List[PSCustomObject]]::new()
                $total = $rawCatalog.Count
                $index = 0

                foreach ($grp in $rawCatalog) {
                    $index++
                    $pct = [int](($index / $total) * 100)
                    Write-Progress -Activity 'Resolving Group Owners & Members' -Status "[$index/$total] $($grp.DisplayName) ($($grp.PrimarySmtpAddress))" -PercentComplete $pct

                    $ownerObjects = @(Get-GroupOwnerDetails -GroupRecord $grp)
                    $memberObjects = @(Get-GroupMemberDetails -GroupRecord $grp -Owners $ownerObjects)
                    $ownerSummary = if ($ownerObjects.Count -gt 0) {
                        ($ownerObjects | ForEach-Object { if ($_.PrimarySmtpAddress) { $_.PrimarySmtpAddress } else { $_.DisplayName } }) -join '; '
                    }
                    else {
                        '(None)'
                    }

                    $enrichedList.Add([PSCustomObject]@{
                        GroupType              = $grp.GroupType
                        Category               = $grp.Category
                        DisplayName            = $grp.DisplayName
                        Alias                  = $grp.Alias
                        PrimarySmtpAddress     = $grp.PrimarySmtpAddress
                        MemberCount            = $memberObjects.Count
                        OwnerCount             = $ownerObjects.Count
                        Owners                 = $ownerSummary
                        ExternalSendersAllowed = $grp.ExternalSendersAllowed
                        HiddenFromGAL          = $grp.HiddenFromGAL
                        ModerationEnabled      = $grp.ModerationEnabled
                        TeamsEnabled           = $grp.TeamsEnabled
                        RecipientFilter        = $grp.RecipientFilter
                        OwnerObjects           = $ownerObjects
                        MemberObjects          = $memberObjects
                    })
                }

                Write-Progress -Activity 'Resolving Group Owners & Members' -Completed

                # Always display tabular summary
                $summaryTable = (
                    $enrichedList |
                        Format-Table -Property GroupType, DisplayName, PrimarySmtpAddress, @{ Label = 'Members'; Expression = { $_.MemberCount } }, @{ Label = 'Owners'; Expression = { $_.OwnerCount } }, @{ Label = 'External'; Expression = { if ($_.ExternalSendersAllowed) { 'Yes' } else { 'No' } } }, @{ Label = 'HiddenGAL'; Expression = { if ($_.HiddenFromGAL) { 'Yes' } else { 'No' } } } -AutoSize |
                        Out-String
                ).TrimEnd()

                Write-Information -MessageData "`n$summaryTable`n" -InformationAction Continue

                # Summary breakdown by group type
                $typeBreakdown = $enrichedList | Group-Object -Property GroupType | ForEach-Object { "$($_.Name): $($_.Count)" }
                Write-Log -Message ("Summary -> Total: {0} | {1}" -f $enrichedList.Count, ($typeBreakdown -join ' | ')) -Level 'SUCCESS'

                # Detailed per-group member & owner tables when -Detailed is specified
                if ($Detailed) {
                    foreach ($item in $enrichedList) {
                        Format-GroupDetailedView -EnrichedGroup $item
                    }
                }

                if (-not [string]::IsNullOrWhiteSpace($ExportCsv)) {
                    Export-ReportToCsv -Path $ExportCsv -EnrichedGroups @($enrichedList) -IncludeMemberRows:$Detailed
                }

                if ($PassThru) {
                    $enrichedList | ForEach-Object { Write-Output $_ }
                }
            }

            'Inspect' {
                Write-Log -Message "Resolving group '$GroupIdentity'..." -Level 'INFO'
                $grp = Resolve-SingleExchangeGroup -Identity $GroupIdentity

                Write-Progress -Activity 'Inspecting Group Details' -Status "Loading Owners & Members for $($grp.PrimarySmtpAddress)..." -PercentComplete 50
                $ownerObjects = @(Get-GroupOwnerDetails -GroupRecord $grp)
                $memberObjects = @(Get-GroupMemberDetails -GroupRecord $grp -Owners $ownerObjects)
                Write-Progress -Activity 'Inspecting Group Details' -Completed

                $ownerSummary = if ($ownerObjects.Count -gt 0) {
                    ($ownerObjects | ForEach-Object { if ($_.PrimarySmtpAddress) { $_.PrimarySmtpAddress } else { $_.DisplayName } }) -join '; '
                }
                else {
                    '(None)'
                }

                $enriched = [PSCustomObject]@{
                    GroupType              = $grp.GroupType
                    Category               = $grp.Category
                    DisplayName            = $grp.DisplayName
                    Alias                  = $grp.Alias
                    PrimarySmtpAddress     = $grp.PrimarySmtpAddress
                    MemberCount            = $memberObjects.Count
                    OwnerCount             = $ownerObjects.Count
                    Owners                 = $ownerSummary
                    ExternalSendersAllowed = $grp.ExternalSendersAllowed
                    HiddenFromGAL          = $grp.HiddenFromGAL
                    ModerationEnabled      = $grp.ModerationEnabled
                    TeamsEnabled           = $grp.TeamsEnabled
                    RecipientFilter        = $grp.RecipientFilter
                    OwnerObjects           = $ownerObjects
                    MemberObjects          = $memberObjects
                }

                Format-GroupDetailedView -EnrichedGroup $enriched

                if (-not [string]::IsNullOrWhiteSpace($ExportCsv)) {
                    Export-ReportToCsv -Path $ExportCsv -EnrichedGroups @($enriched) -IncludeMemberRows
                }

                if ($PassThru) {
                    Write-Output $enriched
                }
            }

            'Modify' {
                Write-Log -Message "Resolving target group '$GroupIdentity'..." -Level 'INFO'
                $grp = Resolve-SingleExchangeGroup -Identity $GroupIdentity
                Write-Log -Message "Target group resolved: $($grp.DisplayName) <$($grp.PrimarySmtpAddress)> [$($grp.GroupType)]" -Level 'SUCCESS'

                if ($grp.Category -eq 'Dynamic' -and ($AddMember -or $RemoveMember)) {
                    throw "Cannot manually add or remove members on Dynamic Distribution List '$($grp.PrimarySmtpAddress)'. Membership is dynamically computed by its RecipientFilter."
                }

                $currentOwners = @(Get-GroupOwnerDetails -GroupRecord $grp)
                $currentMembers = @(Get-GroupMemberDetails -GroupRecord $grp -Owners $currentOwners)
                $operationResults = [System.Collections.Generic.List[PSCustomObject]]::new()

                foreach ($userRaw in $UserIdentity) {
                    $resolvedUser = Resolve-RecipientDisplay -Identity $userRaw
                    if ($null -eq $resolvedUser -or $resolvedUser.RecipientType -eq 'Unresolved') {
                        Write-Log -Message "User '$userRaw' could not be resolved in Exchange Online. Skipping." -Level 'ERROR'
                        $operationResults.Add([PSCustomObject]@{
                            GroupSmtp  = $grp.PrimarySmtpAddress
                            GroupType  = $grp.GroupType
                            UserSmtp   = $userRaw
                            Action     = 'ResolveUser'
                            Status     = 'Failed'
                            Details    = 'User identity not found in Exchange Online'
                        })
                        continue
                    }

                    $targetUserSmtp = $resolvedUser.PrimarySmtpAddress

                    # --- ADD MEMBER ---
                    if ($AddMember) {
                        $alreadyMember = @($currentMembers | Where-Object { $_.PrimarySmtpAddress -ieq $targetUserSmtp }).Count -gt 0
                        if ($alreadyMember) {
                            Write-Log -Message "User '$targetUserSmtp' is already a member of '$($grp.PrimarySmtpAddress)'. Skipping." -Level 'WARNING'
                            $operationResults.Add([PSCustomObject]@{
                                GroupSmtp = $grp.PrimarySmtpAddress; GroupType = $grp.GroupType; UserSmtp = $targetUserSmtp
                                Action = 'AddMember'; Status = 'Skipped'; Details = 'Already a member'
                            })
                        }
                        elseif ($PSCmdlet.ShouldProcess("$targetUserSmtp -> $($grp.PrimarySmtpAddress)", 'Add Member')) {
                            if (Confirm-InteractiveAction -PromptMessage "Add '$targetUserSmtp' as Member to '$($grp.PrimarySmtpAddress)'?" -Bypass:$Force) {
                                if ($grp.Category -in @('Microsoft365', 'Teams')) {
                                    Add-UnifiedGroupLinks -Identity $grp.PrimarySmtpAddress -LinkType Members -Links $targetUserSmtp
                                }
                                else {
                                    Add-DistributionGroupMember -Identity $grp.PrimarySmtpAddress -Member $targetUserSmtp -BypassSecurityGroupManagerCheck
                                }
                                Write-Log -Message "Added member '$targetUserSmtp' to '$($grp.PrimarySmtpAddress)'." -Level 'SUCCESS'
                                $operationResults.Add([PSCustomObject]@{
                                    GroupSmtp = $grp.PrimarySmtpAddress; GroupType = $grp.GroupType; UserSmtp = $targetUserSmtp
                                    Action = 'AddMember'; Status = 'Succeeded'; Details = 'Member added'
                                })
                            }
                            else {
                                Write-Log -Message "Cancelled adding member '$targetUserSmtp'." -Level 'WARNING'
                            }
                        }
                    }

                    # --- REMOVE MEMBER ---
                    if ($RemoveMember) {
                        $isMember = @($currentMembers | Where-Object { $_.PrimarySmtpAddress -ieq $targetUserSmtp }).Count -gt 0
                        if (-not $isMember) {
                            Write-Log -Message "User '$targetUserSmtp' is not a member of '$($grp.PrimarySmtpAddress)'. Skipping." -Level 'WARNING'
                            $operationResults.Add([PSCustomObject]@{
                                GroupSmtp = $grp.PrimarySmtpAddress; GroupType = $grp.GroupType; UserSmtp = $targetUserSmtp
                                Action = 'RemoveMember'; Status = 'Skipped'; Details = 'Not currently a member'
                            })
                        }
                        elseif ($PSCmdlet.ShouldProcess("$targetUserSmtp <- $($grp.PrimarySmtpAddress)", 'Remove Member')) {
                            if (Confirm-InteractiveAction -PromptMessage "Remove '$targetUserSmtp' from Members of '$($grp.PrimarySmtpAddress)'?" -Bypass:$Force) {
                                if ($grp.Category -in @('Microsoft365', 'Teams')) {
                                    Remove-UnifiedGroupLinks -Identity $grp.PrimarySmtpAddress -LinkType Members -Links $targetUserSmtp -Confirm:$false
                                }
                                else {
                                    Remove-DistributionGroupMember -Identity $grp.PrimarySmtpAddress -Member $targetUserSmtp -BypassSecurityGroupManagerCheck -Confirm:$false
                                }
                                Write-Log -Message "Removed member '$targetUserSmtp' from '$($grp.PrimarySmtpAddress)'." -Level 'SUCCESS'
                                $operationResults.Add([PSCustomObject]@{
                                    GroupSmtp = $grp.PrimarySmtpAddress; GroupType = $grp.GroupType; UserSmtp = $targetUserSmtp
                                    Action = 'RemoveMember'; Status = 'Succeeded'; Details = 'Member removed'
                                })
                            }
                            else {
                                Write-Log -Message "Cancelled removing member '$targetUserSmtp'." -Level 'WARNING'
                            }
                        }
                    }

                    # --- ADD OWNER (ManagedBy - Enables Editing Distribution List in Outlook) ---
                    if ($AddOwner) {
                        $alreadyOwner = @($currentOwners | Where-Object { $_.PrimarySmtpAddress -ieq $targetUserSmtp }).Count -gt 0
                        if ($alreadyOwner) {
                            Write-Log -Message "User '$targetUserSmtp' is already an Owner (ManagedBy) of '$($grp.PrimarySmtpAddress)'. Skipping." -Level 'WARNING'
                            $operationResults.Add([PSCustomObject]@{
                                GroupSmtp = $grp.PrimarySmtpAddress; GroupType = $grp.GroupType; UserSmtp = $targetUserSmtp
                                Action = 'AddOwner'; Status = 'Skipped'; Details = 'Already an owner'
                            })
                        }
                        elseif ($PSCmdlet.ShouldProcess("$targetUserSmtp -> $($grp.PrimarySmtpAddress)", 'Add Owner (ManagedBy / Outlook Edit Rights)')) {
                            if (Confirm-InteractiveAction -PromptMessage "Grant Owner (ManagedBy) rights to '$targetUserSmtp' on '$($grp.PrimarySmtpAddress)'?" -Bypass:$Force) {
                                switch ($grp.Category) {
                                    { $_ -in @('Microsoft365', 'Teams') } {
                                        # EXO requires a user to be a Member before becoming an Owner of a Unified Group
                                        $isMem = @($currentMembers | Where-Object { $_.PrimarySmtpAddress -ieq $targetUserSmtp }).Count -gt 0
                                        if (-not $isMem) {
                                            Add-UnifiedGroupLinks -Identity $grp.PrimarySmtpAddress -LinkType Members -Links $targetUserSmtp
                                        }
                                        Add-UnifiedGroupLinks -Identity $grp.PrimarySmtpAddress -LinkType Owners -Links $targetUserSmtp
                                    }
                                    'Dynamic' {
                                        Set-DynamicDistributionGroup -Identity $grp.PrimarySmtpAddress -ManagedBy $targetUserSmtp
                                    }
                                    default {
                                        # Appends new owner without overwriting existing ManagedBy owners
                                        Set-DistributionGroup -Identity $grp.PrimarySmtpAddress -ManagedBy @{ Add = $targetUserSmtp } -BypassSecurityGroupManagerCheck
                                    }
                                }
                                Write-Log -Message "Granted Owner (ManagedBy) role to '$targetUserSmtp' on '$($grp.PrimarySmtpAddress)'. User can now edit this list in Outlook." -Level 'SUCCESS'
                                $operationResults.Add([PSCustomObject]@{
                                    GroupSmtp = $grp.PrimarySmtpAddress; GroupType = $grp.GroupType; UserSmtp = $targetUserSmtp
                                    Action = 'AddOwner'; Status = 'Succeeded'; Details = 'Owner (ManagedBy) granted'
                                })
                            }
                            else {
                                Write-Log -Message "Cancelled granting Owner role to '$targetUserSmtp'." -Level 'WARNING'
                            }
                        }
                    }

                    # --- REMOVE OWNER (ManagedBy) ---
                    if ($RemoveOwner) {
                        $isOwner = @($currentOwners | Where-Object { $_.PrimarySmtpAddress -ieq $targetUserSmtp }).Count -gt 0
                        if (-not $isOwner) {
                            Write-Log -Message "User '$targetUserSmtp' is not an Owner (ManagedBy) of '$($grp.PrimarySmtpAddress)'. Skipping." -Level 'WARNING'
                            $operationResults.Add([PSCustomObject]@{
                                GroupSmtp = $grp.PrimarySmtpAddress; GroupType = $grp.GroupType; UserSmtp = $targetUserSmtp
                                Action = 'RemoveOwner'; Status = 'Skipped'; Details = 'Not currently an owner'
                            })
                        }
                        elseif ($grp.Category -in @('Microsoft365', 'Teams') -and $currentOwners.Count -le 1) {
                            Write-Log -Message "Orphan protection: cannot remove '$targetUserSmtp' because they are the sole owner of '$($grp.PrimarySmtpAddress)'." -Level 'ERROR'
                            $operationResults.Add([PSCustomObject]@{
                                GroupSmtp = $grp.PrimarySmtpAddress; GroupType = $grp.GroupType; UserSmtp = $targetUserSmtp
                                Action = 'RemoveOwner'; Status = 'Blocked'; Details = 'Orphan protection (sole owner)'
                            })
                        }
                        elseif ($PSCmdlet.ShouldProcess("$targetUserSmtp <- $($grp.PrimarySmtpAddress)", 'Remove Owner (ManagedBy)')) {
                            if (Confirm-InteractiveAction -PromptMessage "Revoke Owner (ManagedBy) rights from '$targetUserSmtp' on '$($grp.PrimarySmtpAddress)'?" -Bypass:$Force) {
                                switch ($grp.Category) {
                                    { $_ -in @('Microsoft365', 'Teams') } {
                                        Remove-UnifiedGroupLinks -Identity $grp.PrimarySmtpAddress -LinkType Owners -Links $targetUserSmtp -Confirm:$false
                                    }
                                    'Dynamic' {
                                        Set-DynamicDistributionGroup -Identity $grp.PrimarySmtpAddress -ManagedBy $null
                                    }
                                    default {
                                        Set-DistributionGroup -Identity $grp.PrimarySmtpAddress -ManagedBy @{ Remove = $targetUserSmtp } -BypassSecurityGroupManagerCheck
                                    }
                                }
                                Write-Log -Message "Revoked Owner (ManagedBy) role from '$targetUserSmtp' on '$($grp.PrimarySmtpAddress)'." -Level 'SUCCESS'
                                $operationResults.Add([PSCustomObject]@{
                                    GroupSmtp = $grp.PrimarySmtpAddress; GroupType = $grp.GroupType; UserSmtp = $targetUserSmtp
                                    Action = 'RemoveOwner'; Status = 'Succeeded'; Details = 'Owner (ManagedBy) revoked'
                                })
                            }
                            else {
                                Write-Log -Message "Cancelled revoking Owner role from '$targetUserSmtp'." -Level 'WARNING'
                            }
                        }
                    }
                }

                if ($operationResults.Count -gt 0) {
                    $resTable = ($operationResults | Format-Table -AutoSize | Out-String).TrimEnd()
                    Write-Information -MessageData "`n$resTable`n" -InformationAction Continue
                }

                if ($PassThru) {
                    $operationResults | ForEach-Object { Write-Output $_ }
                }
            }
        }
    }
    catch {
        Write-Log -Message "Unhandled error: $($_.Exception.Message)" -Level 'ERROR'
        throw
    }
    finally {
        if ($DisconnectOnExit -or ($script:SessionOpenedByScript -and (-not [string]::IsNullOrWhiteSpace($AppId)))) {
            if (Get-Command -Name 'Disconnect-ExchangeOnline' -ErrorAction SilentlyContinue) {
                try {
                    Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue
                    Write-Log -Message 'Exchange Online session disconnected cleanly.' -Level 'INFO'
                }
                catch {
                    Write-Log -Message "Session cleanup notice: $($_.Exception.Message)" -Level 'WARNING'
                }
            }
        }
    }
}

end {
    if ($script:LogFile) {
        Write-Log -Message "Execution completed. Log saved to: $($script:LogFile)" -Level 'INFO'
    }
}
