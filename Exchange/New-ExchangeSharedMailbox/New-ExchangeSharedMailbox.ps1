<#
.SYNOPSIS
    Provisions a license-free Exchange Online Shared Mailbox and delegates FullAccess (with Outlook AutoMapping),
    SendAs, and SendOnBehalf permissions to specified users.

.DESCRIPTION
    Enterprise-grade Exchange Online PowerShell automation script engineered for Microsoft 365 administrators.
    Automates end-to-end provisioning and delegation of Shared Mailboxes (no Microsoft 365 license required up to 50 GB)
    in an idempotent, safety-first manner:

      1. Creates a new Shared Mailbox (-PrimarySmtpAddress, optional -DisplayName and -Alias) or safely reuses an
         existing Shared Mailbox when re-run to update permissions or settings.
      2. Polls Exchange Online replication with Write-Progress until the newly created mailbox object is available
         for permission assignment (preventing transient "couldn't be found" errors).
      3. Pre-validates target delegate users against Exchange Online before applying any delegation changes.
      4. Grants FullAccess permissions with Outlook AutoMapping enabled by default (so the mailbox appears
         automatically in Microsoft Outlook), with an optional -DisableAutoMapping switch.
      5. Optionally grants SendAs (-SendAsUsers or -GrantSendAsToFullAccess) and SendOnBehalf (-SendOnBehalfUsers)
         permissions and configures MessageCopyForSentAsEnabled / MessageCopyForSendOnBehalfEnabled so sent messages
         are retained in the Shared Mailbox Sent Items folder.
      6. Supports optional Global Address List hiding (-HideFromAddressLists), -WhatIf dry runs, -Force automation
         bypass, structured [PSCustomObject] pipeline output (-PassThru), Interactive MFA & App-Only X.509 certificate
         authentication, active session reuse, and full execution logging to C:\Logs\.

.PARAMETER PrimarySmtpAddress
    Primary SMTP email address for the target Shared Mailbox (e.g., security@elektrimont.pl).
    Aliases: -Email, -Mailbox, -Identity.

.PARAMETER DisplayName
    Display name shown in Outlook and the Global Address List (e.g., "Security & Phishing Reports").
    If omitted during creation, defaults to the resolved Alias.

.PARAMETER Alias
    Exchange mail alias (no spaces or special characters). If omitted, automatically derived and sanitized
    from the local part of PrimarySmtpAddress (e.g., "security").

.PARAMETER FullAccessUsers
    One or more user identities (UPN or Primary SMTP address) to grant FullAccess permission.
    By default, Outlook AutoMapping is enabled so the shared mailbox automatically appears in Outlook.
    Aliases: -Users, -Members, -Delegates.

.PARAMETER DisableAutoMapping
    Switch parameter. Disables Outlook AutoMapping (-AutoMapping $false) when granting FullAccess permissions.

.PARAMETER SendAsUsers
    Optional list of user identities (UPN or Primary SMTP address) to grant SendAs permission.

.PARAMETER GrantSendAsToFullAccess
    Switch parameter. Automatically grants SendAs permission to every user specified in -FullAccessUsers.
    Alias: -GrantSendAs.

.PARAMETER SendOnBehalfUsers
    Optional list of user identities (UPN or Primary SMTP address) to grant SendOnBehalf permission.

.PARAMETER SkipSentItemsCopy
    Switch parameter. Skips enabling MessageCopyForSentAsEnabled and MessageCopyForSendOnBehalfEnabled
    on the Shared Mailbox (by default, sent items copy is enabled when SendAs or SendOnBehalf is configured).

.PARAMETER HideFromAddressLists
    Switch parameter. Hides the Shared Mailbox from the Exchange Global Address List (GAL).
    Alias: -HideFromGAL.

.PARAMETER ReplicationTimeoutSeconds
    Maximum time in seconds (10-300) to wait for Exchange Online replication after creating a new mailbox.
    Defaults to 90 seconds.

.PARAMETER PassThru
    Switch parameter. Emits a structured [PSCustomObject] summary of the provisioned mailbox and permissions
    to the PowerShell pipeline.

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
    Microsoft 365 tenant domain (e.g., elektrimont.onmicrosoft.com) required for App-Only authentication.

.PARAMETER DisconnectOnExit
    Switch parameter. Explicitly disconnects the Exchange Online session during cleanup in the finally block.

.PARAMETER LogPath
    Directory path for execution log files. Defaults to C:\Logs.

.PARAMETER Help
    Displays custom console help, syntax examples, and author metadata, then exits cleanly.
    Alias: -h.

.EXAMPLE
    .\New-ExchangeSharedMailbox.ps1 -PrimarySmtpAddress "security@elektrimont.pl" -DisplayName "Security & Phishing Reports" -FullAccessUsers "roman.pindela@elektrimont.pl"
    Creates the license-free shared mailbox security@elektrimont.pl and grants FullAccess (with Outlook AutoMapping) to roman.pindela@elektrimont.pl.

.EXAMPLE
    .\New-ExchangeSharedMailbox.ps1 -PrimarySmtpAddress "security@elektrimont.pl" -DisplayName "Security & Phishing Reports" -FullAccessUsers "roman.pindela@elektrimont.pl","it.support@elektrimont.pl" -GrantSendAsToFullAccess -Force
    Creates security@elektrimont.pl, assigns FullAccess (AutoMapping) and SendAs to both users, enables Sent Items copy, and skips confirmation prompts.

.EXAMPLE
    .\New-ExchangeSharedMailbox.ps1 -PrimarySmtpAddress "security@elektrimont.pl" -FullAccessUsers "roman.pindela@elektrimont.pl" -WhatIf
    Simulates provisioning security@elektrimont.pl and delegating FullAccess without applying any changes in Exchange Online.

.EXAMPLE
    .\New-ExchangeSharedMailbox.ps1 -PrimarySmtpAddress "security@elektrimont.pl" -DisplayName "Security & Phishing Reports" -FullAccessUsers "roman.pindela@elektrimont.pl" -HideFromAddressLists -PassThru
    Creates security@elektrimont.pl hidden from the Global Address List and emits a structured [PSCustomObject] summary to the pipeline.

.EXAMPLE
    .\New-ExchangeSharedMailbox.ps1 -PrimarySmtpAddress "security@elektrimont.pl" -DisplayName "Security & Phishing Reports" -FullAccessUsers "roman.pindela@elektrimont.pl" -AppId "00000000-0000-0000-0000-000000000000" -CertificateThumbprint "A1B2C3D4..." -Organization "elektrimont.onmicrosoft.com" -Force -DisconnectOnExit
    Runs unattended using Entra ID App-Only X.509 certificate authentication and disconnects cleanly on exit.

.NOTES
    Author: Roman Pindela
    Email: roman.pindela@gmail.com
    GitHub: https://github.com/romanpindela
    Version: 1.0.0
    Last Modified: 2026-12-16
    Compatibility: Windows PowerShell 5.1 & PowerShell 7+
    Required Module: ExchangeOnlineManagement (v3.0.0+)
#>

[CmdletBinding(DefaultParameterSetName = 'Help', SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(ParameterSetName = 'Provision', Mandatory = $true, Position = 0)]
    [Alias('Email', 'Mailbox', 'Identity')]
    [ValidateNotNullOrEmpty()]
    [ValidatePattern('^[^@\s]+@[^@\s]+\.[^@\s]+$')]
    [string]$PrimarySmtpAddress,

    [Parameter(ParameterSetName = 'Provision')]
    [ValidateNotNullOrEmpty()]
    [string]$DisplayName,

    [Parameter(ParameterSetName = 'Provision')]
    [ValidateNotNullOrEmpty()]
    [ValidatePattern('^[a-zA-Z0-9._-]+$')]
    [string]$Alias,

    [Parameter(ParameterSetName = 'Provision')]
    [Alias('Users', 'Members', 'Delegates')]
    [ValidateNotNullOrEmpty()]
    [string[]]$FullAccessUsers,

    [Parameter(ParameterSetName = 'Provision')]
    [switch]$DisableAutoMapping,

    [Parameter(ParameterSetName = 'Provision')]
    [ValidateNotNullOrEmpty()]
    [string[]]$SendAsUsers,

    [Parameter(ParameterSetName = 'Provision')]
    [Alias('GrantSendAs')]
    [switch]$GrantSendAsToFullAccess,

    [Parameter(ParameterSetName = 'Provision')]
    [ValidateNotNullOrEmpty()]
    [string[]]$SendOnBehalfUsers,

    [Parameter(ParameterSetName = 'Provision')]
    [switch]$SkipSentItemsCopy,

    [Parameter(ParameterSetName = 'Provision')]
    [Alias('HideFromGAL')]
    [switch]$HideFromAddressLists,

    [Parameter(ParameterSetName = 'Provision')]
    [ValidateRange(10, 300)]
    [int]$ReplicationTimeoutSeconds = 90,

    [Parameter(ParameterSetName = 'Provision')]
    [switch]$PassThru,

    [Parameter(ParameterSetName = 'Provision')]
    [switch]$Force,

    [Parameter(ParameterSetName = 'Provision')]
    [Alias('AdminUpn')]
    [string]$UserPrincipalName,

    [Parameter(ParameterSetName = 'Provision')]
    [string]$AppId,

    [Parameter(ParameterSetName = 'Provision')]
    [string]$CertificateThumbprint,

    [Parameter(ParameterSetName = 'Provision')]
    [string]$Organization,

    [Parameter(ParameterSetName = 'Provision')]
    [switch]$DisconnectOnExit,

    [Parameter(ParameterSetName = 'Provision')]
    [ValidateNotNullOrEmpty()]
    [string]$LogPath = 'C:\Logs',

    [Parameter(ParameterSetName = 'Help')]
    [Alias('h')]
    [switch]$Help
)

begin {
    Set-StrictMode -Version Latest
    $ErrorActionPreference = 'Stop'

    $script:ScriptName = 'New-ExchangeSharedMailbox'
    $script:ScriptVersion = '1.0.0'
    $script:LogFile = $null
    $script:ConnectedByScript = $false

    function Show-ScriptHelp {
        [CmdletBinding()]
        param()

        Write-Host ''
        Write-Host '===============================================================================' -ForegroundColor Cyan
        Write-Host "  $($script:ScriptName) v$($script:ScriptVersion) - Exchange Online Shared Mailbox Provisioner" -ForegroundColor Cyan
        Write-Host '===============================================================================' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'DESCRIPTION:' -ForegroundColor Yellow
        Write-Host '  Provisions a license-free Exchange Online Shared Mailbox (up to 50 GB) and'
        Write-Host '  delegates FullAccess (with Outlook AutoMapping enabled by default), SendAs,'
        Write-Host '  and SendOnBehalf permissions to specified users.'
        Write-Host ''
        Write-Host 'SYNTAX:' -ForegroundColor Yellow
        Write-Host '  .\New-ExchangeSharedMailbox.ps1 -PrimarySmtpAddress <string>' -ForegroundColor White
        Write-Host '      [-DisplayName <string>] [-Alias <string>]' -ForegroundColor Gray
        Write-Host '      [-FullAccessUsers <string[]>] [-DisableAutoMapping]' -ForegroundColor Gray
        Write-Host '      [-SendAsUsers <string[]>] [-GrantSendAsToFullAccess]' -ForegroundColor Gray
        Write-Host '      [-SendOnBehalfUsers <string[]>] [-SkipSentItemsCopy]' -ForegroundColor Gray
        Write-Host '      [-HideFromAddressLists] [-ReplicationTimeoutSeconds <int>]' -ForegroundColor Gray
        Write-Host '      [-PassThru] [-Force] [-WhatIf] [-DisconnectOnExit] [-LogPath <string>]' -ForegroundColor Gray
        Write-Host ''
        Write-Host 'EXAMPLES:' -ForegroundColor Yellow
        Write-Host '  1. Create security@elektrimont.pl and map it automatically in Outlook:' -ForegroundColor Green
        Write-Host '     .\New-ExchangeSharedMailbox.ps1 -PrimarySmtpAddress "security@elektrimont.pl" `'
        Write-Host '       -DisplayName "Security & Phishing Reports" `'
        Write-Host '       -FullAccessUsers "roman.pindela@elektrimont.pl"'
        Write-Host ''
        Write-Host '  2. Grant FullAccess + SendAs to multiple users (unattended):' -ForegroundColor Green
        Write-Host '     .\New-ExchangeSharedMailbox.ps1 -PrimarySmtpAddress "security@elektrimont.pl" `'
        Write-Host '       -DisplayName "Security & Phishing Reports" `'
        Write-Host '       -FullAccessUsers "roman.pindela@elektrimont.pl","it.support@elektrimont.pl" `'
        Write-Host '       -GrantSendAsToFullAccess -Force'
        Write-Host ''
        Write-Host '  3. Dry-run simulation without applying changes (-WhatIf):' -ForegroundColor Green
        Write-Host '     .\New-ExchangeSharedMailbox.ps1 -PrimarySmtpAddress "security@elektrimont.pl" `'
        Write-Host '       -FullAccessUsers "roman.pindela@elektrimont.pl" -WhatIf'
        Write-Host ''
        Write-Host '  4. App-Only X.509 certificate authentication:' -ForegroundColor Green
        Write-Host '     .\New-ExchangeSharedMailbox.ps1 -PrimarySmtpAddress "security@elektrimont.pl" `'
        Write-Host '       -FullAccessUsers "roman.pindela@elektrimont.pl" `'
        Write-Host '       -AppId "<AppId>" -CertificateThumbprint "<Thumbprint>" `'
        Write-Host '       -Organization "elektrimont.onmicrosoft.com" -Force -DisconnectOnExit'
        Write-Host ''
        Write-Host 'AUTHOR & REPOSITORY:' -ForegroundColor Yellow
        Write-Host '  Author : Roman Pindela (roman.pindela@gmail.com)'
        Write-Host '  GitHub : https://github.com/romanpindela/Microsoft-365'
        Write-Host ''
    }

    function Initialize-LogFile {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [string]$DirectoryPath
        )

        if (-not (Test-Path -Path $DirectoryPath -PathType Container)) {
            New-Item -Path $DirectoryPath -ItemType Directory -Force | Out-Null
        }

        $timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
        $computerName = if ($env:COMPUTERNAME) { $env:COMPUTERNAME } else { 'LOCALHOST' }
        $userName = if ($env:USERNAME) { $env:USERNAME } else { 'UNKNOWN' }
        $fileName = "{0}-{1}-{2}-{3}.logs" -f $timestamp, $script:ScriptName, $computerName, $userName
        $script:LogFile = Join-Path -Path $DirectoryPath -ChildPath $fileName

        $header = @(
            '==============================================================================='
            "Log Initialized : $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
            "Script          : $($script:ScriptName) v$($script:ScriptVersion)"
            "Host            : $computerName | User: $userName"
            "PowerShell      : $($PSVersionTable.PSVersion)"
            '==============================================================================='
        )
        Set-Content -Path $script:LogFile -Value $header -Encoding UTF8
    }

    function Write-Log {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [string]$Message,

            [Parameter()]
            [ValidateSet('INFO', 'SUCCESS', 'WARN', 'ERROR')]
            [string]$Level = 'INFO',

            [Parameter()]
            [switch]$NoConsole
        )

        $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        $entry = "[{0}] [{1,-7}] {2}" -f $timestamp, $Level, $Message

        if ($script:LogFile) {
            Add-Content -Path $script:LogFile -Value $entry -Encoding UTF8 -ErrorAction SilentlyContinue
        }

        if (-not $NoConsole) {
            $color = switch ($Level) {
                'INFO'    { 'Cyan' }
                'SUCCESS' { 'Green' }
                'WARN'    { 'Yellow' }
                'ERROR'   { 'Red' }
            }
            Write-Host $entry -ForegroundColor $color
        }
    }

    function Get-SanitizedAlias {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [string]$EmailAddress
        )

        $localPart = ($EmailAddress -split '@')[0]
        $sanitized = $localPart -replace '[^a-zA-Z0-9._-]', ''
        if ([string]::IsNullOrWhiteSpace($sanitized)) {
            $sanitized = 'sharedmailbox'
        }
        if ($sanitized.Length -gt 64) {
            $sanitized = $sanitized.Substring(0, 64)
        }
        return $sanitized
    }

    function Confirm-UserAction {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [string]$PromptMessage
        )

        if ($Force -or $WhatIfPreference) {
            return $true
        }

        $response = Read-Host -Prompt "$PromptMessage [Y/N]"
        return ($response -match '^(?i)(y|yes|t|tak)$')
    }

    function Test-ExchangeOnlineModule {
        [CmdletBinding()]
        param()

        $module = Get-Module -ListAvailable -Name 'ExchangeOnlineManagement' |
            Sort-Object -Property Version -Descending |
            Select-Object -First 1

        if (-not $module) {
            Write-Log -Message 'ExchangeOnlineManagement module not found. Attempting installation for CurrentUser...' -Level 'WARN'
            Install-Module -Name 'ExchangeOnlineManagement' -Scope CurrentUser -Repository PSGallery -Force -AllowClobber
            Write-Log -Message 'ExchangeOnlineManagement module installed successfully.' -Level 'SUCCESS'
        }
        else {
            Write-Log -Message "ExchangeOnlineManagement module detected (v$($module.Version))." -Level 'INFO' -NoConsole
        }

        Import-Module -Name 'ExchangeOnlineManagement' -ErrorAction Stop
    }

    function Connect-ExchangeSession {
        [CmdletBinding()]
        param()

        $activeSession = $false
        try {
            $null = Get-OrganizationConfig -ErrorAction Stop
            $activeSession = $true
        }
        catch {
            $activeSession = $false
        }

        if ($activeSession) {
            Write-Log -Message 'Reusing existing active Exchange Online PowerShell session.' -Level 'INFO'
            return
        }

        $isAppOnly = (-not [string]::IsNullOrWhiteSpace($AppId)) -or
                     (-not [string]::IsNullOrWhiteSpace($CertificateThumbprint)) -or
                     (-not [string]::IsNullOrWhiteSpace($Organization))

        if ($isAppOnly) {
            if ([string]::IsNullOrWhiteSpace($AppId) -or
                [string]::IsNullOrWhiteSpace($CertificateThumbprint) -or
                [string]::IsNullOrWhiteSpace($Organization)) {
                throw 'App-Only authentication requires -AppId, -CertificateThumbprint, and -Organization.'
            }

            Write-Log -Message "Connecting to Exchange Online using App-Only X.509 certificate (Org: $Organization)..." -Level 'INFO'
            Connect-ExchangeOnline -AppId $AppId -CertificateThumbprint $CertificateThumbprint -Organization $Organization -ShowBanner:$false -ErrorAction Stop
        }
        else {
            Write-Log -Message 'Connecting to Exchange Online using interactive Modern Authentication (MFA)...' -Level 'INFO'
            $connectParams = @{
                ShowBanner  = $false
                ErrorAction = 'Stop'
            }
            if (-not [string]::IsNullOrWhiteSpace($UserPrincipalName)) {
                $connectParams['UserPrincipalName'] = $UserPrincipalName
            }
            Connect-ExchangeOnline @connectParams
        }

        $script:ConnectedByScript = $true
        Write-Log -Message 'Successfully connected to Exchange Online.' -Level 'SUCCESS'
    }

    function Wait-MailboxReplication {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [string]$MailboxIdentity,

            [Parameter(Mandatory = $true)]
            [int]$TimeoutSeconds
        )

        $intervalSeconds = 5
        $maxAttempts = [Math]::Max(1, [int][Math]::Ceiling($TimeoutSeconds / $intervalSeconds))

        for ($attempt = 1; $attempt -le $maxAttempts; $attempt++) {
            $percent = [int](($attempt / $maxAttempts) * 100)
            Write-Progress -Activity "Waiting for Exchange Online replication: $MailboxIdentity" `
                -Status "Check $attempt of $maxAttempts (waiting ${intervalSeconds}s)..." `
                -PercentComplete $percent

            Start-Sleep -Seconds $intervalSeconds

            $mailbox = Get-EXOMailbox -Identity $MailboxIdentity -ErrorAction SilentlyContinue
            if ($mailbox) {
                Write-Progress -Activity "Waiting for Exchange Online replication: $MailboxIdentity" -Completed
                Write-Log -Message "Mailbox '$MailboxIdentity' replicated and ready." -Level 'SUCCESS'
                return $mailbox
            }
        }

        Write-Progress -Activity "Waiting for Exchange Online replication: $MailboxIdentity" -Completed
        throw "Timed out after $TimeoutSeconds seconds waiting for mailbox '$MailboxIdentity' to replicate in Exchange Online. Re-run the script to complete permission assignment."
    }

    function Resolve-TargetUser {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [string]$UserIdentity
        )

        $recipient = Get-EXORecipient -Identity $UserIdentity -ErrorAction SilentlyContinue
        if (-not $recipient) {
            throw "Delegate user '$UserIdentity' could not be found in Exchange Online."
        }
        return [string]$recipient.PrimarySmtpAddress
    }

    if ($Help -or $PSBoundParameters.Count -eq 0 -or $PSCmdlet.ParameterSetName -eq 'Help') {
        Show-ScriptHelp
        exit 0
    }
}

process {
    try {
        Initialize-LogFile -DirectoryPath $LogPath
        Write-Log -Message "Execution started. Log file: $($script:LogFile)" -Level 'INFO'

        Test-ExchangeOnlineModule
        Connect-ExchangeSession

        $resolvedAlias = if (-not [string]::IsNullOrWhiteSpace($Alias)) {
            $Alias
        }
        else {
            Get-SanitizedAlias -EmailAddress $PrimarySmtpAddress
        }

        $resolvedDisplayName = if (-not [string]::IsNullOrWhiteSpace($DisplayName)) {
            $DisplayName
        }
        else {
            $resolvedAlias
        }

        $autoMappingEnabled = -not $DisableAutoMapping.IsPresent

        # Build deduplicated delegate lists
        $fullAccessList = @()
        if ($FullAccessUsers) {
            $fullAccessList = @($FullAccessUsers | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)
        }

        $sendAsList = @()
        if ($SendAsUsers) {
            $sendAsList += @($SendAsUsers | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        }
        if ($GrantSendAsToFullAccess -and $fullAccessList.Count -gt 0) {
            $sendAsList += $fullAccessList
        }
        $sendAsList = @($sendAsList | Select-Object -Unique)

        $sendOnBehalfList = @()
        if ($SendOnBehalfUsers) {
            $sendOnBehalfList = @($SendOnBehalfUsers | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)
        }

        # Pre-flight validation of all target delegate users
        $allUniqueUsers = @((@($fullAccessList) + @($sendAsList) + @($sendOnBehalfList)) | Select-Object -Unique)
        $resolvedUserMap = @{}
        if ($allUniqueUsers.Count -gt 0) {
            Write-Log -Message "Validating $($allUniqueUsers.Count) target user(s) in Exchange Online..." -Level 'INFO'
            $userIndex = 0
            foreach ($u in $allUniqueUsers) {
                $userIndex++
                Write-Progress -Activity 'Validating delegate users' -Status "Checking $u ($userIndex/$($allUniqueUsers.Count))" -PercentComplete ([int](($userIndex / $allUniqueUsers.Count) * 100))
                $resolvedUserMap[$u] = Resolve-TargetUser -UserIdentity $u
            }
            Write-Progress -Activity 'Validating delegate users' -Completed
            Write-Log -Message 'All target delegate users validated successfully.' -Level 'SUCCESS'
        }

        # Check whether the mailbox already exists
        $existingMailbox = Get-EXOMailbox -Identity $PrimarySmtpAddress -ErrorAction SilentlyContinue
        $mailboxAction = 'Existing'
        $createdNewMailbox = $false

        if ($existingMailbox) {
            if ($existingMailbox.RecipientTypeDetails -ne 'SharedMailbox') {
                throw "Target address '$PrimarySmtpAddress' already exists as '$($existingMailbox.RecipientTypeDetails)', not a SharedMailbox. Aborting to prevent unintended modification."
            }
            Write-Log -Message "Shared Mailbox '$PrimarySmtpAddress' already exists. Proceeding with configuration and delegation." -Level 'WARN'
        }
        else {
            $confirmPrompt = "Create license-free Shared Mailbox '$PrimarySmtpAddress' (DisplayName: '$resolvedDisplayName', Alias: '$resolvedAlias')?"
            if (-not (Confirm-UserAction -PromptMessage $confirmPrompt)) {
                Write-Log -Message 'Operation cancelled by administrator.' -Level 'WARN'
                return
            }

            if ($PSCmdlet.ShouldProcess($PrimarySmtpAddress, "Create Shared Mailbox (DisplayName: '$resolvedDisplayName', Alias: '$resolvedAlias')")) {
                Write-Log -Message "Creating Shared Mailbox '$PrimarySmtpAddress' (DisplayName: '$resolvedDisplayName', Alias: '$resolvedAlias')..." -Level 'INFO'
                $null = New-Mailbox -Shared `
                    -Name $resolvedDisplayName `
                    -DisplayName $resolvedDisplayName `
                    -Alias $resolvedAlias `
                    -PrimarySmtpAddress $PrimarySmtpAddress `
                    -ErrorAction Stop

                $createdNewMailbox = $true
                $mailboxAction = 'Created'
                Write-Log -Message "Shared Mailbox '$PrimarySmtpAddress' creation submitted." -Level 'SUCCESS'

                $existingMailbox = Wait-MailboxReplication -MailboxIdentity $PrimarySmtpAddress -TimeoutSeconds $ReplicationTimeoutSeconds
            }
            else {
                $mailboxAction = 'WhatIf-Create'
            }
        }

        # Configure optional mailbox properties (GAL visibility & Sent Items copy)
        $shouldConfigureSentItems = (-not $SkipSentItemsCopy.IsPresent) -and (($sendAsList.Count -gt 0) -or ($sendOnBehalfList.Count -gt 0))
        $setMailboxParams = @{}

        if ($HideFromAddressLists.IsPresent) {
            $setMailboxParams['HiddenFromAddressListsEnabled'] = $true
        }
        if ($shouldConfigureSentItems) {
            $setMailboxParams['MessageCopyForSentAsEnabled'] = $true
            $setMailboxParams['MessageCopyForSendOnBehalfEnabled'] = $true
        }

        if ($setMailboxParams.Count -gt 0) {
            $propSummary = ($setMailboxParams.Keys -join ', ')
            if ($PSCmdlet.ShouldProcess($PrimarySmtpAddress, "Configure mailbox settings ($propSummary)")) {
                Write-Log -Message "Applying mailbox settings ($propSummary) to '$PrimarySmtpAddress'..." -Level 'INFO'
                Set-Mailbox -Identity $PrimarySmtpAddress @setMailboxParams -ErrorAction Stop
                Write-Log -Message "Mailbox settings updated ($propSummary)." -Level 'SUCCESS'
            }
        }

        # Grant FullAccess permissions (with AutoMapping)
        $grantedFullAccess = @()
        if ($fullAccessList.Count -gt 0) {
            $idx = 0
            foreach ($u in $fullAccessList) {
                $idx++
                $resolvedUser = $resolvedUserMap[$u]
                Write-Progress -Activity 'Assigning FullAccess permissions' -Status "Processing $resolvedUser ($idx/$($fullAccessList.Count))" -PercentComplete ([int](($idx / $fullAccessList.Count) * 100))

                if ($PSCmdlet.ShouldProcess($PrimarySmtpAddress, "Grant FullAccess (AutoMapping=$autoMappingEnabled) to $resolvedUser")) {
                    Write-Log -Message "Granting FullAccess (AutoMapping=$autoMappingEnabled) on '$PrimarySmtpAddress' to '$resolvedUser'..." -Level 'INFO'
                    $null = Add-MailboxPermission -Identity $PrimarySmtpAddress `
                        -User $resolvedUser `
                        -AccessRights FullAccess `
                        -InheritanceType All `
                        -AutoMapping $autoMappingEnabled `
                        -Confirm:$false `
                        -ErrorAction Stop
                    $grantedFullAccess += $resolvedUser
                    Write-Log -Message "FullAccess granted to '$resolvedUser'." -Level 'SUCCESS'
                }
            }
            Write-Progress -Activity 'Assigning FullAccess permissions' -Completed
        }

        # Grant SendAs permissions
        $grantedSendAs = @()
        if ($sendAsList.Count -gt 0) {
            $idx = 0
            foreach ($u in $sendAsList) {
                $idx++
                $resolvedUser = $resolvedUserMap[$u]
                Write-Progress -Activity 'Assigning SendAs permissions' -Status "Processing $resolvedUser ($idx/$($sendAsList.Count))" -PercentComplete ([int](($idx / $sendAsList.Count) * 100))

                if ($PSCmdlet.ShouldProcess($PrimarySmtpAddress, "Grant SendAs to $resolvedUser")) {
                    Write-Log -Message "Granting SendAs on '$PrimarySmtpAddress' to '$resolvedUser'..." -Level 'INFO'
                    $null = Add-RecipientPermission -Identity $PrimarySmtpAddress `
                        -Trustee $resolvedUser `
                        -AccessRights SendAs `
                        -Confirm:$false `
                        -ErrorAction Stop
                    $grantedSendAs += $resolvedUser
                    Write-Log -Message "SendAs granted to '$resolvedUser'." -Level 'SUCCESS'
                }
            }
            Write-Progress -Activity 'Assigning SendAs permissions' -Completed
        }

        # Grant SendOnBehalf permissions (preserving existing delegates)
        $grantedSendOnBehalf = @()
        if ($sendOnBehalfList.Count -gt 0) {
            $resolvedSendOnBehalf = @($sendOnBehalfList | ForEach-Object { $resolvedUserMap[$_] })
            if ($PSCmdlet.ShouldProcess($PrimarySmtpAddress, "Grant SendOnBehalf to $($resolvedSendOnBehalf -join ', ')")) {
                Write-Log -Message "Granting SendOnBehalf on '$PrimarySmtpAddress' to: $($resolvedSendOnBehalf -join ', ')..." -Level 'INFO'
                Set-Mailbox -Identity $PrimarySmtpAddress `
                    -GrantSendOnBehalfTo @{ Add = $resolvedSendOnBehalf } `
                    -ErrorAction Stop
                $grantedSendOnBehalf = $resolvedSendOnBehalf
                Write-Log -Message 'SendOnBehalf permissions granted.' -Level 'SUCCESS'
            }
        }

        # Console verification summary
        Write-Host ''
        Write-Host '===============================================================================' -ForegroundColor Green
        Write-Host '  SHARED MAILBOX PROVISIONING SUMMARY' -ForegroundColor Green
        Write-Host '===============================================================================' -ForegroundColor Green
        Write-Host ("  Primary SMTP   : {0}" -f $PrimarySmtpAddress) -ForegroundColor White
        Write-Host ("  Display Name   : {0}" -f $resolvedDisplayName) -ForegroundColor White
        Write-Host ("  Alias          : {0}" -f $resolvedAlias) -ForegroundColor White
        Write-Host ("  Mailbox Status : {0}" -f $mailboxAction) -ForegroundColor White
        Write-Host ("  AutoMapping    : {0}" -f $autoMappingEnabled) -ForegroundColor White
        Write-Host ("  Hidden in GAL  : {0}" -f $HideFromAddressLists.IsPresent) -ForegroundColor White
        Write-Host ("  Sent Copy      : {0}" -f $shouldConfigureSentItems) -ForegroundColor White
        Write-Host ("  FullAccess     : {0}" -f ($(if ($grantedFullAccess.Count -gt 0) { $grantedFullAccess -join ', ' } else { 'None' }))) -ForegroundColor White
        Write-Host ("  SendAs         : {0}" -f ($(if ($grantedSendAs.Count -gt 0) { $grantedSendAs -join ', ' } else { 'None' }))) -ForegroundColor White
        Write-Host ("  SendOnBehalf   : {0}" -f ($(if ($grantedSendOnBehalf.Count -gt 0) { $grantedSendOnBehalf -join ', ' } else { 'None' }))) -ForegroundColor White
        Write-Host ("  Log File       : {0}" -f $script:LogFile) -ForegroundColor Gray
        Write-Host '===============================================================================' -ForegroundColor Green
        if ($autoMappingEnabled -and $grantedFullAccess.Count -gt 0) {
            Write-Host '  Note: Outlook AutoMapping typically appears within 15-60 minutes (restart Outlook if needed).' -ForegroundColor DarkGray
        }
        Write-Host ''

        if ($PassThru.IsPresent) {
            [PSCustomObject]@{
                PrimarySmtpAddress    = $PrimarySmtpAddress
                DisplayName           = $resolvedDisplayName
                Alias                 = $resolvedAlias
                MailboxAction         = $mailboxAction
                CreatedNew            = $createdNewMailbox
                AutoMappingEnabled    = $autoMappingEnabled
                HiddenFromAddressList = $HideFromAddressLists.IsPresent
                SentItemsCopyEnabled  = $shouldConfigureSentItems
                FullAccessUsers       = $grantedFullAccess
                SendAsUsers           = $grantedSendAs
                SendOnBehalfUsers     = $grantedSendOnBehalf
                LogFile               = $script:LogFile
                Timestamp             = Get-Date
            }
        }
    }
    catch {
        Write-Log -Message "Execution failed: $($_.Exception.Message)" -Level 'ERROR'
        throw
    }
}

end {
    try {
        if ($DisconnectOnExit.IsPresent -and $script:ConnectedByScript) {
            Write-Log -Message 'Disconnecting Exchange Online session (-DisconnectOnExit)...' -Level 'INFO'
            Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue
            Write-Log -Message 'Disconnected from Exchange Online.' -Level 'SUCCESS'
        }
    }
    finally {
        if ($script:LogFile) {
            Write-Log -Message 'Script execution finished.' -Level 'INFO' -NoConsole
        }
    }
}
