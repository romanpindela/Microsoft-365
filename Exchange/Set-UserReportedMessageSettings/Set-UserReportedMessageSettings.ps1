<#
.SYNOPSIS
    Audits and configures Microsoft Defender for Office 365 / Exchange Online User Reported Message settings
    (phishing, junk, and not-junk reporting destinations).

.DESCRIPTION
    Enterprise-grade Exchange Online PowerShell automation script engineered for Microsoft 365 administrators.
    Manages the tenant's User Reported Message configuration (ReportSubmissionPolicy and ReportSubmissionRule)
    controlling where Outlook user-reported phishing, junk, and not-junk emails are routed:

      1. Audit Mode (-ShowCurrent):
         Displays the current ReportSubmissionPolicy and ReportSubmissionRule configuration in a clean
         summary mirroring the Microsoft Defender portal (https://security.microsoft.com/userSubmissionsReportMessage).
      2. MicrosoftOnly (-Destination MicrosoftOnly):
         Routes all user-reported phishing, junk, and not-junk messages directly and exclusively to Microsoft,
         clears custom reporting mailbox addresses, and removes any legacy DefaultReportSubmissionRule.
      3. MicrosoftAndCustomMailbox (-Destination MicrosoftAndCustomMailbox -CustomReportingMailbox <email>):
         Routes user-reported messages to both Microsoft and a designated internal reporting mailbox
         (e.g., security@elektrimont.pl), pre-validating the target mailbox in Exchange Online and creating
         or updating DefaultReportSubmissionRule accordingly.
      4. CustomMailboxOnly (-Destination CustomMailboxOnly -CustomReportingMailbox <email>):
         Routes user-reported messages exclusively to an internal custom reporting mailbox (disables direct
         submission to Microsoft).
      5. Enterprise Hygiene:
         Active session reuse, Interactive MFA & App-Only X.509 certificate authentication, -WhatIf dry-run
         support (SupportsShouldProcess), -Force unattended bypass, structured [PSCustomObject] pipeline output
         (-PassThru), and full execution logging to C:\Logs\.

.PARAMETER ShowCurrent
    Switch parameter (Audit parameter set). Displays the current User Reported Message policy and rule
    configuration without modifying any settings.
    Aliases: -Audit, -Status, -Current.

.PARAMETER Destination
    Target destination mode for user-reported messages (Configure parameter set).
    Valid values:
      - MicrosoftOnly             : Send user reports exclusively to Microsoft.
      - MicrosoftAndCustomMailbox : Send user reports to both Microsoft and a custom reporting mailbox.
      - CustomMailboxOnly         : Send user reports exclusively to a custom reporting mailbox.
    Alias: -Mode.

.PARAMETER CustomReportingMailbox
    Target internal reporting mailbox SMTP address (e.g., security@elektrimont.pl).
    Required when -Destination is 'MicrosoftAndCustomMailbox' or 'CustomMailboxOnly'.
    Aliases: -ReportingMailbox, -Mailbox, -Email.

.PARAMETER PolicyIdentity
    Name of the Exchange Online Report Submission Policy. Defaults to 'DefaultReportSubmissionPolicy'.

.PARAMETER RuleIdentity
    Name of the Exchange Online Report Submission Rule. Defaults to 'DefaultReportSubmissionRule'.

.PARAMETER PassThru
    Switch parameter. Emits a structured [PSCustomObject] representing the current or updated configuration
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
    Switch parameter. Explicitly disconnects the Exchange Online session during cleanup in the end block.

.PARAMETER LogPath
    Directory path for execution log files. Defaults to C:\Logs.

.PARAMETER Help
    Displays custom console help, syntax examples, and author metadata, then exits cleanly.
    Alias: -h.

.EXAMPLE
    .\Set-UserReportedMessageSettings.ps1 -ShowCurrent
    Displays the current User Reported Message destination mode, custom reporting addresses, and submission rule.

.EXAMPLE
    .\Set-UserReportedMessageSettings.ps1 -Destination MicrosoftOnly
    Configures Exchange Online / Defender so all user-reported phishing and junk emails go directly and exclusively to Microsoft.

.EXAMPLE
    .\Set-UserReportedMessageSettings.ps1 -Destination MicrosoftAndCustomMailbox -CustomReportingMailbox "security@elektrimont.pl"
    Routes user-reported phishing and junk messages both to Microsoft and to the shared mailbox security@elektrimont.pl.

.EXAMPLE
    .\Set-UserReportedMessageSettings.ps1 -Destination MicrosoftAndCustomMailbox -CustomReportingMailbox "security@elektrimont.pl" -WhatIf
    Simulates routing user reports to Microsoft and security@elektrimont.pl without applying any changes.

.EXAMPLE
    .\Set-UserReportedMessageSettings.ps1 -Destination MicrosoftOnly -Force -PassThru -DisconnectOnExit
    Unattended switch to MicrosoftOnly mode, returning a structured [PSCustomObject] summary and disconnecting cleanly on exit.

.EXAMPLE
    .\Set-UserReportedMessageSettings.ps1 -Destination MicrosoftAndCustomMailbox -CustomReportingMailbox "security@elektrimont.pl" -AppId "00000000-0000-0000-0000-000000000000" -CertificateThumbprint "A1B2C3D4..." -Organization "elektrimont.onmicrosoft.com" -Force -DisconnectOnExit
    Executes unattended using Entra ID App-Only X.509 certificate authentication.

.NOTES
    Author: Roman Pindela
    Email: roman.pindela@gmail.com
    GitHub: https://github.com/romanpindela
    Version: 1.0.0
    Last Modified: 2026-12-16
    Compatibility: Windows PowerShell 5.1 & PowerShell 7+
    Required Module: ExchangeOnlineManagement (v3.0.0+)
    Defender Portal: https://security.microsoft.com/userSubmissionsReportMessage
#>

[CmdletBinding(DefaultParameterSetName = 'Help', SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(ParameterSetName = 'Audit', Mandatory = $true)]
    [Alias('Audit', 'Status', 'Current')]
    [switch]$ShowCurrent,

    [Parameter(ParameterSetName = 'Configure', Mandatory = $true, Position = 0)]
    [Alias('Mode')]
    [ValidateSet('MicrosoftOnly', 'MicrosoftAndCustomMailbox', 'CustomMailboxOnly')]
    [string]$Destination,

    [Parameter(ParameterSetName = 'Configure')]
    [Alias('ReportingMailbox', 'Mailbox', 'Email')]
    [ValidateNotNullOrEmpty()]
    [ValidatePattern('^[^@\s]+@[^@\s]+\.[^@\s]+$')]
    [string]$CustomReportingMailbox,

    [Parameter(ParameterSetName = 'Audit')]
    [Parameter(ParameterSetName = 'Configure')]
    [ValidateNotNullOrEmpty()]
    [string]$PolicyIdentity = 'DefaultReportSubmissionPolicy',

    [Parameter(ParameterSetName = 'Audit')]
    [Parameter(ParameterSetName = 'Configure')]
    [ValidateNotNullOrEmpty()]
    [string]$RuleIdentity = 'DefaultReportSubmissionRule',

    [Parameter(ParameterSetName = 'Audit')]
    [Parameter(ParameterSetName = 'Configure')]
    [switch]$PassThru,

    [Parameter(ParameterSetName = 'Configure')]
    [switch]$Force,

    [Parameter(ParameterSetName = 'Audit')]
    [Parameter(ParameterSetName = 'Configure')]
    [Alias('AdminUpn')]
    [string]$UserPrincipalName,

    [Parameter(ParameterSetName = 'Audit')]
    [Parameter(ParameterSetName = 'Configure')]
    [string]$AppId,

    [Parameter(ParameterSetName = 'Audit')]
    [Parameter(ParameterSetName = 'Configure')]
    [string]$CertificateThumbprint,

    [Parameter(ParameterSetName = 'Audit')]
    [Parameter(ParameterSetName = 'Configure')]
    [string]$Organization,

    [Parameter(ParameterSetName = 'Audit')]
    [Parameter(ParameterSetName = 'Configure')]
    [switch]$DisconnectOnExit,

    [Parameter(ParameterSetName = 'Audit')]
    [Parameter(ParameterSetName = 'Configure')]
    [ValidateNotNullOrEmpty()]
    [string]$LogPath = 'C:\Logs',

    [Parameter(ParameterSetName = 'Help')]
    [Alias('h')]
    [switch]$Help
)

begin {
    Set-StrictMode -Version Latest
    $ErrorActionPreference = 'Stop'

    $script:ScriptName = 'Set-UserReportedMessageSettings'
    $script:ScriptVersion = '1.0.0'
    $script:LogFile = $null
    $script:ConnectedByScript = $false

    function Show-ScriptHelp {
        [CmdletBinding()]
        param()

        Write-Host ''
        Write-Host '===============================================================================' -ForegroundColor Cyan
        Write-Host "  $($script:ScriptName) v$($script:ScriptVersion) - User Reported Message Settings" -ForegroundColor Cyan
        Write-Host '===============================================================================' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'DESCRIPTION:' -ForegroundColor Yellow
        Write-Host '  Audits and configures Microsoft Defender for Office 365 / Exchange Online'
        Write-Host '  User Reported Message settings (phishing, junk, and not-junk destinations).'
        Write-Host ''
        Write-Host 'SYNTAX:' -ForegroundColor Yellow
        Write-Host '  Audit current configuration:' -ForegroundColor White
        Write-Host '    .\Set-UserReportedMessageSettings.ps1 -ShowCurrent [-PassThru]' -ForegroundColor Gray
        Write-Host ''
        Write-Host '  Update reporting destination:' -ForegroundColor White
        Write-Host '    .\Set-UserReportedMessageSettings.ps1 -Destination <MicrosoftOnly|MicrosoftAndCustomMailbox|CustomMailboxOnly>' -ForegroundColor Gray
        Write-Host '        [-CustomReportingMailbox <email>] [-Force] [-WhatIf] [-PassThru]' -ForegroundColor Gray
        Write-Host '        [-DisconnectOnExit] [-LogPath <string>]' -ForegroundColor Gray
        Write-Host ''
        Write-Host 'EXAMPLES:' -ForegroundColor Yellow
        Write-Host '  1. Inspect current User Reported Message settings:' -ForegroundColor Green
        Write-Host '     .\Set-UserReportedMessageSettings.ps1 -ShowCurrent'
        Write-Host ''
        Write-Host '  2. Send all user-reported phishing/junk messages directly to Microsoft only:' -ForegroundColor Green
        Write-Host '     .\Set-UserReportedMessageSettings.ps1 -Destination MicrosoftOnly'
        Write-Host ''
        Write-Host '  3. Send user reports to BOTH Microsoft and security@elektrimont.pl:' -ForegroundColor Green
        Write-Host '     .\Set-UserReportedMessageSettings.ps1 -Destination MicrosoftAndCustomMailbox `'
        Write-Host '       -CustomReportingMailbox "security@elektrimont.pl"'
        Write-Host ''
        Write-Host '  4. Dry-run simulation (-WhatIf) before applying changes:' -ForegroundColor Green
        Write-Host '     .\Set-UserReportedMessageSettings.ps1 -Destination MicrosoftAndCustomMailbox `'
        Write-Host '       -CustomReportingMailbox "security@elektrimont.pl" -WhatIf'
        Write-Host ''
        Write-Host '  5. App-Only X.509 certificate authentication (unattended):' -ForegroundColor Green
        Write-Host '     .\Set-UserReportedMessageSettings.ps1 -Destination MicrosoftOnly `'
        Write-Host '       -AppId "<AppId>" -CertificateThumbprint "<Thumbprint>" `'
        Write-Host '       -Organization "elektrimont.onmicrosoft.com" -Force -DisconnectOnExit'
        Write-Host ''
        Write-Host 'DEFENDER PORTAL:' -ForegroundColor Yellow
        Write-Host '  https://security.microsoft.com/userSubmissionsReportMessage'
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

    function Get-EffectiveDestinationMode {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [object]$Policy
        )

        $toMs = [bool]$Policy.EnableReportToMicrosoft
        $toCustom = [bool]($Policy.ReportPhishToCustomizedAddress -or $Policy.ReportJunkToCustomizedAddress -or $Policy.ReportNotJunkToCustomizedAddress)

        if ($toMs -and $toCustom) { return 'MicrosoftAndCustomMailbox' }
        if ($toMs -and -not $toCustom) { return 'MicrosoftOnly' }
        if (-not $toMs -and $toCustom) { return 'CustomMailboxOnly' }
        return 'Disabled'
    }

    function Get-ReportSubmissionSnapshot {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [string]$PolicyName,

            [Parameter(Mandatory = $true)]
            [string]$RuleName
        )

        $policy = Get-ReportSubmissionPolicy -Identity $PolicyName -ErrorAction Stop
        $rule = Get-ReportSubmissionRule -Identity $RuleName -ErrorAction SilentlyContinue

        $phishAddresses = @($policy.ReportPhishAddresses | Where-Object { $_ })
        $junkAddresses = @($policy.ReportJunkAddresses | Where-Object { $_ })
        $notJunkAddresses = @($policy.ReportNotJunkAddresses | Where-Object { $_ })
        $ruleSentTo = if ($rule -and $rule.SentTo) { @($rule.SentTo) } else { @() }

        return [PSCustomObject]@{
            PolicyIdentity                   = [string]$policy.Identity
            EffectiveDestination             = Get-EffectiveDestinationMode -Policy $policy
            EnableReportToMicrosoft          = [bool]$policy.EnableReportToMicrosoft
            ReportPhishToCustomizedAddress   = [bool]$policy.ReportPhishToCustomizedAddress
            ReportPhishAddresses             = $phishAddresses
            ReportJunkToCustomizedAddress    = [bool]$policy.ReportJunkToCustomizedAddress
            ReportJunkAddresses              = $junkAddresses
            ReportNotJunkToCustomizedAddress = [bool]$policy.ReportNotJunkToCustomizedAddress
            ReportNotJunkAddresses           = $notJunkAddresses
            RuleExists                       = [bool]($null -ne $rule)
            RuleIdentity                     = if ($rule) { [string]$rule.Identity } else { 'None' }
            RuleState                        = if ($rule) { [string]$rule.State } else { 'NotConfigured' }
            RuleSentTo                       = $ruleSentTo
            LogFile                          = $script:LogFile
            Timestamp                        = Get-Date
        }
    }

    function Show-SnapshotSummary {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [PSCustomObject]$Snapshot,

            [Parameter(Mandatory = $true)]
            [string]$Title
        )

        $phishList = @($Snapshot.ReportPhishAddresses | Where-Object { $_ })
        $junkList = @($Snapshot.ReportJunkAddresses | Where-Object { $_ })
        $notJunkList = @($Snapshot.ReportNotJunkAddresses | Where-Object { $_ })
        $ruleSentToList = @($Snapshot.RuleSentTo | Where-Object { $_ })

        $phishStr = if ($phishList.Count -gt 0) { $phishList -join ', ' } else { 'None' }
        $junkStr = if ($junkList.Count -gt 0) { $junkList -join ', ' } else { 'None' }
        $notJunkStr = if ($notJunkList.Count -gt 0) { $notJunkList -join ', ' } else { 'None' }
        $ruleSentToStr = if ($ruleSentToList.Count -gt 0) { $ruleSentToList -join ', ' } else { 'None' }

        Write-Host ''
        Write-Host '===============================================================================' -ForegroundColor Green
        Write-Host "  $Title" -ForegroundColor Green
        Write-Host '===============================================================================' -ForegroundColor Green
        Write-Host ("  Policy Identity         : {0}" -f $Snapshot.PolicyIdentity) -ForegroundColor White
        Write-Host ("  Effective Destination   : {0}" -f $Snapshot.EffectiveDestination) -ForegroundColor Yellow
        Write-Host ("  Report to Microsoft     : {0}" -f $Snapshot.EnableReportToMicrosoft) -ForegroundColor White
        Write-Host ("  Custom Phish Reporting  : {0} ({1})" -f $Snapshot.ReportPhishToCustomizedAddress, $phishStr) -ForegroundColor White
        Write-Host ("  Custom Junk Reporting   : {0} ({1})" -f $Snapshot.ReportJunkToCustomizedAddress, $junkStr) -ForegroundColor White
        Write-Host ("  Custom NotJunk Reporting: {0} ({1})" -f $Snapshot.ReportNotJunkToCustomizedAddress, $notJunkStr) -ForegroundColor White
        Write-Host ("  Submission Rule         : {0} (State: {1} | SentTo: {2})" -f $Snapshot.RuleIdentity, $Snapshot.RuleState, $ruleSentToStr) -ForegroundColor White
        Write-Host ("  Defender Portal         : https://security.microsoft.com/userSubmissionsReportMessage") -ForegroundColor DarkGray
        Write-Host ("  Log File                : {0}" -f $Snapshot.LogFile) -ForegroundColor Gray
        Write-Host '===============================================================================' -ForegroundColor Green
        Write-Host ''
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

        # Parameter cross-validation before connecting to cloud
        if ($PSCmdlet.ParameterSetName -eq 'Configure') {
            $requiresCustomMailbox = $Destination -in @('MicrosoftAndCustomMailbox', 'CustomMailboxOnly')
            if ($requiresCustomMailbox -and [string]::IsNullOrWhiteSpace($CustomReportingMailbox)) {
                throw "Parameter -CustomReportingMailbox is required when -Destination is '$Destination' (e.g., -CustomReportingMailbox 'security@elektrimont.pl')."
            }
            if (-not $requiresCustomMailbox -and -not [string]::IsNullOrWhiteSpace($CustomReportingMailbox)) {
                Write-Log -Message "Ignoring -CustomReportingMailbox ('$CustomReportingMailbox') because -Destination is 'MicrosoftOnly'." -Level 'WARN'
            }
        }

        Test-ExchangeOnlineModule
        Connect-ExchangeSession

        # Retrieve current state first (for both Audit and Configure modes)
        Write-Log -Message "Querying current User Reported Message policy ('$PolicyIdentity') and rule ('$RuleIdentity')..." -Level 'INFO'
        $beforeSnapshot = Get-ReportSubmissionSnapshot -PolicyName $PolicyIdentity -RuleName $RuleIdentity

        if ($PSCmdlet.ParameterSetName -eq 'Audit') {
            Show-SnapshotSummary -Snapshot $beforeSnapshot -Title 'CURRENT USER REPORTED MESSAGE SETTINGS'
            if ($PassThru.IsPresent) {
                $beforeSnapshot
            }
            return
        }

        # Pre-flight validate custom reporting mailbox if required
        $resolvedCustomMailbox = $null
        if ($Destination -in @('MicrosoftAndCustomMailbox', 'CustomMailboxOnly')) {
            Write-Log -Message "Validating custom reporting mailbox '$CustomReportingMailbox' in Exchange Online..." -Level 'INFO'
            $recipient = Get-EXORecipient -Identity $CustomReportingMailbox -ErrorAction SilentlyContinue
            if (-not $recipient) {
                throw "Custom reporting mailbox '$CustomReportingMailbox' could not be found in Exchange Online. Create it first (e.g., with New-ExchangeSharedMailbox.ps1)."
            }
            $resolvedCustomMailbox = [string]$recipient.PrimarySmtpAddress
            Write-Log -Message "Validated custom reporting mailbox: '$resolvedCustomMailbox' ($($recipient.RecipientTypeDetails))." -Level 'SUCCESS'
        }

        $actionSummary = switch ($Destination) {
            'MicrosoftOnly'             { "Route user-reported messages EXCLUSIVELY to Microsoft (disable custom reporting mailbox)" }
            'MicrosoftAndCustomMailbox' { "Route user-reported messages to BOTH Microsoft and '$resolvedCustomMailbox'" }
            'CustomMailboxOnly'         { "Route user-reported messages EXCLUSIVELY to '$resolvedCustomMailbox' (disable Microsoft direct reporting)" }
        }

        if (-not (Confirm-UserAction -PromptMessage "Apply change: ${actionSummary}?")) {
            Write-Log -Message 'Operation cancelled by administrator.' -Level 'WARN'
            return
        }

        # Apply ReportSubmissionPolicy
        if ($Destination -eq 'MicrosoftOnly') {
            if ($PSCmdlet.ShouldProcess($PolicyIdentity, 'Set EnableReportToMicrosoft=$true and disable all custom reporting addresses')) {
                Write-Log -Message "Updating '$PolicyIdentity' to MicrosoftOnly..." -Level 'INFO'
                Set-ReportSubmissionPolicy -Identity $PolicyIdentity `
                    -EnableReportToMicrosoft $true `
                    -ReportJunkToCustomizedAddress $false `
                    -ReportJunkAddresses $null `
                    -ReportNotJunkToCustomizedAddress $false `
                    -ReportNotJunkAddresses $null `
                    -ReportPhishToCustomizedAddress $false `
                    -ReportPhishAddresses $null `
                    -ErrorAction Stop
                Write-Log -Message "Policy '$PolicyIdentity' updated to MicrosoftOnly." -Level 'SUCCESS'
            }

            if ($beforeSnapshot.RuleExists) {
                if ($PSCmdlet.ShouldProcess($RuleIdentity, 'Remove custom ReportSubmissionRule')) {
                    Write-Log -Message "Removing legacy report submission rule '$RuleIdentity'..." -Level 'INFO'
                    Remove-ReportSubmissionRule -Identity $RuleIdentity -Confirm:$false -ErrorAction Stop
                    Write-Log -Message "Rule '$RuleIdentity' removed." -Level 'SUCCESS'
                }
            }
            else {
                Write-Log -Message "No custom rule '$RuleIdentity' present; nothing to remove." -Level 'INFO'
            }
        }
        else {
            $enableMs = ($Destination -eq 'MicrosoftAndCustomMailbox')
            if ($PSCmdlet.ShouldProcess($PolicyIdentity, "Set EnableReportToMicrosoft=$enableMs and route custom reports to '$resolvedCustomMailbox'")) {
                Write-Log -Message "Updating '$PolicyIdentity' to $Destination (Custom Mailbox: $resolvedCustomMailbox)..." -Level 'INFO'
                Set-ReportSubmissionPolicy -Identity $PolicyIdentity `
                    -EnableReportToMicrosoft $enableMs `
                    -ReportJunkToCustomizedAddress $true `
                    -ReportJunkAddresses $resolvedCustomMailbox `
                    -ReportNotJunkToCustomizedAddress $true `
                    -ReportNotJunkAddresses $resolvedCustomMailbox `
                    -ReportPhishToCustomizedAddress $true `
                    -ReportPhishAddresses $resolvedCustomMailbox `
                    -ErrorAction Stop
                Write-Log -Message "Policy '$PolicyIdentity' updated." -Level 'SUCCESS'
            }

            if ($beforeSnapshot.RuleExists) {
                if ($PSCmdlet.ShouldProcess($RuleIdentity, "Update SentTo to '$resolvedCustomMailbox'")) {
                    Write-Log -Message "Updating existing report submission rule '$RuleIdentity' -> '$resolvedCustomMailbox'..." -Level 'INFO'
                    Set-ReportSubmissionRule -Identity $RuleIdentity -SentTo $resolvedCustomMailbox -ErrorAction Stop
                    Write-Log -Message "Rule '$RuleIdentity' updated." -Level 'SUCCESS'
                }
            }
            else {
                if ($PSCmdlet.ShouldProcess($RuleIdentity, "Create ReportSubmissionRule with SentTo '$resolvedCustomMailbox'")) {
                    Write-Log -Message "Creating report submission rule '$RuleIdentity' -> '$resolvedCustomMailbox'..." -Level 'INFO'
                    $null = New-ReportSubmissionRule -Name $RuleIdentity -SentTo $resolvedCustomMailbox -ErrorAction Stop
                    Write-Log -Message "Rule '$RuleIdentity' created." -Level 'SUCCESS'
                }
            }
        }

        # Re-read state after change for verification
        $afterSnapshot = Get-ReportSubmissionSnapshot -PolicyName $PolicyIdentity -RuleName $RuleIdentity
        $summaryTitle = if ($WhatIfPreference) {
            'USER REPORTED MESSAGE SETTINGS (WHATIF - CURRENT UNCHANGED STATE)'
        }
        else {
            'UPDATED USER REPORTED MESSAGE SETTINGS'
        }
        Show-SnapshotSummary -Snapshot $afterSnapshot -Title $summaryTitle

        if ($PassThru.IsPresent) {
            $afterSnapshot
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
