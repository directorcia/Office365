<#
.SYNOPSIS
    Report Exchange Online mailbox settings and compare them with recommended values.

.DESCRIPTION
    Reads every Exchange Online mailbox (or only the mailboxes given with -Identity) and reports
    auditing, deleted item retention, forwarding, litigation hold, archive, POP, IMAP and message
    size settings. Each mailbox is marked compliant or non-compliant.

    A mailbox is compliant when all of the following are true (same checks as earlier versions):
      - mailbox auditing is enabled (AuditEnabled)
      - the audit log age limit is more than 90 days (AuditLogAgeLimit)
      - deleted items are retained for 30 days or more (RetainDeletedItemsFor)
      - no forwarding address is set (ForwardingAddress and ForwardingSmtpAddress are empty)
      - litigation hold is enabled (LitigationHoldEnabled)
      - the archive is active (ArchiveStatus = Active)
      - POP and IMAP are disabled (PopEnabled and ImapEnabled from Get-CASMailbox)
    The thresholds can be changed with -MinimumAuditLogAgeDays and -MinimumRetainDeletedItemsDays.

    The script is read-only. It never changes a mailbox.

    One object per mailbox is written to the pipeline, so results can be filtered, sorted or exported
    with standard PowerShell commands. Progress and the summary are written to the information stream;
    hide them with -InformationAction SilentlyContinue. Use -CsvPath, -JsonPath or -LogPath to write
    files. No file is written by default, and an existing file is never overwritten unless -Force is used.

    If the CAS mailbox settings (POP/IMAP) cannot be read for a mailbox, the error is recorded in
    CasLookupError, the mailbox is marked non-compliant (as in earlier versions) and the script
    continues with the next mailbox. Mailbox types that do not have CAS mailbox settings
    (SchedulingMailbox, GroupMailbox, TeamMailbox and PublicFolderMailbox) are an exception: when
    their CAS lookup returns not found (HTTP 404), POP and IMAP are treated as not applicable
    (PopEnabled and ImapEnabled are blank), CasLookupError stays empty, the mailbox is not marked
    non-compliant for that reason and the exit code is not affected.

    Sessions: an existing Exchange Online session is reused and left connected. The script connects
    (Connect-ExchangeOnline) only when no session exists, and disconnects only a session it opened
    itself, unless -KeepConnected is used.

.PARAMETER Identity
    Limit the check to one or more mailboxes, matched against UserPrincipalName, PrimarySmtpAddress,
    Alias, DisplayName or ExternalDirectoryObjectId. Omit to check every mailbox. Alias: -Mailbox.

.PARAMETER Mailbox
    Alias of -Identity.

.PARAMETER Csv
    Write the results to a CSV file. Uses -CsvPath when given; otherwise writes a timestamped file
    o365-mx-check-yyyyMMddHHmmss.csv in the current directory. Earlier versions always wrote
    ..\o365-mx-check<timestamp>.csv in the parent directory.

.PARAMETER CsvPath
    Write the results to this CSV file (UTF-8 with BOM). Implies -Csv. The parent directory must
    already exist. An existing file is not overwritten unless -Force is used.

.PARAMETER JsonPath
    Write the results to this JSON file (UTF-8 with BOM). The parent directory must already exist.
    An existing file is not overwritten unless -Force is used.

.PARAMETER LogPath
    Write the progress, per-mailbox details and summary to this log file (UTF-8 with BOM, timestamped
    lines). Earlier versions always started a transcript at ..\o365-mx-check.txt; logging is now opt-in.
    An existing file is not overwritten unless -Force is used.

.PARAMETER Force
    Allow -CsvPath, -JsonPath or -LogPath to overwrite an existing file.

.PARAMETER NonCompliantOnly
    Return only mailboxes that are not compliant. The summary still counts every mailbox checked.

.PARAMETER Detailed
    Show the settings of every mailbox in the information stream (the per-mailbox output of earlier versions).

.PARAMETER MinimumAuditLogAgeDays
    Audit log age limit (days) that a mailbox must exceed to be compliant. Default: 90.

.PARAMETER MinimumRetainDeletedItemsDays
    Number of days deleted items must be retained for a mailbox to be compliant. Default: 30.

.PARAMETER PassThru
    Accepted for compatibility. Results are always written to the pipeline.

.PARAMETER NoConnect
    Never sign in. Use only an existing Exchange Online session and stop with exit code 1 if there is none.

.PARAMETER KeepConnected
    Leave an Exchange Online session that this script opened connected when it finishes.

.PARAMETER FailOnNonCompliant
    Exit with code 2 when the run completes without read errors but one or more mailboxes are not
    compliant (useful for scheduled checks).

.EXAMPLE
    .\o365-mx-check.ps1
    Checks every mailbox and writes one result object per mailbox to the pipeline.

.EXAMPLE
    .\o365-mx-check.ps1 -Csv
    Checks every mailbox and writes o365-mx-check-<timestamp>.csv in the current directory.

.EXAMPLE
    .\o365-mx-check.ps1 -CsvPath .\mailboxes.csv -Detailed
    Writes the results to mailboxes.csv and shows the settings of every mailbox.

.EXAMPLE
    .\o365-mx-check.ps1 -NonCompliantOnly -InformationAction SilentlyContinue | Format-Table DisplayName, NonCompliantReasons
    Lists only non-compliant mailboxes and the reasons.

.EXAMPLE
    .\o365-mx-check.ps1 -Identity user@contoso.com -NoConnect
    Checks one mailbox using an existing Exchange Online session only.

.OUTPUTS
    PSCustomObject with DisplayName, UserPrincipalName, PrimarySMTPAddress, RecipientTypeDetails,
    WhenCreated, AuditEnabled, AuditLogAgeLimit, AuditLogAgeLimitDays, RetainDeletedItemsFor,
    RetainDeletedItemsDays, ForwardingAddress, ForwardingSmtpAddress, DeliverToMailboxAndForward,
    LitigationHoldEnabled, ArchiveStatus, PopEnabled, ImapEnabled, MaxSendSize, MaxReceiveSize,
    CasLookupError, MailboxCompliant and NonCompliantReasons.

.NOTES
    Author: CIAOPS
    Version: 2.0
    Requires: PowerShell 5.1 or PowerShell 7+, ExchangeOnlineManagement.
    Permissions: Exchange Online recipient read access (for example the View-Only Recipients role).

.LINK
    https://github.com/directorcia/Office365/wiki/Exchange-Online-Mailbox-Settings-Check

.LINK
    https://github.com/directorcia/Office365/blob/master/o365-mx-check.ps1

.LINK
    https://learn.microsoft.com/en-us/purview/audit-mailboxes
#>

#Requires -Version 5.1
[CmdletBinding()]
param(
    [Alias('Mailbox')]
    [ValidateNotNullOrEmpty()]
    [string[]]$Identity,

    [Alias('ExportCsv')]
    [switch]$Csv,

    [ValidateNotNullOrEmpty()]
    [string]$CsvPath,

    [ValidateNotNullOrEmpty()]
    [string]$JsonPath,

    [ValidateNotNullOrEmpty()]
    [string]$LogPath,

    [switch]$Force,

    [switch]$NonCompliantOnly,

    [switch]$Detailed,

    [ValidateRange(0, 36500)]
    [int]$MinimumAuditLogAgeDays = 90,

    [ValidateRange(0, 36500)]
    [int]$MinimumRetainDeletedItemsDays = 30,

    [switch]$PassThru,

    [switch]$NoConnect,

    [switch]$KeepConnected,

    [switch]$FailOnNonCompliant
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:ScriptVersion = '2.0'
$script:ExoConnectedByScript = $false
$script:LogFullPath = $null
# Mailbox types that do not have CAS mailbox (POP/IMAP) settings.
$script:NonCasRecipientTypes = @('SchedulingMailbox', 'GroupMailbox', 'TeamMailbox', 'PublicFolderMailbox')

#region Helpers

function Get-SafeProperty {
    # StrictMode-safe, case-insensitive property read.
    param([object]$InputObject, [Parameter(Mandatory)][string]$Name, [object]$Default = $null)
    if ($null -eq $InputObject) { return $Default }
    if ($InputObject -is [System.Collections.IDictionary]) {
        foreach ($key in @($InputObject.Keys)) {
            if ([string]$key -ieq $Name) {
                if ($null -eq $InputObject[$key]) { return $Default }
                return $InputObject[$key]
            }
        }
        return $Default
    }
    foreach ($property in $InputObject.PSObject.Properties) {
        if ($property.Name -ieq $Name) {
            if ($null -eq $property.Value) { return $Default }
            return $property.Value
        }
    }
    return $Default
}

function ConvertTo-NullableBool {
    param([object]$Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [bool]) { return $Value }
    $text = ([string]$Value).Trim()
    if ($text -ieq 'true') { return $true }
    if ($text -ieq 'false') { return $false }
    return $null
}

function Get-SafeDaysValue {
    # Converts an Exchange time span such as '90.00:00:00' to whole days. $null if it cannot be parsed.
    param([object]$Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [timespan]) { return $Value.Days }
    $parsed = [timespan]::Zero
    if ([timespan]::TryParse([string]$Value, [ref]$parsed)) { return $parsed.Days }
    return $null
}

function Write-InfoMessage {
    param([AllowEmptyString()][string]$Message)
    Write-Information -MessageData $Message -InformationAction Continue
    if ($script:LogFullPath) {
        $line = '[{0}] {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
        [System.IO.File]::AppendAllText($script:LogFullPath, $line + [Environment]::NewLine, (New-Object System.Text.UTF8Encoding($false)))
    }
}

function Resolve-OutputPath {
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$ParameterName)
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    $parent = Split-Path -Path $full -Parent
    if ($parent -and -not (Test-Path -LiteralPath $parent -PathType Container)) {
        throw "The folder for -$ParameterName does not exist: $parent"
    }
    if ((Test-Path -LiteralPath $full -PathType Container)) {
        throw "-$ParameterName points to a folder, not a file: $full"
    }
    if ((Test-Path -LiteralPath $full) -and -not $Force) {
        throw "The file for -$ParameterName already exists: $full. Use -Force to overwrite it or choose another path."
    }
    return $full
}

function Write-OutputFile {
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$Lines)
    [System.IO.File]::WriteAllLines($Path, $Lines, (New-Object System.Text.UTF8Encoding($true)))
}

function Import-RequiredModule {
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][string]$ProbeCommand)
    if ($null -ne (Get-Command -Name $ProbeCommand -ErrorAction SilentlyContinue)) { return }
    if ($null -eq (Get-Module -ListAvailable -Name $Name | Select-Object -First 1)) {
        throw "The $Name module is not installed. Install it with: Install-Module $Name -Scope CurrentUser"
    }
    Import-Module -Name $Name -ErrorAction Stop
}

function Get-PreferredCommand {
    param([Parameter(Mandatory)][string[]]$Names)
    foreach ($name in $Names) {
        $command = Get-Command -Name $name -ErrorAction SilentlyContinue
        if ($command) { return $command }
    }
    return $null
}

function Test-ExoSession {
    $cmd = Get-Command -Name 'Get-ConnectionInformation' -ErrorAction SilentlyContinue
    if ($null -ne $cmd) {
        $connections = @(Get-ConnectionInformation -ErrorAction SilentlyContinue | Where-Object {
                [string](Get-SafeProperty -InputObject $_ -Name 'State' -Default '') -eq 'Connected' -and
                [string](Get-SafeProperty -InputObject $_ -Name 'ConnectionUri' -Default 'outlook.office365.com') -notmatch 'compliance|protection'
            })
        return ($connections.Count -gt 0)
    }
    if ($null -eq (Get-Command -Name 'Get-OrganizationConfig' -ErrorAction SilentlyContinue)) { return $false }
    try { $null = Get-OrganizationConfig -ErrorAction Stop; return $true } catch { return $false }
}

function Connect-ExoSession {
    Import-RequiredModule -Name 'ExchangeOnlineManagement' -ProbeCommand 'Get-Mailbox'
    if (Test-ExoSession) {
        Write-Verbose 'Reusing the existing Exchange Online session.'
        return
    }
    if ($NoConnect) {
        throw 'Not connected to Exchange Online and -NoConnect was specified. Connect first (for example Connect-ExchangeOnline) or omit -NoConnect.'
    }
    if ($null -eq (Get-Command -Name 'Connect-ExchangeOnline' -ErrorAction SilentlyContinue)) {
        throw 'Connect-ExchangeOnline is not available. Install the ExchangeOnlineManagement module or connect first.'
    }
    Write-InfoMessage 'Connecting to Exchange Online...'
    Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
    $script:ExoConnectedByScript = $true
}

function Disconnect-ScriptSession {
    if ($KeepConnected) { return }
    if ($script:ExoConnectedByScript) {
        try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop | Out-Null }
        catch { Write-Verbose "Disconnect-ExchangeOnline failed: $($_.Exception.Message)" }
        $script:ExoConnectedByScript = $false
    }
}

function Test-IdentityMatch {
    param([object]$Mailbox, [string[]]$Values)
    $candidates = @(@('UserPrincipalName', 'PrimarySmtpAddress', 'Alias', 'DisplayName', 'ExternalDirectoryObjectId') |
        ForEach-Object { ([string](Get-SafeProperty -InputObject $Mailbox -Name $_ -Default '')).Trim() } |
        Where-Object { $_ })
    foreach ($value in $Values) {
        foreach ($candidate in $candidates) {
            if ($candidate -ieq $value.Trim()) { return $true }
        }
    }
    return $false
}

function Get-ShortErrorMessage {
    param([Parameter(Mandatory)][System.Management.Automation.ErrorRecord]$ErrorRecord)
    $message = (([string]$ErrorRecord.Exception.Message) -replace '\s+', ' ').Trim()
    if ($message.Length -gt 300) { $message = $message.Substring(0, 300) + '...' }
    return $message
}

function Test-CasLookupNotFound {
    # True when a CAS mailbox lookup failed because the object does not exist (HTTP 404 / NotFound).
    param([AllowEmptyString()][string]$Message)
    if ([string]::IsNullOrWhiteSpace($Message)) { return $false }
    return ($Message -match '(?i)(\b404\b|not\s*found|couldn''t be found|could not be found|cannot be found|can''t be found|No CAS mailbox was returned|ManagementObjectNotFound)')
}

function ConvertTo-MailboxCheckResult {
    param(
        [object]$Mailbox,
        [object]$CasMailbox,
        [AllowEmptyString()][string]$CasLookupError = '',
        [switch]$CasNotApplicable,
        [int]$AuditLimitDays,
        [int]$RetainMinimumDays
    )
    $reasons = New-Object 'System.Collections.Generic.List[string]'

    $auditEnabled = ConvertTo-NullableBool -Value (Get-SafeProperty -InputObject $Mailbox -Name 'AuditEnabled')
    if (-not $auditEnabled) { $reasons.Add('Mailbox auditing is not enabled') }

    $auditLimit = Get-SafeProperty -InputObject $Mailbox -Name 'AuditLogAgeLimit'
    $auditDays = Get-SafeDaysValue -Value $auditLimit
    if (($null -eq $auditDays) -or ($auditDays -le $AuditLimitDays)) { $reasons.Add("Audit log age limit is not more than $AuditLimitDays days") }

    $retain = Get-SafeProperty -InputObject $Mailbox -Name 'RetainDeletedItemsFor'
    $retainDays = Get-SafeDaysValue -Value $retain
    if (($null -eq $retainDays) -or ($retainDays -lt $RetainMinimumDays)) { $reasons.Add("Deleted items are retained for less than $RetainMinimumDays days") }

    $forwardingAddress = [string](Get-SafeProperty -InputObject $Mailbox -Name 'ForwardingAddress' -Default '')
    $forwardingSmtp = [string](Get-SafeProperty -InputObject $Mailbox -Name 'ForwardingSmtpAddress' -Default '')
    if (-not [string]::IsNullOrEmpty($forwardingAddress)) { $reasons.Add('Forwarding address is set') }
    if (-not [string]::IsNullOrEmpty($forwardingSmtp)) { $reasons.Add('Forwarding SMTP address is set') }

    $litigationHold = ConvertTo-NullableBool -Value (Get-SafeProperty -InputObject $Mailbox -Name 'LitigationHoldEnabled')
    if (-not $litigationHold) { $reasons.Add('Litigation hold is not enabled') }

    $archiveStatus = [string](Get-SafeProperty -InputObject $Mailbox -Name 'ArchiveStatus' -Default '')
    if ($archiveStatus -ne 'Active') { $reasons.Add('Archive is not active') }

    $pop = $null
    $imap = $null
    if ($null -ne $CasMailbox) {
        $pop = ConvertTo-NullableBool -Value (Get-SafeProperty -InputObject $CasMailbox -Name 'PopEnabled')
        $imap = ConvertTo-NullableBool -Value (Get-SafeProperty -InputObject $CasMailbox -Name 'ImapEnabled')
        if ($pop) { $reasons.Add('POP is enabled') }
        if ($imap) { $reasons.Add('IMAP is enabled') }
    }
    elseif ($CasNotApplicable) {
        # Mailbox types without CAS mailbox settings: POP/IMAP are not applicable (left blank).
        $CasLookupError = ''
    }
    else {
        if ([string]::IsNullOrWhiteSpace($CasLookupError)) { $CasLookupError = 'Unknown error' }
        $reasons.Add('CAS mailbox settings (POP/IMAP) could not be read')
    }

    return [pscustomobject][ordered]@{
        DisplayName                = [string](Get-SafeProperty -InputObject $Mailbox -Name 'DisplayName' -Default '')
        UserPrincipalName          = [string](Get-SafeProperty -InputObject $Mailbox -Name 'UserPrincipalName' -Default '')
        PrimarySMTPAddress         = [string](Get-SafeProperty -InputObject $Mailbox -Name 'PrimarySmtpAddress' -Default '')
        RecipientTypeDetails       = [string](Get-SafeProperty -InputObject $Mailbox -Name 'RecipientTypeDetails' -Default '')
        WhenCreated                = Get-SafeProperty -InputObject $Mailbox -Name 'WhenCreated'
        AuditEnabled               = $auditEnabled
        AuditLogAgeLimit           = if ($null -ne $auditLimit) { [string]$auditLimit } else { $null }
        AuditLogAgeLimitDays       = $auditDays
        RetainDeletedItemsFor      = if ($null -ne $retain) { [string]$retain } else { $null }
        RetainDeletedItemsDays     = $retainDays
        ForwardingAddress          = $forwardingAddress
        ForwardingSmtpAddress      = $forwardingSmtp
        DeliverToMailboxAndForward = ConvertTo-NullableBool -Value (Get-SafeProperty -InputObject $Mailbox -Name 'DeliverToMailboxAndForward')
        LitigationHoldEnabled      = $litigationHold
        ArchiveStatus              = $archiveStatus
        PopEnabled                 = $pop
        ImapEnabled                = $imap
        MaxSendSize                = [string](Get-SafeProperty -InputObject $Mailbox -Name 'MaxSendSize' -Default '')
        MaxReceiveSize             = [string](Get-SafeProperty -InputObject $Mailbox -Name 'MaxReceiveSize' -Default '')
        CasLookupError             = $CasLookupError
        MailboxCompliant           = ($reasons.Count -eq 0)
        NonCompliantReasons        = ($reasons -join '; ')
    }
}

function Write-MailboxDetail {
    param([Parameter(Mandatory)][object]$Result)
    Write-InfoMessage "Mailbox = $($Result.DisplayName) [$($Result.UserPrincipalName)]"
    Write-InfoMessage "  Primary SMTP address = $($Result.PrimarySMTPAddress)"
    Write-InfoMessage "  Created = $($Result.WhenCreated)"
    Write-InfoMessage "  Audit enabled = $($Result.AuditEnabled)"
    Write-InfoMessage "  Audit log limit (days) = $($Result.AuditLogAgeLimitDays)"
    Write-InfoMessage "  Retain deleted items for (days) = $($Result.RetainDeletedItemsDays)"
    if ($Result.ForwardingAddress) { Write-InfoMessage "  Forwarding address = $($Result.ForwardingAddress)" }
    if ($Result.ForwardingSmtpAddress) { Write-InfoMessage "  Forwarding SMTP address = $($Result.ForwardingSmtpAddress)" }
    Write-InfoMessage "  Litigation hold = $($Result.LitigationHoldEnabled)"
    Write-InfoMessage "  Archive status = $($Result.ArchiveStatus)"
    Write-InfoMessage "  Max send size = $($Result.MaxSendSize)"
    Write-InfoMessage "  Max receive size = $($Result.MaxReceiveSize)"
    if ($Result.CasLookupError) {
        Write-InfoMessage "  Further mailbox details not found - $($Result.CasLookupError)"
    }
    elseif (($script:NonCasRecipientTypes -contains $Result.RecipientTypeDetails) -and ($null -eq $Result.PopEnabled) -and ($null -eq $Result.ImapEnabled)) {
        Write-InfoMessage "  POP3/IMAP = N/A (CAS mailbox settings do not apply to $($Result.RecipientTypeDetails))"
    }
    else {
        Write-InfoMessage "  POP3 enabled = $($Result.PopEnabled)"
        Write-InfoMessage "  IMAP enabled = $($Result.ImapEnabled)"
    }
    if ($Result.MailboxCompliant) { Write-InfoMessage '  Compliant = True' }
    else { Write-InfoMessage "  Compliant = False - $($Result.NonCompliantReasons)" }
}

#endregion Helpers

$exitCode = 0
$results = New-Object 'System.Collections.Generic.List[object]'

try {
    $null = $PassThru

    $csvFull = $null
    $jsonFull = $null
    if ($PSBoundParameters.ContainsKey('CsvPath')) {
        $csvFull = Resolve-OutputPath -Path $CsvPath -ParameterName 'CsvPath'
    }
    elseif ($Csv) {
        $csvFull = Resolve-OutputPath -Path (Join-Path -Path (Get-Location).ProviderPath -ChildPath ('o365-mx-check{0}.csv' -f (Get-Date -Format 'yyyyMMddHHmmss'))) -ParameterName 'Csv'
    }
    if ($PSBoundParameters.ContainsKey('JsonPath')) { $jsonFull = Resolve-OutputPath -Path $JsonPath -ParameterName 'JsonPath' }
    if ($PSBoundParameters.ContainsKey('LogPath')) {
        $script:LogFullPath = Resolve-OutputPath -Path $LogPath -ParameterName 'LogPath'
        Write-OutputFile -Path $script:LogFullPath -Lines @()
    }

    Write-InfoMessage "Mailbox settings check v$($script:ScriptVersion) - started"

    Connect-ExoSession

    $getMailboxCommand = Get-PreferredCommand -Names @('Get-EXOMailbox', 'Get-Mailbox')
    if (-not $getMailboxCommand) { throw 'Neither Get-EXOMailbox nor Get-Mailbox is available in this session.' }
    $getCasMailboxCommand = Get-PreferredCommand -Names @('Get-EXOCasMailbox', 'Get-CASMailbox')
    if (-not $getCasMailboxCommand) { throw 'Neither Get-EXOCasMailbox nor Get-CASMailbox is available in this session.' }

    Write-InfoMessage 'Getting mailboxes'
    try {
        if ($getMailboxCommand.Name -eq 'Get-EXOMailbox') {
            $properties = @('AuditEnabled', 'AuditLogAgeLimit', 'RetainDeletedItemsFor', 'ForwardingAddress', 'ForwardingSmtpAddress', 'DeliverToMailboxAndForward', 'LitigationHoldEnabled', 'ArchiveStatus', 'MaxSendSize', 'MaxReceiveSize', 'UserPrincipalName', 'PrimarySmtpAddress', 'DisplayName', 'WhenCreated', 'Alias', 'ExternalDirectoryObjectId', 'RecipientTypeDetails')
            $mailboxes = @(Get-EXOMailbox -ResultSize Unlimited -Properties $properties -ErrorAction Stop)
        }
        else {
            $mailboxes = @(Get-Mailbox -ResultSize Unlimited -ErrorAction Stop)
        }
    }
    catch {
        throw "Could not read mailboxes from Exchange Online: $($_.Exception.Message)"
    }

    if ($PSBoundParameters.ContainsKey('Identity')) {
        $mailboxes = @($mailboxes | Where-Object { Test-IdentityMatch -Mailbox $_ -Values $Identity })
        if ($mailboxes.Count -eq 0) { Write-Warning "No mailbox matched -Identity: $($Identity -join ', ')" }
    }
    $mailboxCount = $mailboxes.Count
    if ($mailboxCount -eq 0) { Write-InfoMessage 'No mailboxes to check.' }
    Write-InfoMessage "Mailboxes to check: $mailboxCount"

    $casErrorCount = 0
    $casNotApplicableCount = 0
    $index = 0
    foreach ($mailbox in $mailboxes) {
        $index++
        $displayName = [string](Get-SafeProperty -InputObject $mailbox -Name 'DisplayName' -Default '')
        $casIdentity = ''
        foreach ($name in @('PrimarySmtpAddress', 'UserPrincipalName', 'Alias', 'ExternalDirectoryObjectId')) {
            $value = ([string](Get-SafeProperty -InputObject $mailbox -Name $name -Default '')).Trim()
            if ($value) { $casIdentity = $value; break }
        }
        $percent = if ($mailboxCount -gt 0) { [int](($index / $mailboxCount) * 100) } else { 100 }
        Write-Progress -Activity 'Checking mailbox settings' -Status "$index of $mailboxCount - $displayName" -PercentComplete $percent

        $recipientType = [string](Get-SafeProperty -InputObject $mailbox -Name 'RecipientTypeDetails' -Default '')
        $casMailbox = $null
        $casLookupError = ''
        $casNotApplicable = $false
        try {
            if (-not $casIdentity) { throw 'The mailbox has no primary SMTP address, user principal name, alias or object ID.' }
            $casMailbox = & $getCasMailboxCommand.Name -Identity $casIdentity -ErrorAction Stop
            if ($casMailbox -is [array]) { $casMailbox = $casMailbox | Select-Object -First 1 }
            if ($null -eq $casMailbox) { $casLookupError = 'No CAS mailbox was returned' }
        }
        catch {
            $casMailbox = $null
            $casLookupError = Get-ShortErrorMessage -ErrorRecord $_
        }
        if ($casLookupError -and ($script:NonCasRecipientTypes -contains $recipientType) -and (Test-CasLookupNotFound -Message $casLookupError)) {
            # Expected: this mailbox type has no CAS mailbox settings, so POP/IMAP are not applicable.
            $casNotApplicable = $true
            Write-Verbose "CAS mailbox settings are not applicable for ${displayName} [$casIdentity] ($recipientType): $casLookupError"
            $casLookupError = ''
            $casNotApplicableCount++
        }
        elseif ($casLookupError) {
            $casErrorCount++
            Write-Warning "Could not read CAS mailbox settings for ${displayName} [$casIdentity]: $casLookupError"
        }

        $result = ConvertTo-MailboxCheckResult -Mailbox $mailbox -CasMailbox $casMailbox -CasLookupError $casLookupError -CasNotApplicable:$casNotApplicable -AuditLimitDays $MinimumAuditLogAgeDays -RetainMinimumDays $MinimumRetainDeletedItemsDays
        $results.Add($result)
        if ($Detailed) { Write-MailboxDetail -Result $result }
    }
    Write-Progress -Activity 'Checking mailbox settings' -Completed

    $rows = @($results.ToArray())
    $compliantCount = @($rows | Where-Object { $_.MailboxCompliant }).Count
    $nonCompliantCount = $rows.Count - $compliantCount
    Write-InfoMessage "Summary: $compliantCount compliant, $nonCompliantCount non-compliant, $($rows.Count) total"
    if ($casErrorCount -gt 0) { Write-InfoMessage "CAS mailbox settings could not be read for $casErrorCount mailbox(es)" }
    if ($casNotApplicableCount -gt 0) { Write-InfoMessage "POP/IMAP not applicable (no CAS mailbox settings) for $casNotApplicableCount mailbox(es)" }

    $reasonCounts = [ordered]@{}
    foreach ($row in $rows) {
        if (-not $row.NonCompliantReasons) { continue }
        foreach ($reason in ($row.NonCompliantReasons -split '; ')) {
            if (-not $reasonCounts.Contains($reason)) { $reasonCounts[$reason] = 0 }
            $reasonCounts[$reason]++
        }
    }
    foreach ($reason in @($reasonCounts.Keys)) { Write-InfoMessage "    $reason = $($reasonCounts[$reason])" }

    if ($csvFull) {
        $csvLines = @($rows | ConvertTo-Csv -NoTypeInformation)
        if ($rows.Count -eq 0) {
            $csvLines = @((ConvertTo-MailboxCheckResult -Mailbox $null -CasMailbox $null -AuditLimitDays $MinimumAuditLogAgeDays -RetainMinimumDays $MinimumRetainDeletedItemsDays | ConvertTo-Csv -NoTypeInformation)[0])
        }
        Write-OutputFile -Path $csvFull -Lines ([string[]]$csvLines)
        Write-InfoMessage "Results exported to CSV: $csvFull"
    }
    else {
        Write-Verbose 'No CSV created'
    }
    if ($jsonFull) {
        $json = if ($rows.Count -eq 0) { '[]' } else { ConvertTo-Json -InputObject $rows -Depth 4 }
        Write-OutputFile -Path $jsonFull -Lines ([string[]]@($json -split '\r?\n'))
        Write-InfoMessage "Results exported to JSON: $jsonFull"
    }

    $output = if ($NonCompliantOnly) { @($rows | Where-Object { -not $_.MailboxCompliant }) } else { $rows }
    foreach ($row in $output) { Write-Output $row }

    if ($casErrorCount -gt 0) { $exitCode = 1 }
    elseif ($FailOnNonCompliant -and $nonCompliantCount -gt 0) { $exitCode = 2 }

    Write-InfoMessage "Mailbox settings check v$($script:ScriptVersion) - finished"
}
catch {
    Write-Error -Message $_.Exception.Message -ErrorAction Continue
    $exitCode = 1
}
finally {
    Disconnect-ScriptSession
}

if ($exitCode -ne 0) { exit $exitCode }
