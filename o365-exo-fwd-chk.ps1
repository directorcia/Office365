<#
.SYNOPSIS
    Report Exchange Online mailboxes that forward, redirect or sweep email.

.DESCRIPTION
    Checks every Exchange Online mailbox (or only the mailboxes given with -Identity) for:
      - mailbox-level forwarding (ForwardingSmtpAddress set by the user, ForwardingAddress set by an admin),
        including whether a copy is kept in the mailbox (DeliverToMailboxAndForward)
      - enabled inbox rules that forward (ForwardTo), forward as an attachment (ForwardAsAttachmentTo)
        or redirect (RedirectTo) messages
      - enabled sweep rules (Outlook on the web), which move messages between folders

    The script is read-only. It never changes a mailbox, rule or forwarding setting.

    One object per finding is written to the pipeline, so results can be filtered, sorted or exported
    with standard PowerShell commands. Progress and the summary are written to the information stream;
    hide them with -InformationAction SilentlyContinue. Use -CsvPath, -JsonPath or -LogPath to write
    files. No file is written by default, and an existing file is never overwritten unless -Force is used.

    If inbox rules or sweep rules cannot be read for a mailbox (for example a mailbox type that does not
    support them, or missing permissions under app-only authentication), the script records a warning
    row for that mailbox (FindingType 'Inbox rule error' or 'Sweep rule error') and continues with the
    next mailbox.

    Sessions: an existing Exchange Online session is reused and left connected. The script connects
    (Connect-ExchangeOnline) only when no session exists, and disconnects only a session it opened
    itself, unless -KeepConnected is used.

.PARAMETER Identity
    Limit the check to one or more mailboxes, matched against UserPrincipalName, PrimarySmtpAddress,
    Alias, DisplayName or ExternalDirectoryObjectId. Omit to check every mailbox. Alias: -Mailbox.

.PARAMETER Mailbox
    Alias of -Identity.

.PARAMETER CsvPath
    Write the findings to this CSV file (UTF-8 with BOM). The parent directory must already exist.
    An existing file is not overwritten unless -Force is used. Alias: -CsvFile.

.PARAMETER CsvFile
    Alias of -CsvPath (name used by earlier versions).

.PARAMETER JsonPath
    Write the findings to this JSON file (UTF-8 with BOM). The parent directory must already exist.
    An existing file is not overwritten unless -Force is used.

.PARAMETER LogPath
    Write the progress and summary messages to this log file (UTF-8 with BOM, timestamped lines).
    Earlier versions always wrote o365-exo-fwd-chk-log.txt next to the script; logging is now opt-in.
    An existing file is not overwritten unless -Force is used. Alias: -LogFile.

.PARAMETER LogFile
    Alias of -LogPath (name used by earlier versions).

.PARAMETER Force
    Allow -CsvPath, -JsonPath or -LogPath to overwrite an existing file.

.PARAMETER SkipInboxRules
    Do not read inbox rules (faster in large tenants).

.PARAMETER SkipSweepRules
    Do not read sweep rules (faster in large tenants).

.PARAMETER IncludeDisabledRules
    Also report disabled inbox rules that forward or redirect, and disabled sweep rules. By default
    only enabled rules are reported.

.PARAMETER VerboseOutput
    Show a progress message for every mailbox that is checked.

.PARAMETER PassThru
    Accepted for compatibility. Findings are always written to the pipeline.

.PARAMETER NoConnect
    Never sign in. Use only an existing Exchange Online session and stop with exit code 1 if there is none.

.PARAMETER KeepConnected
    Leave an Exchange Online session that this script opened connected when it finishes.

.PARAMETER FailOnFindings
    Exit with code 2 when the run completes without read errors but one or more findings are reported
    (useful for scheduled checks).

.EXAMPLE
    .\o365-exo-fwd-chk.ps1
    Checks every mailbox and writes any forwarding, redirect or sweep findings to the pipeline.

.EXAMPLE
    .\o365-exo-fwd-chk.ps1 -CsvPath .\forwards.csv
    Checks every mailbox and also writes the findings to forwards.csv.

.EXAMPLE
    .\o365-exo-fwd-chk.ps1 -Identity user@contoso.com, shared@contoso.com -VerboseOutput
    Checks only the listed mailboxes and shows progress for each one.

.EXAMPLE
    .\o365-exo-fwd-chk.ps1 -InformationAction SilentlyContinue | Where-Object FindingType -like 'Inbox rule*'
    Returns only inbox rule findings.

.EXAMPLE
    .\o365-exo-fwd-chk.ps1 -NoConnect -JsonPath .\forwards.json -LogPath .\forwards.log
    Uses an existing Exchange Online session only and writes JSON and log files.

.OUTPUTS
    PSCustomObject with Mailbox, UPN, PrimarySmtpAddress, FindingType, RuleName, Target, Detail,
    RuleEnabled and External.

    FindingType values:
      Mailbox forwarding               - ForwardingSmtpAddress or ForwardingAddress is set on the mailbox
      Inbox rule forward               - an inbox rule forwards a copy (ForwardTo)
      Inbox rule forward as attachment - an inbox rule forwards the message as an attachment
      Inbox rule redirect              - an inbox rule redirects the message (RedirectTo)
      Sweep rule                       - a sweep rule is enabled
      Inbox rule error                 - inbox rules could not be read for this mailbox
      Sweep rule error                 - sweep rules could not be read for this mailbox

    External is True when a forwarding or redirect target is an SMTP address outside the mailbox
    organisation (a different domain), False for internal targets, and blank when it cannot be decided
    or does not apply (sweep rules, error rows).

.NOTES
    Author: CIAOPS
    Version: 2.0
    Requires: PowerShell 5.1 or PowerShell 7+, ExchangeOnlineManagement.
    Permissions: Exchange Online recipient and mailbox read access (for example the View-Only
    Recipients role). Reading inbox and sweep rules of other mailboxes needs permission to read
    mailbox content settings, which administrators normally have.

.LINK
    https://github.com/directorcia/Office365/wiki/Report-email-forwards

.LINK
    https://github.com/directorcia/Office365/blob/master/o365-exo-fwd-chk.ps1

.LINK
    https://learn.microsoft.com/en-us/microsoft-365/security/office-365-security/detect-and-remediate-outlook-rules-forms-attack
#>

#Requires -Version 5.1
[CmdletBinding()]
param(
    [Alias('Mailbox')]
    [ValidateNotNullOrEmpty()]
    [string[]]$Identity,

    [Alias('CsvFile')]
    [ValidateNotNullOrEmpty()]
    [string]$CsvPath,

    [ValidateNotNullOrEmpty()]
    [string]$JsonPath,

    [Alias('LogFile')]
    [ValidateNotNullOrEmpty()]
    [string]$LogPath,

    [switch]$Force,

    [switch]$SkipInboxRules,

    [switch]$SkipSweepRules,

    [switch]$IncludeDisabledRules,

    [switch]$VerboseOutput,

    [switch]$PassThru,

    [switch]$NoConnect,

    [switch]$KeepConnected,

    [switch]$FailOnFindings
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:ScriptVersion = '2.0'
$script:ExoConnectedByScript = $false
$script:LogFullPath = $null
$script:AcceptedDomains = @()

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

function Write-InfoMessage {
    param([AllowEmptyString()][string]$Message)
    Write-Information -MessageData $Message -InformationAction Continue
    if ($script:LogFullPath) {
        $line = '[{0}] {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
        [System.IO.File]::AppendAllText($script:LogFullPath, $line + [Environment]::NewLine, (New-Object System.Text.UTF8Encoding($false)))
    }
}

function Resolve-OutputPath {
    # Resolves a user path, checks the parent directory exists and refuses to overwrite without -Force.
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$ParameterName, [switch]$AllowExisting)
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    $parent = Split-Path -Path $full -Parent
    if ($parent -and -not (Test-Path -LiteralPath $parent -PathType Container)) {
        throw "The folder for -$ParameterName does not exist: $parent"
    }
    if ((Test-Path -LiteralPath $full -PathType Container)) {
        throw "-$ParameterName points to a folder, not a file: $full"
    }
    if (-not $AllowExisting -and (Test-Path -LiteralPath $full) -and -not $Force) {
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

function Get-MailboxList {
    $properties = @('DisplayName', 'Alias', 'UserPrincipalName', 'PrimarySmtpAddress', 'ExternalDirectoryObjectId', 'RecipientTypeDetails', 'ForwardingSmtpAddress', 'ForwardingAddress', 'DeliverToMailboxAndForward')
    if ($null -ne (Get-Command -Name 'Get-EXOMailbox' -ErrorAction SilentlyContinue)) {
        return @(Get-EXOMailbox -ResultSize Unlimited -Properties $properties -ErrorAction Stop)
    }
    return @(Get-Mailbox -ResultSize Unlimited -ErrorAction Stop)
}

function Get-MailboxKeyList {
    param([object]$Mailbox)
    return @(@('UserPrincipalName', 'PrimarySmtpAddress', 'Alias', 'DisplayName', 'ExternalDirectoryObjectId') |
        ForEach-Object { ([string](Get-SafeProperty -InputObject $Mailbox -Name $_ -Default '')).Trim() } |
        Where-Object { $_ })
}

function Test-IdentityMatch {
    param([object]$Mailbox, [string[]]$Values)
    $candidates = @(Get-MailboxKeyList -Mailbox $Mailbox)
    foreach ($value in $Values) {
        foreach ($candidate in $candidates) {
            if ($candidate -ieq $value.Trim()) { return $true }
        }
    }
    return $false
}

function Get-MailboxRuleIdentity {
    # Identity passed to Get-InboxRule / Get-SweepRule. Prefer the primary SMTP address, which is
    # always present, then the UPN, alias or external directory object ID.
    param([object]$Mailbox)
    foreach ($name in @('PrimarySmtpAddress', 'UserPrincipalName', 'Alias', 'ExternalDirectoryObjectId')) {
        $value = ([string](Get-SafeProperty -InputObject $Mailbox -Name $name -Default '')).Trim()
        if ($value) { return $value }
    }
    return ''
}

function Get-AcceptedDomainList {
    if ($null -eq (Get-Command -Name 'Get-AcceptedDomain' -ErrorAction SilentlyContinue)) { return @() }
    try {
        return @(Get-AcceptedDomain -ErrorAction Stop | ForEach-Object { ([string](Get-SafeProperty -InputObject $_ -Name 'DomainName' -Default '')).Trim().ToLowerInvariant() } | Where-Object { $_ })
    }
    catch {
        Write-Verbose "Get-AcceptedDomain failed: $($_.Exception.Message)"
        return @()
    }
}

function ConvertTo-RecipientText {
    # Inbox rule recipients are rendered as 'Display Name [SMTP:user@domain]'. Return a readable list.
    param([object]$Value)
    $items = @($Value | Where-Object { $null -ne $_ } | ForEach-Object {
            $text = ([string]$_).Trim()
            if ($text -match '\[SMTP:([^\]]+)\]') { $Matches[1] } else { $text -replace '^smtp:', '' }
        } | Where-Object { $_ })
    return ($items -join ', ')
}

function Get-ExternalFlag {
    # True if any SMTP target domain is not an accepted domain. Blank if it cannot be decided.
    param([AllowEmptyString()][string]$TargetText)
    if ([string]::IsNullOrWhiteSpace($TargetText)) { return $null }
    if (@($script:AcceptedDomains).Count -eq 0) { return $null }
    $decided = $false
    foreach ($part in ($TargetText -split ',')) {
        $address = $part.Trim()
        if ($address -notmatch '@([^@\s>]+)$') { continue }
        $domain = $Matches[1].ToLowerInvariant()
        $decided = $true
        if ($script:AcceptedDomains -notcontains $domain) { return $true }
    }
    if ($decided) { return $false }
    return $null
}

function ConvertTo-ForwardFinding {
    param(
        [object]$Mailbox,
        [Parameter(Mandatory)][AllowEmptyString()][string]$FindingType,
        [AllowEmptyString()][string]$RuleName = '',
        [AllowEmptyString()][string]$Target = '',
        [AllowEmptyString()][string]$Detail = '',
        [AllowNull()][object]$RuleEnabled = $null,
        [AllowNull()][object]$External = $null
    )
    return [pscustomobject][ordered]@{
        Mailbox            = [string](Get-SafeProperty -InputObject $Mailbox -Name 'DisplayName' -Default '')
        UPN                = [string](Get-SafeProperty -InputObject $Mailbox -Name 'UserPrincipalName' -Default '')
        PrimarySmtpAddress = [string](Get-SafeProperty -InputObject $Mailbox -Name 'PrimarySmtpAddress' -Default '')
        FindingType        = $FindingType
        RuleName           = $RuleName
        Target             = $Target
        Detail             = $Detail
        RuleEnabled        = $RuleEnabled
        External           = $External
    }
}

function Get-ShortErrorMessage {
    param([Parameter(Mandatory)][System.Management.Automation.ErrorRecord]$ErrorRecord)
    $message = ([string]$ErrorRecord.Exception.Message) -replace '\s+', ' '
    $message = $message.Trim()
    if ($message.Length -gt 300) { $message = $message.Substring(0, 300) + '...' }
    return $message
}

#endregion Helpers

$exitCode = 0
$findings = New-Object 'System.Collections.Generic.List[object]'

try {
    $null = $PassThru

    # Validate output paths before doing any work.
    $csvFull = $null
    $jsonFull = $null
    if ($PSBoundParameters.ContainsKey('CsvPath')) { $csvFull = Resolve-OutputPath -Path $CsvPath -ParameterName 'CsvPath' }
    if ($PSBoundParameters.ContainsKey('JsonPath')) { $jsonFull = Resolve-OutputPath -Path $JsonPath -ParameterName 'JsonPath' }
    if ($PSBoundParameters.ContainsKey('LogPath')) {
        $script:LogFullPath = Resolve-OutputPath -Path $LogPath -ParameterName 'LogPath'
        Write-OutputFile -Path $script:LogFullPath -Lines @()
    }

    Write-InfoMessage "Email forwarding check v$($script:ScriptVersion) - started"

    Connect-ExoSession

    $canCheckInboxRules = (-not $SkipInboxRules) -and ($null -ne (Get-Command -Name 'Get-InboxRule' -ErrorAction SilentlyContinue))
    $canCheckSweepRules = (-not $SkipSweepRules) -and ($null -ne (Get-Command -Name 'Get-SweepRule' -ErrorAction SilentlyContinue))
    if (-not $SkipInboxRules -and -not $canCheckInboxRules) { Write-Warning 'Get-InboxRule is not available - inbox rule checks are skipped.' }
    if (-not $SkipSweepRules -and -not $canCheckSweepRules) { Write-Warning 'Get-SweepRule is not available - sweep rule checks are skipped.' }

    Write-InfoMessage 'Getting mailboxes'
    try { $mailboxes = @(Get-MailboxList) }
    catch { throw "Could not read mailboxes from Exchange Online: $($_.Exception.Message)" }

    if ($PSBoundParameters.ContainsKey('Identity')) {
        $mailboxes = @($mailboxes | Where-Object { Test-IdentityMatch -Mailbox $_ -Values $Identity })
        if ($mailboxes.Count -eq 0) { Write-Warning "No mailbox matched -Identity: $($Identity -join ', ')" }
    }
    $mailboxCount = $mailboxes.Count
    Write-InfoMessage "Mailboxes to check: $mailboxCount"

    $script:AcceptedDomains = @(Get-AcceptedDomainList)

    $mailboxForwardKeepCopyCount = 0
    $mailboxForwardOnlyCount = 0
    $inboxForwardRuleCount = 0
    $inboxForwardAttachmentRuleCount = 0
    $inboxRedirectRuleCount = 0
    $inboxRuleErrorCount = 0
    $sweepRuleCount = 0
    $sweepRuleErrorCount = 0

    $index = 0
    foreach ($mailbox in $mailboxes) {
        $index++
        $displayName = [string](Get-SafeProperty -InputObject $mailbox -Name 'DisplayName' -Default '')
        $upn = [string](Get-SafeProperty -InputObject $mailbox -Name 'UserPrincipalName' -Default '')
        $smtp = [string](Get-SafeProperty -InputObject $mailbox -Name 'PrimarySmtpAddress' -Default '')
        $label = $displayName
        if ($upn) { $label = "$displayName [$upn]" } elseif ($smtp) { $label = "$displayName [$smtp]" }
        $percent = if ($mailboxCount -gt 0) { [int](($index / $mailboxCount) * 100) } else { 100 }
        Write-Progress -Activity 'Checking mailboxes for forwarding' -Status "$index of $mailboxCount - $label" -PercentComplete $percent
        if ($VerboseOutput) { Write-InfoMessage "Checking $label" }

        # Mailbox-level forwarding. ForwardingSmtpAddress (user-set) and ForwardingAddress (admin-set) can both be present.
        $forwardTargets = New-Object 'System.Collections.Generic.List[string]'
        $smtpForward = ([string](Get-SafeProperty -InputObject $mailbox -Name 'ForwardingSmtpAddress' -Default '')).Trim() -replace '^smtp:', ''
        $adminForward = ([string](Get-SafeProperty -InputObject $mailbox -Name 'ForwardingAddress' -Default '')).Trim()
        if ($smtpForward) { $forwardTargets.Add($smtpForward) }
        if ($adminForward) { $forwardTargets.Add($adminForward) }
        if ($forwardTargets.Count -gt 0) {
            $forwardTarget = $forwardTargets -join ', '
            $keepCopy = ConvertTo-NullableBool -Value (Get-SafeProperty -InputObject $mailbox -Name 'DeliverToMailboxAndForward')
            if ($keepCopy) {
                $mailboxForwardKeepCopyCount++
                $detail = 'Forwards and keeps a copy in the mailbox'
            }
            else {
                $mailboxForwardOnlyCount++
                $detail = 'Forwards without keeping a copy in the mailbox'
            }
            $external = Get-ExternalFlag -TargetText $smtpForward
            $findings.Add((ConvertTo-ForwardFinding -Mailbox $mailbox -FindingType 'Mailbox forwarding' -Target $forwardTarget -Detail $detail -External $external))
            Write-InfoMessage "    Mailbox forwarding set for $label - $detail - Forwarding address = $forwardTarget"
        }

        $ruleIdentity = Get-MailboxRuleIdentity -Mailbox $mailbox

        # Inbox rules set with Outlook or Outlook on the web.
        if ($canCheckInboxRules) {
            try {
                if (-not $ruleIdentity) { throw 'The mailbox has no primary SMTP address, user principal name, alias or object ID to read rules with.' }
                $rules = @(Get-InboxRule -Mailbox $ruleIdentity -ErrorAction Stop)
                foreach ($rule in $rules) {
                    if ($null -eq $rule) { continue }
                    $enabled = ConvertTo-NullableBool -Value (Get-SafeProperty -InputObject $rule -Name 'Enabled')
                    if (-not $enabled -and -not $IncludeDisabledRules) { continue }
                    $ruleName = [string](Get-SafeProperty -InputObject $rule -Name 'Name' -Default '')
                    $stateText = if ($enabled) { '' } else { ' (disabled)' }

                    $forwardTo = ConvertTo-RecipientText -Value (Get-SafeProperty -InputObject $rule -Name 'ForwardTo')
                    if ($forwardTo) {
                        $inboxForwardRuleCount++
                        $findings.Add((ConvertTo-ForwardFinding -Mailbox $mailbox -FindingType 'Inbox rule forward' -RuleName $ruleName -Target $forwardTo -Detail "Rule forwards a copy$stateText" -RuleEnabled $enabled -External (Get-ExternalFlag -TargetText $forwardTo)))
                        Write-InfoMessage "    Inbox rule '$ruleName' on $label - Forward to: $forwardTo$stateText"
                    }
                    $forwardAttachment = ConvertTo-RecipientText -Value (Get-SafeProperty -InputObject $rule -Name 'ForwardAsAttachmentTo')
                    if ($forwardAttachment) {
                        $inboxForwardAttachmentRuleCount++
                        $findings.Add((ConvertTo-ForwardFinding -Mailbox $mailbox -FindingType 'Inbox rule forward as attachment' -RuleName $ruleName -Target $forwardAttachment -Detail "Rule forwards the message as an attachment$stateText" -RuleEnabled $enabled -External (Get-ExternalFlag -TargetText $forwardAttachment)))
                        Write-InfoMessage "    Inbox rule '$ruleName' on $label - Forward as attachment to: $forwardAttachment$stateText"
                    }
                    $redirectTo = ConvertTo-RecipientText -Value (Get-SafeProperty -InputObject $rule -Name 'RedirectTo')
                    if ($redirectTo) {
                        $inboxRedirectRuleCount++
                        $findings.Add((ConvertTo-ForwardFinding -Mailbox $mailbox -FindingType 'Inbox rule redirect' -RuleName $ruleName -Target $redirectTo -Detail "Rule redirects the message$stateText" -RuleEnabled $enabled -External (Get-ExternalFlag -TargetText $redirectTo)))
                        Write-InfoMessage "    Inbox rule '$ruleName' on $label - Redirect to: $redirectTo$stateText"
                    }
                }
            }
            catch {
                $inboxRuleErrorCount++
                $message = Get-ShortErrorMessage -ErrorRecord $_
                $findings.Add((ConvertTo-ForwardFinding -Mailbox $mailbox -FindingType 'Inbox rule error' -Detail "Could not read inbox rules: $message"))
                Write-Warning "Could not read inbox rules for ${label}: $message"
            }
        }

        # Sweep rules set with Outlook on the web.
        if ($canCheckSweepRules) {
            try {
                if (-not $ruleIdentity) { throw 'The mailbox has no primary SMTP address, user principal name, alias or object ID to read rules with.' }
                $rules = @(Get-SweepRule -Mailbox $ruleIdentity -ErrorAction Stop)
                foreach ($rule in $rules) {
                    if ($null -eq $rule) { continue }
                    $enabled = ConvertTo-NullableBool -Value (Get-SafeProperty -InputObject $rule -Name 'Enabled')
                    if (-not $enabled -and -not $IncludeDisabledRules) { continue }
                    $ruleName = [string](Get-SafeProperty -InputObject $rule -Name 'Name' -Default '')
                    $source = [string](Get-SafeProperty -InputObject $rule -Name 'SourceFolder' -Default '')
                    $destination = [string](Get-SafeProperty -InputObject $rule -Name 'DestinationFolder' -Default '')
                    $stateText = if ($enabled) { 'Sweep rule enabled' } else { 'Sweep rule disabled' }
                    $sweepRuleCount++
                    $findings.Add((ConvertTo-ForwardFinding -Mailbox $mailbox -FindingType 'Sweep rule' -RuleName $ruleName -Target "$source -> $destination" -Detail $stateText -RuleEnabled $enabled))
                    Write-InfoMessage "    Sweep rule '$ruleName' for $label - $source -> $destination ($stateText)"
                }
            }
            catch {
                $sweepRuleErrorCount++
                $message = Get-ShortErrorMessage -ErrorRecord $_
                $findings.Add((ConvertTo-ForwardFinding -Mailbox $mailbox -FindingType 'Sweep rule error' -Detail "Could not read sweep rules: $message"))
                Write-Warning "Could not read sweep rules for ${label}: $message"
            }
        }
    }
    Write-Progress -Activity 'Checking mailboxes for forwarding' -Completed

    $rows = @($findings.ToArray())
    $errorTypes = @('Inbox rule error', 'Sweep rule error')
    $realFindings = @($rows | Where-Object { $errorTypes -notcontains $_.FindingType })

    Write-InfoMessage 'Summary'
    Write-InfoMessage "    Mailboxes checked = $mailboxCount"
    Write-InfoMessage "    Mailbox forwarding (forward and keep copy) = $mailboxForwardKeepCopyCount"
    Write-InfoMessage "    Mailbox forwarding (forward only, no copy) = $mailboxForwardOnlyCount"
    Write-InfoMessage "    Inbox rules with ForwardTo = $inboxForwardRuleCount"
    Write-InfoMessage "    Inbox rules with ForwardAsAttachmentTo = $inboxForwardAttachmentRuleCount"
    Write-InfoMessage "    Inbox rules with RedirectTo = $inboxRedirectRuleCount"
    Write-InfoMessage "    Inbox rule retrieval errors = $inboxRuleErrorCount"
    Write-InfoMessage "    Sweep rules = $sweepRuleCount"
    Write-InfoMessage "    Sweep rule retrieval errors = $sweepRuleErrorCount"
    Write-InfoMessage "    Total findings = $($realFindings.Count)"

    if ($csvFull) {
        $csv = @($rows | ConvertTo-Csv -NoTypeInformation)
        if ($rows.Count -eq 0) { $csv = @((ConvertTo-ForwardFinding -Mailbox $null -FindingType '' | ConvertTo-Csv -NoTypeInformation)[0]) }
        Write-OutputFile -Path $csvFull -Lines ([string[]]$csv)
        Write-InfoMessage "Findings exported to CSV: $csvFull"
    }
    if ($jsonFull) {
        $json = if ($rows.Count -eq 0) { '[]' } else { ConvertTo-Json -InputObject $rows -Depth 4 }
        Write-OutputFile -Path $jsonFull -Lines ([string[]]@($json -split '\r?\n'))
        Write-InfoMessage "Findings exported to JSON: $jsonFull"
    }

    foreach ($row in $rows) { Write-Output $row }

    if (($inboxRuleErrorCount + $sweepRuleErrorCount) -gt 0) { $exitCode = 1 }
    elseif ($FailOnFindings -and $realFindings.Count -gt 0) { $exitCode = 2 }

    Write-InfoMessage "Email forwarding check v$($script:ScriptVersion) - finished"
}
catch {
    Write-Error -Message $_.Exception.Message -ErrorAction Continue
    $exitCode = 1
}
finally {
    Disconnect-ScriptSession
}

if ($exitCode -ne 0) { exit $exitCode }
