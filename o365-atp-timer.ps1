<#
.SYNOPSIS
    Report how long messages scanned by Microsoft Defender for Office 365 (formerly ATP) Safe Attachments took to be processed.

.DESCRIPTION
    Reads the Exchange Online message trace for a recipient over the last hours (1 by default, as in
    earlier versions) and finds the messages that were scanned by Safe Attachments. For each of those
    messages it reads the message trace details and measures the time from the first to the last
    trace event, which is the time from when the message reached Exchange Online Protection until it
    was delivered. One object per scanned message is returned on the pipeline, so results can be
    filtered, sorted or exported with standard PowerShell commands. Progress and the summary are
    written to the information stream; hide them with -InformationAction SilentlyContinue.

    The script is read-only. It never changes a tenant setting or a message.

    Test procedure (unchanged): the recipient must have a Defender for Office 365 licence and a Safe
    Attachments policy. Send two emails to the recipient, the first without an attachment and the
    second with an attachment, wait until both are delivered, then run the script. Messages without an
    attachment are not scanned and are not returned unless -IncludeAllMessages is used, which returns
    every message to the recipient with its processing time so the two can be compared.

    Safe Attachments detection: earlier versions looked for a trace detail event named
    'Advanced Threat Protection'. Current message trace details record Safe Attachments scanning as a
    'Defer' event whose detail contains '[ATP]' (for example 'Reason: [ATP][Scan in progress] Message
    waiting for detonation result'). Both are detected, and the matching event is recorded in
    AtpEvent.

    Message trace cmdlets: the script uses Get-MessageTraceV2 and Get-MessageTraceDetailV2, which
    replace Get-MessageTrace and Get-MessageTraceDetail. The older cmdlets started deprecating on
    1 September 2025 and now return an error in Exchange Online. If the V2 cmdlets are not available
    (an older ExchangeOnlineManagement module), the script falls back to the older cmdlets.
    -UseLegacyCmdlets forces the older cmdlets and -NoLegacyFallback prevents the fallback.

    The recipient address is given with -RecipientAddress. If it is omitted and the session is
    interactive, the script asks for it, as earlier versions did. In a non-interactive or headless
    session it stops with exit code 1 instead of waiting for input.

    Use -CsvPath to write a CSV file and -JsonPath to write a JSON file. No file is written by default,
    and an existing file is never overwritten unless -Force is used.

    Sessions: an existing Exchange Online session is reused and left connected. The script connects
    (Connect-ExchangeOnline) only when no session exists, and disconnects only a session it opened
    itself, unless -KeepConnected is used.

.PARAMETER RecipientAddress
    Recipient email address to check. If omitted, the script asks for it in an interactive session.

.PARAMETER Hours
    Number of hours before now to include. Default: 1 (same as earlier versions). Valid range: 1 to 240.

.PARAMETER IncludeAllMessages
    Return every message sent to the recipient in the time window, not only messages scanned by Safe
    Attachments. AtpScanned shows which messages were scanned.

.PARAMETER CsvPath
    Write the results to this CSV file (UTF-8 with BOM). The parent directory must already exist.
    An existing file is not overwritten unless -Force is used.

.PARAMETER JsonPath
    Write the results to this JSON file (UTF-8 with BOM). The parent directory must already exist.
    An existing file is not overwritten unless -Force is used.

.PARAMETER LogPath
    Write the progress and summary messages to this log file (UTF-8 with BOM, timestamped lines).
    An existing file is not overwritten unless -Force is used.

.PARAMETER Force
    Allow -CsvPath, -JsonPath or -LogPath to overwrite an existing file.

.PARAMETER UseLegacyCmdlets
    Use Get-MessageTrace and Get-MessageTraceDetail instead of the V2 cmdlets.

.PARAMETER NoLegacyFallback
    Do not fall back to the older cmdlets when the V2 cmdlets are not available.

.PARAMETER PassThru
    Accepted for compatibility. Results are always written to the pipeline.

.PARAMETER NoConnect
    Never sign in. Use only an existing Exchange Online session and stop with exit code 1 if there is none.

.PARAMETER KeepConnected
    Leave an Exchange Online session that this script opened connected when it finishes.

.EXAMPLE
    .\o365-atp-timer.ps1 -RecipientAddress user@contoso.com
    Reports the processing time of messages scanned by Safe Attachments for the recipient in the last hour.

.EXAMPLE
    .\o365-atp-timer.ps1 -RecipientAddress user@contoso.com -Hours 4 -IncludeAllMessages
    Reports every message to the recipient in the last 4 hours, so scanned and unscanned messages can be compared.

.EXAMPLE
    .\o365-atp-timer.ps1 -RecipientAddress user@contoso.com -CsvPath .\atp.csv -InformationAction SilentlyContinue
    Writes the results to atp.csv and returns them on the pipeline.

.OUTPUTS
    PSCustomObject with RecipientAddress, MessageTraceId, SenderAddress, Subject, Status, ReceivedUtc,
    AtpScanned, AtpEvent, FirstEventUtc, LastEventUtc, EventCount, TotalMinutes, TotalSeconds and
    DetailLookupError.

.NOTES
    Author: CIAOPS
    Version: 2.0
    Requires: PowerShell 5.1 or PowerShell 7+, ExchangeOnlineManagement (a version with Get-MessageTraceV2 is recommended).
    Permissions: message trace read access, for example the Message Tracking role (Organization
    Management, Compliance Management, Records Management, View-Only Organization Management or
    View-Only Recipients role groups).

.LINK
    https://github.com/directorcia/Office365/wiki/ATP-Safe-Attachments-Processing-Time

.LINK
    https://github.com/directorcia/Office365/blob/master/o365-atp-timer.ps1

.LINK
    https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-messagetracedetailv2
#>

#Requires -Version 5.1
[CmdletBinding()]
param(
    [ValidateNotNullOrEmpty()]
    [string]$RecipientAddress,

    [ValidateRange(1, 240)]
    [int]$Hours = 1,

    [switch]$IncludeAllMessages,

    [ValidateNotNullOrEmpty()]
    [string]$CsvPath,

    [ValidateNotNullOrEmpty()]
    [string]$JsonPath,

    [ValidateNotNullOrEmpty()]
    [string]$LogPath,

    [switch]$Force,

    [switch]$UseLegacyCmdlets,

    [switch]$NoLegacyFallback,

    [switch]$PassThru,

    [switch]$NoConnect,

    [switch]$KeepConnected
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:ScriptVersion = '2.0'
$script:ExoConnectedByScript = $false
$script:LogFullPath = $null
$script:PageSize = 5000
$script:LegacyPageSize = 1000
$script:MaxPages = 200
$script:UseLegacy = $false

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
    Import-RequiredModule -Name 'ExchangeOnlineManagement' -ProbeCommand 'Connect-ExchangeOnline'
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

function Get-ShortErrorMessage {
    param([Parameter(Mandatory)][System.Management.Automation.ErrorRecord]$ErrorRecord)
    $message = (([string]$ErrorRecord.Exception.Message) -replace '\s+', ' ').Trim()
    if ($message.Length -gt 300) { $message = $message.Substring(0, 300) + '...' }
    return $message
}

function Test-InteractiveSession {
    if (-not [Environment]::UserInteractive) { return $false }
    foreach ($arg in [Environment]::GetCommandLineArgs()) {
        if ($arg -match '^-(NonInteractive|NonI|NonInt)') { return $false }
    }
    try { if ([Console]::IsInputRedirected) { return $false } } catch { return $false }
    return $true
}

function ConvertTo-UtcDateTime {
    # Message trace time stamps are UTC. Values without a kind are treated as UTC.
    param([object]$Value)
    if ($null -eq $Value) { return $null }
    $date = $null
    if ($Value -is [datetime]) { $date = $Value }
    elseif ($Value -is [datetimeoffset]) { return ([datetimeoffset]$Value).UtcDateTime }
    else {
        $parsed = [datetime]::MinValue
        if (-not [datetime]::TryParse([string]$Value, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind, [ref]$parsed)) { return $null }
        $date = $parsed
    }
    switch ($date.Kind) {
        ([System.DateTimeKind]::Utc) { return $date }
        ([System.DateTimeKind]::Local) { return $date.ToUniversalTime() }
        default { return [datetime]::SpecifyKind($date, [System.DateTimeKind]::Utc) }
    }
}

function Get-RecipientTraceRecord {
    # All message trace rows for the recipient in the window, following V2 cursor paging or legacy pages.
    param([Parameter(Mandatory)][string]$Recipient, [Parameter(Mandatory)][datetime]$StartUtc, [Parameter(Mandatory)][datetime]$EndUtc)
    $results = New-Object 'System.Collections.Generic.List[object]'
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $cursorEnd = $EndUtc
    $startingRecipient = $null
    $page = 1
    while ($true) {
        if ($script:UseLegacy) {
            $batch = @(Get-MessageTrace -RecipientAddress $Recipient -StartDate $StartUtc -EndDate $EndUtc -Page $page -PageSize $script:LegacyPageSize -ErrorAction Stop | Where-Object { $null -ne $_ })
            $fullPage = $batch.Count -ge $script:LegacyPageSize
        }
        else {
            $params = @{ RecipientAddress = $Recipient; StartDate = $StartUtc; EndDate = $cursorEnd; ResultSize = $script:PageSize; ErrorAction = 'Stop' }
            if ($startingRecipient) { $params['StartingRecipientAddress'] = $startingRecipient }
            $batch = @(Get-MessageTraceV2 @params | Where-Object { $null -ne $_ })
            $fullPage = $batch.Count -ge $script:PageSize
        }
        $added = 0
        foreach ($record in $batch) {
            $key = '{0}|{1}|{2}' -f [string](Get-SafeProperty -InputObject $record -Name 'MessageTraceId' -Default ''), ([string](Get-SafeProperty -InputObject $record -Name 'RecipientAddress' -Default '')).ToLowerInvariant(), [string](Get-SafeProperty -InputObject $record -Name 'Received' -Default '')
            if ($seen.Add($key)) { $results.Add($record); $added++ }
        }
        if (-not $fullPage) { break }
        if ($added -eq 0) { Write-Warning "Message trace paging stopped because page $page returned no new records."; break }
        if (-not $script:UseLegacy) {
            $last = $batch[$batch.Count - 1]
            $lastReceived = ConvertTo-UtcDateTime -Value (Get-SafeProperty -InputObject $last -Name 'Received')
            $lastRecipient = [string](Get-SafeProperty -InputObject $last -Name 'RecipientAddress' -Default '')
            if ($null -eq $lastReceived -or -not $lastRecipient) { Write-Warning 'Message trace paging stopped because the last record has no Received time or recipient address.'; break }
            if ($startingRecipient -and $lastRecipient -ieq $startingRecipient -and $lastReceived -eq $cursorEnd) { Write-Warning 'Message trace paging stopped because the paging cursor did not move.'; break }
            $startingRecipient = $lastRecipient
            $cursorEnd = $lastReceived
        }
        $page++
        if ($page -gt $script:MaxPages) { Write-Warning "Message trace paging stopped after $($script:MaxPages) pages."; break }
    }
    return , $results
}

function Get-TraceDetailRecord {
    param([Parameter(Mandatory)][string]$MessageTraceId, [Parameter(Mandatory)][string]$Recipient)
    if ($script:UseLegacy) {
        return @(Get-MessageTraceDetail -MessageTraceId $MessageTraceId -RecipientAddress $Recipient -ErrorAction Stop | Where-Object { $null -ne $_ })
    }
    return @(Get-MessageTraceDetailV2 -MessageTraceId $MessageTraceId -RecipientAddress $Recipient -ErrorAction Stop | Where-Object { $null -ne $_ })
}

function Get-AtpScanEvent {
    # Returns the first trace detail event that shows Safe Attachments (ATP) scanning, or $null.
    param([Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Detail)
    foreach ($traceEvent in $Detail) {
        $name = [string](Get-SafeProperty -InputObject $traceEvent -Name 'Event' -Default '')
        $action = [string](Get-SafeProperty -InputObject $traceEvent -Name 'Action' -Default '')
        $text = [string](Get-SafeProperty -InputObject $traceEvent -Name 'Detail' -Default '')
        if ($name -ieq 'Advanced Threat Protection') { return $traceEvent }
        if ($text -match '\[ATP\]' -or $text -match '(?i)safe attachments' -or $action -match '(?i)safe attachments') { return $traceEvent }
    }
    return $null
}

function ConvertTo-AtpTimerResult {
    param(
        [string]$Recipient,
        [string]$MessageTraceId,
        [object]$Trace,
        [bool]$AtpScanned,
        [string]$AtpEvent,
        [object[]]$Detail = @(),
        [string]$DetailLookupError = ''
    )
    $sorted = @($Detail | Where-Object { $null -ne (ConvertTo-UtcDateTime -Value (Get-SafeProperty -InputObject $_ -Name 'Date')) } |
        Sort-Object -Property @{ Expression = { ConvertTo-UtcDateTime -Value (Get-SafeProperty -InputObject $_ -Name 'Date') } })
    $first = $null
    $last = $null
    $minutes = $null
    $seconds = $null
    if ($sorted.Count -gt 0) {
        $first = ConvertTo-UtcDateTime -Value (Get-SafeProperty -InputObject $sorted[0] -Name 'Date')
        $last = ConvertTo-UtcDateTime -Value (Get-SafeProperty -InputObject $sorted[$sorted.Count - 1] -Name 'Date')
        $span = $last - $first
        $minutes = [math]::Round($span.TotalMinutes, 3)
        $seconds = [math]::Round($span.TotalSeconds, 2)
    }
    return [pscustomobject][ordered]@{
        RecipientAddress  = $Recipient
        MessageTraceId    = $MessageTraceId
        SenderAddress     = [string](Get-SafeProperty -InputObject $Trace -Name 'SenderAddress' -Default '')
        Subject           = [string](Get-SafeProperty -InputObject $Trace -Name 'Subject' -Default '')
        Status            = [string](Get-SafeProperty -InputObject $Trace -Name 'Status' -Default '')
        ReceivedUtc       = ConvertTo-UtcDateTime -Value (Get-SafeProperty -InputObject $Trace -Name 'Received')
        AtpScanned        = $AtpScanned
        AtpEvent          = $AtpEvent
        FirstEventUtc     = $first
        LastEventUtc      = $last
        EventCount        = $sorted.Count
        TotalMinutes      = $minutes
        TotalSeconds      = $seconds
        DetailLookupError = $DetailLookupError
    }
}

#endregion Helpers

$exitCode = 0
try {
    $null = $PassThru

    $csvFull = $null
    $jsonFull = $null
    if ($PSBoundParameters.ContainsKey('CsvPath')) { $csvFull = Resolve-OutputPath -Path $CsvPath -ParameterName 'CsvPath' }
    if ($PSBoundParameters.ContainsKey('JsonPath')) { $jsonFull = Resolve-OutputPath -Path $JsonPath -ParameterName 'JsonPath' }
    if ($PSBoundParameters.ContainsKey('LogPath')) {
        $script:LogFullPath = Resolve-OutputPath -Path $LogPath -ParameterName 'LogPath'
        Write-OutputFile -Path $script:LogFullPath -Lines @()
    }

    Write-InfoMessage "ATP Safe Attachments timer v$($script:ScriptVersion) - started"

    $recipient = if ($PSBoundParameters.ContainsKey('RecipientAddress')) { $RecipientAddress.Trim() } else { '' }
    if (-not $recipient) {
        if (-not (Test-InteractiveSession)) {
            throw 'No recipient address was given. Use -RecipientAddress <email address>. The session is not interactive, so the script does not prompt for it.'
        }
        $recipient = ([string](Read-Host -Prompt 'Input recipient email address')).Trim()
        if (-not $recipient) { throw 'No recipient address was entered.' }
    }
    if ($recipient -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') {
        throw "The recipient address is not a valid email address: $recipient"
    }

    Connect-ExoSession

    $hasV2 = ($null -ne (Get-Command -Name 'Get-MessageTraceV2' -ErrorAction SilentlyContinue)) -and ($null -ne (Get-Command -Name 'Get-MessageTraceDetailV2' -ErrorAction SilentlyContinue))
    $hasLegacy = ($null -ne (Get-Command -Name 'Get-MessageTrace' -ErrorAction SilentlyContinue)) -and ($null -ne (Get-Command -Name 'Get-MessageTraceDetail' -ErrorAction SilentlyContinue))
    if ($UseLegacyCmdlets) {
        if (-not $hasLegacy) { throw 'Get-MessageTrace and Get-MessageTraceDetail are not available in this session. Omit -UseLegacyCmdlets to use the V2 cmdlets.' }
        $script:UseLegacy = $true
    }
    elseif (-not $hasV2) {
        if ($NoLegacyFallback -or -not $hasLegacy) {
            throw 'Get-MessageTraceV2 and Get-MessageTraceDetailV2 are not available. Update the ExchangeOnlineManagement module (Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force).'
        }
        Write-Warning 'Get-MessageTraceV2 or Get-MessageTraceDetailV2 is not available. Falling back to Get-MessageTrace and Get-MessageTraceDetail, which are deprecated. Update the ExchangeOnlineManagement module.'
        $script:UseLegacy = $true
    }

    $endUtc = [datetime]::UtcNow
    $startUtc = $endUtc.AddHours(-$Hours)
    $cmdletName = if ($script:UseLegacy) { 'Get-MessageTrace' } else { 'Get-MessageTraceV2' }
    Write-InfoMessage ("Retrieving message trace for {0} for the last {1} hour(s) ({2} to {3} UTC) with {4}..." -f $recipient, $Hours, $startUtc.ToString('yyyy-MM-dd HH:mm'), $endUtc.ToString('yyyy-MM-dd HH:mm'), $cmdletName)

    try {
        $traces = Get-RecipientTraceRecord -Recipient $recipient -StartUtc $startUtc -EndUtc $endUtc
    }
    catch {
        throw "Error retrieving message trace: $(Get-ShortErrorMessage -ErrorRecord $_)"
    }
    $traceArray = @($traces.ToArray())
    Write-InfoMessage "Messages found for ${recipient}: $($traceArray.Count)"

    $results = New-Object 'System.Collections.Generic.List[object]'
    $detailErrorCount = 0
    $scannedCount = 0
    $seenTrace = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($trace in $traceArray) {
        $traceId = [string](Get-SafeProperty -InputObject $trace -Name 'MessageTraceId' -Default '')
        $traceRecipient = [string](Get-SafeProperty -InputObject $trace -Name 'RecipientAddress' -Default $recipient)
        if (-not $traceRecipient) { $traceRecipient = $recipient }
        if (-not $traceId) { continue }
        if (-not $seenTrace.Add("$traceId|$traceRecipient")) { continue }

        $detail = @()
        $detailError = ''
        try { $detail = @(Get-TraceDetailRecord -MessageTraceId $traceId -Recipient $traceRecipient) }
        catch {
            $detailError = Get-ShortErrorMessage -ErrorRecord $_
            $detailErrorCount++
            Write-Warning "Could not read message trace details for $traceId [$traceRecipient]: $detailError"
        }

        $atpEvent = $null
        if (-not $detailError) { $atpEvent = Get-AtpScanEvent -Detail $detail }
        $scanned = $null -ne $atpEvent
        if ($scanned) { $scannedCount++ }
        if (-not $scanned -and -not $IncludeAllMessages -and -not $detailError) { continue }
        if ($detailError -and -not $IncludeAllMessages) {
            # Keep a row so the failed lookup is visible in the output.
            $results.Add((ConvertTo-AtpTimerResult -Recipient $traceRecipient -MessageTraceId $traceId -Trace $trace -AtpScanned $false -AtpEvent '' -DetailLookupError $detailError))
            continue
        }

        $atpText = ''
        if ($scanned) {
            $atpText = ('{0}: {1}' -f [string](Get-SafeProperty -InputObject $atpEvent -Name 'Event' -Default ''), [string](Get-SafeProperty -InputObject $atpEvent -Name 'Detail' -Default '')).Trim(' ', ':')
        }
        $results.Add((ConvertTo-AtpTimerResult -Recipient $traceRecipient -MessageTraceId $traceId -Trace $trace -AtpScanned $scanned -AtpEvent $atpText -Detail $detail -DetailLookupError $detailError))
    }

    $rows = @($results.ToArray() | Sort-Object -Property ReceivedUtc -Descending)
    Write-InfoMessage "Messages scanned by Safe Attachments (ATP): $scannedCount"
    foreach ($row in $rows) {
        if ($null -ne $row.TotalSeconds) {
            Write-InfoMessage ("  {0} | {1} | scanned={2} | {3} seconds ({4} minutes) | {5}" -f $row.ReceivedUtc.ToString('yyyy-MM-dd HH:mm:ss'), $row.MessageTraceId, $row.AtpScanned, $row.TotalSeconds.ToString('0.00', [System.Globalization.CultureInfo]::InvariantCulture), $row.TotalMinutes.ToString('0.000', [System.Globalization.CultureInfo]::InvariantCulture), $row.Subject)
        }
    }
    $scannedRows = @($rows | Where-Object { $_.AtpScanned -and $null -ne $_.TotalSeconds })
    if ($scannedRows.Count -gt 0) {
        $stats = $scannedRows | Measure-Object -Property TotalSeconds -Average -Minimum -Maximum
        Write-InfoMessage ("Total time for ATP scanning (first to last trace event): {0} message(s), average {1} seconds, minimum {2} seconds, maximum {3} seconds" -f $scannedRows.Count, ([math]::Round($stats.Average, 2)).ToString('0.00', [System.Globalization.CultureInfo]::InvariantCulture), ([math]::Round($stats.Minimum, 2)).ToString('0.00', [System.Globalization.CultureInfo]::InvariantCulture), ([math]::Round($stats.Maximum, 2)).ToString('0.00', [System.Globalization.CultureInfo]::InvariantCulture))
    }
    elseif ($traceArray.Count -eq 0) {
        Write-InfoMessage "No messages were found for $recipient in the last $Hours hour(s). Increase -Hours if the test messages are older."
    }
    else {
        Write-InfoMessage 'No messages scanned by Safe Attachments (ATP) were found. Check that the message with the attachment was delivered and that a Safe Attachments policy applies to the recipient.'
    }
    if ($detailErrorCount -gt 0) { Write-InfoMessage "Message trace details could not be read for $detailErrorCount message(s)" }

    if ($csvFull) {
        $csvLines = @($rows | ConvertTo-Csv -NoTypeInformation)
        if ($rows.Count -eq 0) { $csvLines = @((ConvertTo-AtpTimerResult -Recipient '' -MessageTraceId '' -Trace $null -AtpScanned $false -AtpEvent '' | ConvertTo-Csv -NoTypeInformation)[0]) }
        Write-OutputFile -Path $csvFull -Lines ([string[]]$csvLines)
        Write-InfoMessage "Results exported to CSV: $csvFull"
    }
    if ($jsonFull) {
        $json = if ($rows.Count -eq 0) { '[]' } else { ConvertTo-Json -InputObject $rows -Depth 4 }
        Write-OutputFile -Path $jsonFull -Lines ([string[]]@($json -split '\r?\n'))
        Write-InfoMessage "Results exported to JSON: $jsonFull"
    }

    foreach ($row in $rows) { Write-Output $row }

    if ($detailErrorCount -gt 0) { $exitCode = 1 }

    Write-InfoMessage "ATP Safe Attachments timer v$($script:ScriptVersion) - finished"
}
catch {
    Write-Error -Message $_.Exception.Message -ErrorAction Continue
    $exitCode = 1
}
finally {
    Disconnect-ScriptSession
}

if ($exitCode -ne 0) { exit $exitCode }
