<#
.SYNOPSIS
    Report the Exchange Online message trace for the last hours.

.DESCRIPTION
    Retrieves the Exchange Online message trace for the last number of hours (48 by default, 240 at
    most, which is the 10 day limit of one message trace query) and returns one object per traced
    message (one row per recipient) on the pipeline. The results can be filtered, sorted or exported
    with standard PowerShell commands. Progress and the summary (status breakdown, top 5 senders and
    top 5 recipients, as in earlier versions) are written to the information stream; hide them with
    -InformationAction SilentlyContinue.

    The script is read-only. It never changes a tenant setting or a message.

    Message trace cmdlets: the script uses Get-MessageTraceV2, the replacement for Get-MessageTrace.
    Get-MessageTrace started deprecating on 1 September 2025 and now returns an error in Exchange
    Online. Get-MessageTraceV2 does not support page numbers. When a page is full (5000 results), the
    next page is requested with the RecipientAddress and Received values of the last record as
    -StartingRecipientAddress and -EndDate. Duplicate rows are removed. If Get-MessageTraceV2 is not
    available (an older ExchangeOnlineManagement module), the script falls back to Get-MessageTrace
    with page numbers, unless -UseLegacyCmdlets is used to force it or -NoLegacyFallback is used to
    prevent it.

    The time window is sent in UTC. Message trace time stamps are in UTC.

    Use -ExportPath (or -CsvPath) to write a CSV file and -JsonPath to write a JSON file. No file is
    written by default, and an existing file is never overwritten unless -Force is used.

    Earlier versions opened the results in Out-GridView. v2.0 opens the grid view only with -GridView,
    and only when Out-GridView is available and the session is interactive, so unattended and
    headless runs never wait for a window.

    Sessions: an existing Exchange Online session is reused and left connected. The script connects
    (Connect-ExchangeOnline) only when no session exists, and disconnects only a session it opened
    itself, unless -KeepConnected is used.

.PARAMETER Hours
    Number of hours before now to include. Default: 48. Valid range: 1 to 240 (10 days).

.PARAMETER SenderAddress
    Return only messages sent by these sender addresses.

.PARAMETER RecipientAddress
    Return only messages sent to these recipient addresses.

.PARAMETER Status
    Return only messages with these delivery statuses, for example Delivered, Failed, Pending,
    Expanded, Quarantined, FilteredAsSpam or Resolved.

.PARAMETER ExportPath
    Write the results to this CSV file (UTF-8 with BOM). The parent directory must already exist.
    An existing file is not overwritten unless -Force is used. Alias: -CsvPath.

.PARAMETER CsvPath
    Alias of -ExportPath.

.PARAMETER JsonPath
    Write the results to this JSON file (UTF-8 with BOM). The parent directory must already exist.
    An existing file is not overwritten unless -Force is used.

.PARAMETER LogPath
    Write the progress and summary messages to this log file (UTF-8 with BOM, timestamped lines).
    An existing file is not overwritten unless -Force is used.

.PARAMETER Force
    Allow -ExportPath, -CsvPath, -JsonPath or -LogPath to overwrite an existing file.

.PARAMETER GridView
    Show the results in Out-GridView when it is available and the session is interactive. Skipped with
    a warning otherwise.

.PARAMETER NoGridView
    Accepted for compatibility. The grid view is not opened unless -GridView is used.

.PARAMETER UseLegacyCmdlets
    Use Get-MessageTrace instead of Get-MessageTraceV2.

.PARAMETER NoLegacyFallback
    Do not fall back to Get-MessageTrace when Get-MessageTraceV2 is not available.

.PARAMETER PassThru
    Accepted for compatibility. Results are always written to the pipeline.

.PARAMETER NoConnect
    Never sign in. Use only an existing Exchange Online session and stop with exit code 1 if there is none.

.PARAMETER KeepConnected
    Leave an Exchange Online session that this script opened connected when it finishes.

.EXAMPLE
    .\o365-msgtrace.ps1
    Returns the message trace for the last 48 hours.

.EXAMPLE
    .\o365-msgtrace.ps1 -Hours 24 -ExportPath .\trace.csv
    Returns the last 24 hours and writes the results to trace.csv.

.EXAMPLE
    .\o365-msgtrace.ps1 -RecipientAddress user@contoso.com -Status Failed -InformationAction SilentlyContinue
    Returns failed messages for one recipient.

.EXAMPLE
    .\o365-msgtrace.ps1 -NoConnect -JsonPath .\trace.json -LogPath .\trace.log
    Uses an existing Exchange Online session only and writes JSON and log files.

.OUTPUTS
    PSCustomObject with Received, ReceivedUtc, SenderAddress, RecipientAddress, Subject, Status, ToIP,
    FromIP, Size, MessageId and MessageTraceId.

.NOTES
    Author: CIAOPS
    Version: 2.0
    Requires: PowerShell 5.1 or PowerShell 7+, ExchangeOnlineManagement (a version with Get-MessageTraceV2 is recommended).
    Permissions: message trace read access, for example the Message Tracking role (Organization
    Management, Compliance Management, Records Management, View-Only Organization Management or
    View-Only Recipients role groups).

.LINK
    https://github.com/directorcia/Office365/wiki/Exchange-Online-Message-Trace

.LINK
    https://github.com/directorcia/Office365/blob/master/o365-msgtrace.ps1

.LINK
    https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-messagetracev2
#>

#Requires -Version 5.1
[CmdletBinding()]
param(
    [ValidateRange(1, 240)]
    [int]$Hours = 48,

    [ValidateNotNullOrEmpty()]
    [string[]]$SenderAddress,

    [ValidateNotNullOrEmpty()]
    [string[]]$RecipientAddress,

    [ValidateNotNullOrEmpty()]
    [string[]]$Status,

    [Alias('CsvPath')]
    [ValidateNotNullOrEmpty()]
    [string]$ExportPath,

    [ValidateNotNullOrEmpty()]
    [string]$JsonPath,

    [ValidateNotNullOrEmpty()]
    [string]$LogPath,

    [switch]$Force,

    [switch]$GridView,

    [switch]$NoGridView,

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
$script:MaxPages = 1000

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

function ConvertTo-MessageTraceResult {
    param([object]$Record)
    $received = ConvertTo-UtcDateTime -Value (Get-SafeProperty -InputObject $Record -Name 'Received')
    $size = Get-SafeProperty -InputObject $Record -Name 'Size'
    return [pscustomobject][ordered]@{
        Received         = if ($null -ne $received) { $received.ToLocalTime() } else { $null }
        ReceivedUtc      = $received
        SenderAddress    = [string](Get-SafeProperty -InputObject $Record -Name 'SenderAddress' -Default '')
        RecipientAddress = [string](Get-SafeProperty -InputObject $Record -Name 'RecipientAddress' -Default '')
        Subject          = [string](Get-SafeProperty -InputObject $Record -Name 'Subject' -Default '')
        Status           = [string](Get-SafeProperty -InputObject $Record -Name 'Status' -Default '')
        ToIP             = [string](Get-SafeProperty -InputObject $Record -Name 'ToIP' -Default '')
        FromIP           = [string](Get-SafeProperty -InputObject $Record -Name 'FromIP' -Default '')
        Size             = if ($null -ne $size) { [long]$size } else { $null }
        MessageId        = [string](Get-SafeProperty -InputObject $Record -Name 'MessageId' -Default '')
        MessageTraceId   = [string](Get-SafeProperty -InputObject $Record -Name 'MessageTraceId' -Default '')
    }
}

function Get-MessageTraceKey {
    param([Parameter(Mandatory)][object]$Record)
    $received = ConvertTo-UtcDateTime -Value (Get-SafeProperty -InputObject $Record -Name 'Received')
    $ticks = if ($null -ne $received) { $received.Ticks } else { 0 }
    return '{0}|{1}|{2}|{3}' -f [string](Get-SafeProperty -InputObject $Record -Name 'MessageTraceId' -Default ''), ([string](Get-SafeProperty -InputObject $Record -Name 'RecipientAddress' -Default '')).ToLowerInvariant(), $ticks, [string](Get-SafeProperty -InputObject $Record -Name 'Status' -Default '')
}

function Get-MessageTraceV2Record {
    param([Parameter(Mandatory)][datetime]$StartUtc, [Parameter(Mandatory)][datetime]$EndUtc, [hashtable]$Filter = @{})
    $results = New-Object 'System.Collections.Generic.List[object]'
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $cursorEnd = $EndUtc
    $startingRecipient = $null
    $page = 1
    while ($true) {
        Write-Verbose "Fetching message trace page $page (Get-MessageTraceV2)..."
        $params = @{
            StartDate   = $StartUtc
            EndDate     = $cursorEnd
            ResultSize  = $script:PageSize
            ErrorAction = 'Stop'
        }
        foreach ($key in $Filter.Keys) { $params[$key] = $Filter[$key] }
        if ($startingRecipient) { $params['StartingRecipientAddress'] = $startingRecipient }
        $batch = @(Get-MessageTraceV2 @params | Where-Object { $null -ne $_ })
        $added = 0
        foreach ($record in $batch) {
            if ($seen.Add((Get-MessageTraceKey -Record $record))) { $results.Add($record); $added++ }
        }
        if ($batch.Count -lt $script:PageSize) { break }
        if ($added -eq 0) {
            Write-Warning "Message trace paging stopped because page $page returned no new records."
            break
        }
        $last = $batch[$batch.Count - 1]
        $lastReceived = ConvertTo-UtcDateTime -Value (Get-SafeProperty -InputObject $last -Name 'Received')
        $lastRecipient = [string](Get-SafeProperty -InputObject $last -Name 'RecipientAddress' -Default '')
        if ($null -eq $lastReceived -or -not $lastRecipient) {
            Write-Warning 'Message trace paging stopped because the last record has no Received time or recipient address. Some records may be missing.'
            break
        }
        if ($startingRecipient -and $lastRecipient -ieq $startingRecipient -and $lastReceived -eq $cursorEnd) {
            Write-Warning 'Message trace paging stopped because the paging cursor did not move. Some records may be missing.'
            break
        }
        $startingRecipient = $lastRecipient
        $cursorEnd = $lastReceived
        $page++
        if ($page -gt $script:MaxPages) {
            Write-Warning "Message trace paging stopped after $($script:MaxPages) pages. Some records may be missing."
            break
        }
    }
    return , $results
}

function Get-MessageTraceLegacyRecord {
    param([Parameter(Mandatory)][datetime]$StartUtc, [Parameter(Mandatory)][datetime]$EndUtc, [hashtable]$Filter = @{})
    $results = New-Object 'System.Collections.Generic.List[object]'
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $page = 1
    while ($true) {
        Write-Verbose "Fetching message trace page $page (Get-MessageTrace)..."
        $params = @{
            StartDate   = $StartUtc
            EndDate     = $EndUtc
            Page        = $page
            PageSize    = $script:LegacyPageSize
            ErrorAction = 'Stop'
        }
        foreach ($key in $Filter.Keys) { $params[$key] = $Filter[$key] }
        $batch = @(Get-MessageTrace @params | Where-Object { $null -ne $_ })
        foreach ($record in $batch) {
            if ($seen.Add((Get-MessageTraceKey -Record $record))) { $results.Add($record) }
        }
        if ($batch.Count -lt $script:LegacyPageSize) { break }
        $page++
        if ($page -gt $script:MaxPages) {
            Write-Warning "Message trace paging stopped after $($script:MaxPages) pages. Some records may be missing."
            break
        }
    }
    return , $results
}

function Test-InteractiveSession {
    if (-not [Environment]::UserInteractive) { return $false }
    foreach ($arg in [Environment]::GetCommandLineArgs()) {
        if ($arg -match '^-(NonInteractive|NonI|NonInt)') { return $false }
    }
    try { if ([Console]::IsInputRedirected) { return $false } } catch { return $false }
    return $true
}

function Write-GroupSummary {
    param([Parameter(Mandatory)][string]$Title, [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Rows, [Parameter(Mandatory)][string]$Property, [int]$First = 0)
    Write-InfoMessage $Title
    $groups = @($Rows | Group-Object -Property $Property | Sort-Object -Property @{ Expression = 'Count'; Descending = $true }, @{ Expression = 'Name'; Descending = $false })
    if ($First -gt 0) { $groups = @($groups | Select-Object -First $First) }
    foreach ($group in $groups) {
        $name = if ($group.Name) { $group.Name } else { '(blank)' }
        Write-InfoMessage "  ${name}: $($group.Count)"
    }
}

#endregion Helpers

$exitCode = 0
try {
    $null = $PassThru
    $null = $NoGridView

    $csvParameterName = if ($PSBoundParameters.ContainsKey('ExportPath') -and -not $PSBoundParameters.ContainsKey('CsvPath')) { 'ExportPath' } else { 'CsvPath' }
    $csvFull = $null
    $jsonFull = $null
    if ($PSBoundParameters.ContainsKey('ExportPath')) { $csvFull = Resolve-OutputPath -Path $ExportPath -ParameterName $csvParameterName }
    if ($PSBoundParameters.ContainsKey('JsonPath')) { $jsonFull = Resolve-OutputPath -Path $JsonPath -ParameterName 'JsonPath' }
    if ($PSBoundParameters.ContainsKey('LogPath')) {
        $script:LogFullPath = Resolve-OutputPath -Path $LogPath -ParameterName 'LogPath'
        Write-OutputFile -Path $script:LogFullPath -Lines @()
    }

    Write-InfoMessage "Message trace v$($script:ScriptVersion) - started"

    Connect-ExoSession

    $hasV2 = $null -ne (Get-Command -Name 'Get-MessageTraceV2' -ErrorAction SilentlyContinue)
    $hasLegacy = $null -ne (Get-Command -Name 'Get-MessageTrace' -ErrorAction SilentlyContinue)
    $useLegacy = $false
    if ($UseLegacyCmdlets) {
        if (-not $hasLegacy) { throw 'Get-MessageTrace is not available in this session. Omit -UseLegacyCmdlets to use Get-MessageTraceV2.' }
        $useLegacy = $true
    }
    elseif (-not $hasV2) {
        if ($NoLegacyFallback -or -not $hasLegacy) {
            throw 'Get-MessageTraceV2 is not available. Update the ExchangeOnlineManagement module (Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force).'
        }
        Write-Warning 'Get-MessageTraceV2 is not available. Falling back to Get-MessageTrace, which is deprecated. Update the ExchangeOnlineManagement module.'
        $useLegacy = $true
    }

    $endUtc = [datetime]::UtcNow
    $startUtc = $endUtc.AddHours(-$Hours)
    $filter = @{}
    if ($PSBoundParameters.ContainsKey('SenderAddress')) { $filter['SenderAddress'] = $SenderAddress }
    if ($PSBoundParameters.ContainsKey('RecipientAddress')) { $filter['RecipientAddress'] = $RecipientAddress }
    if ($PSBoundParameters.ContainsKey('Status')) { $filter['Status'] = $Status }

    $cmdletName = if ($useLegacy) { 'Get-MessageTrace' } else { 'Get-MessageTraceV2' }
    Write-InfoMessage ("Retrieving message trace for last {0} hours ({1} to {2} UTC) with {3}..." -f $Hours, $startUtc.ToString('yyyy-MM-dd HH:mm'), $endUtc.ToString('yyyy-MM-dd HH:mm'), $cmdletName)

    try {
        if ($useLegacy) { $records = Get-MessageTraceLegacyRecord -StartUtc $startUtc -EndUtc $endUtc -Filter $filter }
        else { $records = Get-MessageTraceV2Record -StartUtc $startUtc -EndUtc $endUtc -Filter $filter }
    }
    catch {
        throw "Error retrieving message trace: $(Get-ShortErrorMessage -ErrorRecord $_)"
    }

    $rows = New-Object 'System.Collections.Generic.List[object]'
    foreach ($record in $records) { $rows.Add((ConvertTo-MessageTraceResult -Record $record)) }
    $rowArray = @($rows.ToArray() | Sort-Object -Property ReceivedUtc -Descending)
    $count = $rowArray.Count
    Write-InfoMessage "Retrieved $count message(s)"

    if ($count -eq 0) {
        Write-InfoMessage 'No messages found in the specified time range'
    }
    else {
        Write-GroupSummary -Title 'Status breakdown:' -Rows $rowArray -Property 'Status'
        Write-InfoMessage ''
        Write-GroupSummary -Title 'Top senders:' -Rows $rowArray -Property 'SenderAddress' -First 5
        Write-InfoMessage ''
        Write-GroupSummary -Title 'Top recipients:' -Rows $rowArray -Property 'RecipientAddress' -First 5
    }

    if ($csvFull) {
        $csvLines = @($rowArray | ConvertTo-Csv -NoTypeInformation)
        if ($count -eq 0) { $csvLines = @((ConvertTo-MessageTraceResult -Record $null | ConvertTo-Csv -NoTypeInformation)[0]) }
        Write-OutputFile -Path $csvFull -Lines ([string[]]$csvLines)
        Write-InfoMessage "Results exported to: $csvFull"
    }
    if ($jsonFull) {
        $json = if ($count -eq 0) { '[]' } else { ConvertTo-Json -InputObject $rowArray -Depth 4 }
        Write-OutputFile -Path $jsonFull -Lines ([string[]]@($json -split '\r?\n'))
        Write-InfoMessage "Results exported to JSON: $jsonFull"
    }

    foreach ($row in $rowArray) { Write-Output $row }

    if ($GridView -and $count -gt 0) {
        if ($null -eq (Get-Command -Name 'Out-GridView' -ErrorAction SilentlyContinue)) {
            Write-Warning 'Out-GridView is not available in this session. The grid view was not opened.'
        }
        elseif (-not (Test-InteractiveSession)) {
            Write-Warning 'The session is not interactive. The grid view was not opened.'
        }
        else {
            $rowArray | Out-GridView -Title "Message Trace - Last $Hours hours ($count messages)"
        }
    }

    Write-InfoMessage "Message trace v$($script:ScriptVersion) - finished"
}
catch {
    Write-Error -Message $_.Exception.Message -ErrorAction Continue
    $exitCode = 1
}
finally {
    Disconnect-ScriptSession
}

if ($exitCode -ne 0) { exit $exitCode }
