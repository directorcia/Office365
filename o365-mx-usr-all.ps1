<#
.SYNOPSIS
    Display a best practice audit matrix for all Exchange Online mailboxes.

.DESCRIPTION
    Reads all Exchange Online mailboxes (read-only) and shows one line per mailbox with a
    single character per check, followed by the mailbox display name. A green dot (.) means
    the setting matches the CIAOPS best practice baseline, a red X means it does not, and a
    yellow question mark (?) means the value could not be determined.

    Checks:
      a = Mailbox type: S = Shared, R = Resource, U = User
      b = Enabled
      c = Inactive
      d = Remote PowerShell Enabled
      e = Retain Deleted Items for at least 30 days
      f = Deliver to Mailbox and Forward
      g = Litigation Hold Enabled
      h = Archive Mailbox Status
      i = Auto-expanding Archive Enabled
      j = Hidden From Address Lists Enabled
      k = POP Enabled
      l = IMAP Enabled
      m = EWS Enabled
      n = EWS Allow Outlook
      o = EWS Allow Mac Outlook
      p = Mailbox Audit Enabled

    The best practice baseline is downloaded from the CIAOPS baseline service, or read from a
    local JSON file supplied with -BaselinePath.

    The script uses an existing Exchange Online session (for example one created with
    o365-connect-exo.ps1 or a certificate connection script). It never connects, disconnects
    or changes anything in the tenant; it only calls Get-* cmdlets. Exchange Online V3
    (REST) cmdlets are used when available (Get-EXOMailbox, Get-EXOCasMailbox) with the
    legacy Get-Mailbox / Get-CASMailbox cmdlets as a fallback. Get-User is used for the
    Remote PowerShell setting.

    Output modes:
      - Console: Colored matrix (default)
      - Plain: Matrix without colors
      - Object: Returns the result object to the pipeline
      - Json: Writes a JSON file
      - Csv: Writes a CSV file with one row per mailbox
      - Html: Writes an HTML report (all dynamic values are HTML-encoded)

.PARAMETER ExcludeSettings
    Letters (a-p) of checks to skip, for example 'dhl' or 'd','h','l'. Can be passed
    positionally: .\o365-mx-usr-all.ps1 dhl

.PARAMETER Select
    Select individual mailboxes from a grid view (Out-GridView, Windows desktop only).

.PARAMETER Prompt
    Pause after each mailbox until ENTER is pressed.

.PARAMETER OutputMode
    One of: Console (default), Plain, Object, Json, Csv, Html.

.PARAMETER OutputPath
    Destination file for Json, Csv and Html output. A directory is accepted; a timestamped
    file name is created inside it. Defaults to a file in the current directory. Missing
    parent folders are created.

.PARAMETER PassThru
    Also emit the result object to the pipeline when a console or file output mode is used.

.PARAMETER BaselinePath
    Path to a local best practice baseline JSON file instead of downloading it.

.PARAMETER BaselineUrl
    URL of the best practice baseline JSON. Defaults to the CIAOPS baseline service.

.PARAMETER TimeoutSeconds
    Timeout in seconds for the baseline download. Default 30.

.PARAMETER IncludeDiscoveryMailboxes
    Include discovery search mailboxes, which are skipped by default.

.PARAMETER FailOnDeviation
    Exit with code 3 when one or more checks fail (useful for scheduled checks).

.EXAMPLE
    .\o365-mx-usr-all.ps1
    Shows the colored matrix for all mailboxes.

.EXAMPLE
    .\o365-mx-usr-all.ps1 dhl -select
    Skips checks d, h and l and lets you choose the mailboxes to display.

.EXAMPLE
    .\o365-mx-usr-all.ps1 -Verbose
    Shows progress messages and the meaning of each check letter.

.EXAMPLE
    .\o365-mx-usr-all.ps1 -OutputMode Html -OutputPath C:\Reports -PassThru

.EXAMPLE
    .\o365-mx-usr-all.ps1 -OutputMode Csv -OutputPath .\mailbox-audit.csv -BaselinePath .\exchange-users.json

.EXAMPLE
    .\o365-mx-usr-all.ps1 -OutputMode Object | Select-Object -ExpandProperty Mailboxes

.NOTES
    Requires: PowerShell 5.1+ or PowerShell 7+, ExchangeOnlineManagement module, an existing
    Exchange Online connection. The script is read-only.
    Version: 2.0

.LINK
    https://github.com/directorcia/Office365/wiki/Exchange-User-Best-Practices-Check

.LINK
    https://blog.ciaops.com/2021/06/09/exchange-user-best-practices-script/

.LINK
    https://github.com/directorcia/Office365/blob/master/o365-mx-usr-all.ps1
#>

#Requires -Version 5.1
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Interactive console audit tool; coloured host output is the intended user interface.')]
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string[]]$ExcludeSettings = @(),
    [switch]$Select,
    [switch]$Prompt,
    [ValidateSet('Console', 'Plain', 'Object', 'Json', 'Csv', 'Html')]
    [string]$OutputMode = 'Console',
    [string]$OutputPath,
    [switch]$PassThru,
    [string]$BaselinePath,
    [string]$BaselineUrl = 'https://ciaopsgraph.azurewebsites.net/api/f9833ef6b5db63746a2322e085c39eff?id=7e92468d6e6de5183db5fde815adb06f',
    [ValidateRange(1, 600)]
    [int]$TimeoutSeconds = 30,
    [switch]$IncludeDiscoveryMailboxes,
    [switch]$FailOnDeviation
)

Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'

$script:ScriptVersion = '2.0'
$script:TranscriptStarted = $false
$script:ColorSystem = 'Cyan'
$script:ColorGood = 'Green'
$script:ColorBad = 'Red'
$script:ColorWarn = 'Yellow'
$script:Diagnostics = New-Object 'System.Collections.Generic.List[string]'

# -Debug is a common parameter; a transcript is written when it is supplied.
$script:DebugRequested = $PSBoundParameters.ContainsKey('Debug') -and [bool]$PSBoundParameters['Debug']
if (-not $PSBoundParameters.ContainsKey('Debug') -and $DebugPreference -ne 'SilentlyContinue' -and $DebugPreference -ne 'Ignore') {
    $script:DebugRequested = $true
}
$script:ConsoleOutput = $OutputMode -in @('Console', 'Plain')
$script:UseColor = $OutputMode -eq 'Console'
# Keep parameter references visible for helper functions and static analysis.
$null = $Select, $Prompt, $OutputPath, $PassThru, $BaselinePath, $BaselineUrl, $TimeoutSeconds, $IncludeDiscoveryMailboxes, $FailOnDeviation

$script:CheckDefinitions = @(
    [pscustomobject]@{ Id = 'a'; Name = 'Mailbox type'; Description = 'Mailbox type: S = Shared, R = Resource, U = User' }
    [pscustomobject]@{ Id = 'b'; Name = 'Enabled'; Description = 'Enabled' }
    [pscustomobject]@{ Id = 'c'; Name = 'Inactive'; Description = 'Inactive' }
    [pscustomobject]@{ Id = 'd'; Name = 'Remote PowerShell'; Description = 'Remote PowerShell Enabled' }
    [pscustomobject]@{ Id = 'e'; Name = 'Retain deleted items'; Description = 'Retain Deleted Items for at least 30 days' }
    [pscustomobject]@{ Id = 'f'; Name = 'Deliver to mailbox and forward'; Description = 'Deliver to Mailbox and Forward' }
    [pscustomobject]@{ Id = 'g'; Name = 'Litigation hold'; Description = 'Litigation Hold Enabled' }
    [pscustomobject]@{ Id = 'h'; Name = 'Archive status'; Description = 'Archive Mailbox Status' }
    [pscustomobject]@{ Id = 'i'; Name = 'Auto-expanding archive'; Description = 'Auto-expanding Archive Enabled' }
    [pscustomobject]@{ Id = 'j'; Name = 'Hidden from address lists'; Description = 'Hidden From Address Lists Enabled' }
    [pscustomobject]@{ Id = 'k'; Name = 'POP'; Description = 'POP Enabled' }
    [pscustomobject]@{ Id = 'l'; Name = 'IMAP'; Description = 'IMAP Enabled' }
    [pscustomobject]@{ Id = 'm'; Name = 'EWS'; Description = 'EWS Enabled' }
    [pscustomobject]@{ Id = 'n'; Name = 'EWS Allow Outlook'; Description = 'EWS Allow Outlook' }
    [pscustomobject]@{ Id = 'o'; Name = 'EWS Allow Mac Outlook'; Description = 'EWS Allow Mac Outlook' }
    [pscustomobject]@{ Id = 'p'; Name = 'Mailbox audit'; Description = 'Mailbox Audit Enabled' }
)

#region Helpers

function Get-SafeProperty {
    # StrictMode-safe, case-insensitive property read for PSCustomObject and IDictionary values.
    param([object]$InputObject, [Parameter(Mandatory)][string]$Name, [object]$Default = $null)
    if ($null -eq $InputObject) { return $Default }
    if ($InputObject -is [System.Collections.IDictionary]) {
        foreach ($key in @($InputObject.Keys)) {
            if ([string]$key -ieq $Name) {
                $value = $InputObject[$key]
                if ($null -eq $value) { return $Default }
                return $value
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
    if ($text -eq '') { return $null }
    if ($text -ieq 'true' -or $text -eq '1') { return $true }
    if ($text -ieq 'false' -or $text -eq '0') { return $false }
    return $null
}

function Write-ReportMessage {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Console UI.')]
    param([AllowEmptyString()][string]$Message = '', [string]$Color = 'Gray', [switch]$NoNewline, [switch]$Always)
    if (-not $Always -and -not $script:ConsoleOutput) { return }
    if ($script:UseColor -and $Color) {
        Write-Host -ForegroundColor $Color -NoNewline:$NoNewline $Message
    }
    else {
        Write-Host -NoNewline:$NoNewline $Message
    }
}

function Write-Symbol {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Console UI.')]
    param([Parameter(Mandatory)][string]$Symbol, [string]$Color = 'Gray', [string]$BackgroundColor)
    if (-not $script:ConsoleOutput) { return }
    if ($script:UseColor) {
        if ($BackgroundColor) {
            Write-Host -NoNewline -ForegroundColor $Color -BackgroundColor $BackgroundColor $Symbol
        }
        else {
            Write-Host -NoNewline -ForegroundColor $Color $Symbol
        }
    }
    else {
        Write-Host -NoNewline $Symbol
    }
}

function Write-ResultSymbol {
    param([Parameter(Mandatory)][string]$Result)
    switch ($Result) {
        'Pass' { Write-Symbol -Symbol '.' -Color $script:ColorGood }
        'Fail' { Write-Symbol -Symbol 'X' -Color $script:ColorBad }
        'Warning' { Write-Symbol -Symbol '!' -Color $script:ColorWarn }
        default { Write-Symbol -Symbol '?' -Color $script:ColorWarn }
    }
}

function Get-ResultSymbol {
    param([Parameter(Mandatory)][string]$Result)
    switch ($Result) {
        'Pass' { return '.' }
        'Fail' { return 'X' }
        'Warning' { return '!' }
        'Info' { return 'i' }
        default { return '?' }
    }
}

function Add-Diagnostic {
    param([Parameter(Mandatory)][string]$Message)
    $script:Diagnostics.Add($Message)
    Write-Verbose $Message
}

function Close-ScriptTranscript {
    if ($script:TranscriptStarted) {
        try { Stop-Transcript | Out-Null } catch { $null = $_ }
        $script:TranscriptStarted = $false
    }
}

function Resolve-OutputFile {
    param([string]$Path, [Parameter(Mandatory)][string]$Extension)
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $defaultName = "o365-mx-usr-all-$stamp.$Extension"
    if ([string]::IsNullOrWhiteSpace($Path)) {
        return (Join-Path -Path (Get-Location).Path -ChildPath $defaultName)
    }
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    $isDirectory = (Test-Path -LiteralPath $full -PathType Container) -or $full.EndsWith([System.IO.Path]::DirectorySeparatorChar) -or $full.EndsWith('\')
    if ($isDirectory) {
        $full = Join-Path -Path $full -ChildPath $defaultName
    }
    $parent = Split-Path -Path $full -Parent
    if ($parent -and -not (Test-Path -LiteralPath $parent)) {
        New-Item -Path $parent -ItemType Directory -Force | Out-Null
    }
    return $full
}

function ConvertTo-HtmlText {
    param([object]$Value)
    if ($null -eq $Value) { return '' }
    return [System.Net.WebUtility]::HtmlEncode([string]$Value)
}

function Get-StateColor {
    param([string]$State)
    switch ($State) {
        'Pass' { return '#1e7d32' }
        'Fail' { return '#c62828' }
        'Unknown' { return '#b26a00' }
        default { return '#555555' }
    }
}

#endregion Helpers

#region Data collection

function Get-BestPracticeBaseline {
    if (-not [string]::IsNullOrWhiteSpace($BaselinePath)) {
        try {
            $resolved = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($BaselinePath)
            if (-not (Test-Path -LiteralPath $resolved -PathType Leaf)) {
                throw "Baseline file not found: $resolved"
            }
            $baseline = Get-Content -LiteralPath $resolved -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
            return [pscustomobject]@{ Baseline = $baseline; Source = $resolved }
        }
        catch {
            Add-Diagnostic "[002] - Unable to read best-practice settings from '$BaselinePath': $($_.Exception.Message)"
            return [pscustomobject]@{ Baseline = $null; Source = $BaselinePath }
        }
    }
    try {
        $baseline = Invoke-RestMethod -Method Get -Uri $BaselineUrl -TimeoutSec $TimeoutSeconds -ErrorAction Stop
        if ($baseline -is [string]) { $baseline = $baseline | ConvertFrom-Json -ErrorAction Stop }
        return [pscustomobject]@{ Baseline = $baseline; Source = $BaselineUrl }
    }
    catch {
        Add-Diagnostic "[002] - Unable to retrieve best-practice settings: $($_.Exception.Message)"
        return [pscustomobject]@{ Baseline = $null; Source = $BaselineUrl }
    }
}

function Get-MailboxIdentity {
    param([object]$Mailbox)
    foreach ($name in @('ExternalDirectoryObjectId', 'UserPrincipalName', 'PrimarySmtpAddress', 'Guid', 'Identity')) {
        $value = Get-SafeProperty -InputObject $Mailbox -Name $name
        if ($null -ne $value -and -not [string]::IsNullOrWhiteSpace([string]$value)) { return [string]$value }
    }
    return $null
}

function Add-LookupEntry {
    param([Parameter(Mandatory)][hashtable]$Table, [object]$Item)
    foreach ($name in @('ExternalDirectoryObjectId', 'UserPrincipalName', 'PrimarySmtpAddress', 'Guid')) {
        $value = Get-SafeProperty -InputObject $Item -Name $name
        if ($null -ne $value -and -not [string]::IsNullOrWhiteSpace([string]$value)) {
            $key = ([string]$value).ToLowerInvariant()
            if (-not $Table.ContainsKey($key)) { $Table[$key] = $Item }
        }
    }
}

function Find-LookupEntry {
    param([Parameter(Mandatory)][hashtable]$Table, [object]$Mailbox)
    foreach ($name in @('ExternalDirectoryObjectId', 'UserPrincipalName', 'PrimarySmtpAddress', 'Guid')) {
        $value = Get-SafeProperty -InputObject $Mailbox -Name $name
        if ($null -ne $value -and -not [string]::IsNullOrWhiteSpace([string]$value)) {
            $key = ([string]$value).ToLowerInvariant()
            if ($Table.ContainsKey($key)) { return $Table[$key] }
        }
    }
    return $null
}

#endregion Data collection

#region Evaluation

function Build-CheckResult {
    param([string]$Id, [string]$Name, [object]$Value, [object]$Expected, [string]$Result)
    [pscustomobject]@{
        Id       = $Id
        Name     = $Name
        Value    = $Value
        Expected = $Expected
        Result   = $Result
    }
}

function Compare-BaselineValue {
    # Returns Pass/Fail/Unknown comparing a mailbox value with a baseline value.
    param([object]$Value, [object]$Expected)
    if ($null -eq $Value -or $null -eq $Expected) { return 'Unknown' }
    $valueBool = ConvertTo-NullableBool $Value
    $expectedBool = ConvertTo-NullableBool $Expected
    if ($null -ne $valueBool -and $null -ne $expectedBool -and ($Value -is [bool] -or $Expected -is [bool] -or "$Value" -imatch '^(true|false)$')) {
        if ($valueBool -eq $expectedBool) { return 'Pass' }
        return 'Fail'
    }
    if (([string]$Value).Trim() -ieq ([string]$Expected).Trim()) { return 'Pass' }
    return 'Fail'
}

function Get-RetentionDayCount {
    param([object]$Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [timespan]) { return $Value.TotalDays }
    $parsed = [timespan]::Zero
    if ([timespan]::TryParse([string]$Value, [ref]$parsed)) { return $parsed.TotalDays }
    $number = 0.0
    if ([double]::TryParse([string]$Value, [ref]$number)) { return $number }
    return $null
}

function Get-MailboxCheckSet {
    param(
        [Parameter(Mandatory)][object]$Mailbox,
        [object]$User,
        [object]$CasMailbox,
        [object]$Baseline,
        [Parameter(Mandatory)][AllowEmptyString()][string]$Checks
    )

    $results = New-Object 'System.Collections.Generic.List[object]'
    $typeDetails = [string](Get-SafeProperty -InputObject $Mailbox -Name 'RecipientTypeDetails' -Default '')
    $isShared = ConvertTo-NullableBool (Get-SafeProperty -InputObject $Mailbox -Name 'IsShared')
    $isResource = ConvertTo-NullableBool (Get-SafeProperty -InputObject $Mailbox -Name 'IsResource')
    # Classify by RecipientTypeDetails; fall back to IsShared/IsResource only when it is unavailable.
    # (Scheduling mailboxes report IsShared = True but are not shared mailboxes.)
    if ($typeDetails) {
        if ($typeDetails -ieq 'SharedMailbox') { $mailboxType = 'Shared' }
        elseif ($typeDetails -iin @('RoomMailbox', 'EquipmentMailbox')) { $mailboxType = 'Resource' }
        else { $mailboxType = 'User' }
    }
    elseif ($isShared -eq $true) { $mailboxType = 'Shared' }
    elseif ($isResource -eq $true) { $mailboxType = 'Resource' }
    else { $mailboxType = 'User' }

    foreach ($definition in $script:CheckDefinitions) {
        $id = $definition.Id
        if ($Checks.IndexOf($id, [System.StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
        $value = $null
        $expected = $null
        $result = 'Unknown'

        switch ($id) {
            'a' {
                $value = $mailboxType
                $result = 'Info'
            }
            'b' {
                $value = ConvertTo-NullableBool (Get-SafeProperty -InputObject $Mailbox -Name 'IsMailboxEnabled')
                $expected = $true
                if ($null -ne $value) { $result = if ($value) { 'Pass' } else { 'Fail' } }
            }
            'c' {
                $value = ConvertTo-NullableBool (Get-SafeProperty -InputObject $Mailbox -Name 'IsInactiveMailbox')
                $expected = $false
                if ($null -ne $value) { $result = if ($value) { 'Fail' } else { 'Pass' } }
            }
            'd' {
                $value = ConvertTo-NullableBool (Get-SafeProperty -InputObject $User -Name 'RemotePowerShellEnabled')
                $expected = $false
                if ($null -ne $value) { $result = if ($value) { 'Fail' } else { 'Pass' } }
            }
            'e' {
                $value = Get-SafeProperty -InputObject $Mailbox -Name 'RetainDeletedItemsFor'
                $expected = Get-SafeProperty -InputObject $Baseline -Name 'RetainDeletedItemsFor'
                $days = Get-RetentionDayCount $value
                $expectedDays = Get-RetentionDayCount $expected
                if ($null -ne $days -and $null -ne $expectedDays) {
                    $result = if ($days -ge $expectedDays) { 'Pass' } else { 'Fail' }
                }
                if ($null -ne $value) { $value = [string]$value }
            }
            'f' {
                $value = Get-SafeProperty -InputObject $Mailbox -Name 'DeliverToMailboxAndForward'
                $expected = Get-SafeProperty -InputObject $Baseline -Name 'DeliverToMailboxAndForward'
                $result = Compare-BaselineValue -Value $value -Expected $expected
            }
            'g' {
                $value = Get-SafeProperty -InputObject $Mailbox -Name 'LitigationHoldEnabled'
                $expected = Get-SafeProperty -InputObject $Baseline -Name 'LitigationHoldEnabled'
                $result = Compare-BaselineValue -Value $value -Expected $expected
            }
            'h' {
                $value = Get-SafeProperty -InputObject $Mailbox -Name 'ArchiveStatus'
                $expected = Get-SafeProperty -InputObject $Baseline -Name 'ArchiveStatus'
                $result = Compare-BaselineValue -Value $value -Expected $expected
            }
            'i' {
                $value = Get-SafeProperty -InputObject $Mailbox -Name 'AutoExpandingArchiveEnabled'
                $expected = Get-SafeProperty -InputObject $Baseline -Name 'AutoExpandingArchive'
                $result = Compare-BaselineValue -Value $value -Expected $expected
            }
            'j' {
                $value = Get-SafeProperty -InputObject $Mailbox -Name 'HiddenFromAddressListsEnabled'
                $expected = Get-SafeProperty -InputObject $Baseline -Name 'HiddenFromAddressListsEnabled'
                $result = Compare-BaselineValue -Value $value -Expected $expected
            }
            'k' {
                $value = Get-SafeProperty -InputObject $CasMailbox -Name 'PopEnabled'
                $expected = Get-SafeProperty -InputObject $Baseline -Name 'PopEnabled'
                $result = Compare-BaselineValue -Value $value -Expected $expected
            }
            'l' {
                $value = Get-SafeProperty -InputObject $CasMailbox -Name 'ImapEnabled'
                $expected = Get-SafeProperty -InputObject $Baseline -Name 'ImapEnabled'
                $result = Compare-BaselineValue -Value $value -Expected $expected
            }
            'm' {
                # $null means "use the organisation default"; that cannot be judged per mailbox.
                $value = Get-SafeProperty -InputObject $CasMailbox -Name 'EwsEnabled'
                $expected = Get-SafeProperty -InputObject $Baseline -Name 'EwsEnabled'
                $result = Compare-BaselineValue -Value $value -Expected $expected
            }
            'n' {
                # $null means allowed (default).
                $value = ConvertTo-NullableBool (Get-SafeProperty -InputObject $CasMailbox -Name 'EwsAllowOutlook')
                $expected = $true
                $result = if ($value -eq $false) { 'Fail' } else { 'Pass' }
            }
            'o' {
                $value = ConvertTo-NullableBool (Get-SafeProperty -InputObject $CasMailbox -Name 'EwsAllowMacOutlook')
                $expected = $true
                $result = if ($value -eq $false) { 'Fail' } else { 'Pass' }
            }
            'p' {
                $value = Get-SafeProperty -InputObject $Mailbox -Name 'AuditEnabled'
                $expected = Get-SafeProperty -InputObject $Baseline -Name 'AuditEnabled'
                $result = Compare-BaselineValue -Value $value -Expected $expected
            }
        }
        $results.Add((Build-CheckResult -Id $id -Name $definition.Name -Value $value -Expected $expected -Result $result))
    }
    return [pscustomobject]@{ MailboxType = $mailboxType; Checks = $results.ToArray() }
}

#endregion Evaluation

#region Output

function Write-MatrixReport {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Console UI.')]
    param([Parameter(Mandatory)][object]$Report)

    $letters = [string]$Report.ChecksIncluded
    if ($VerbosePreference -ne 'SilentlyContinue' -and $VerbosePreference -ne 'Ignore') {
        foreach ($definition in $script:CheckDefinitions) {
            if ($letters.IndexOf($definition.Id, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
                Write-ReportMessage -Message ('{0} = {1}' -f $definition.Id, $definition.Description) -Color $script:ColorGood
            }
        }
        Write-ReportMessage
    }

    Write-ReportMessage -Message $letters

    foreach ($mailbox in @($Report.Mailboxes)) {
        foreach ($check in @($mailbox.Checks)) {
            if ($check.Id -eq 'a') {
                switch ($check.Value) {
                    'Shared' { Write-Symbol -Symbol 'S' -Color $script:ColorGood -BackgroundColor DarkGreen }
                    'Resource' { Write-Symbol -Symbol 'R' -Color $script:ColorGood -BackgroundColor Black }
                    default { Write-Symbol -Symbol 'U' -Color $script:ColorGood }
                }
            }
            else {
                Write-ResultSymbol -Result $check.Result
            }
        }
        Write-ReportMessage -Message ':' -NoNewline
        if ($Prompt -and $script:ConsoleOutput) {
            Write-ReportMessage -Message ([string]$mailbox.DisplayName) -NoNewline
            try { $null = Read-Host } catch { Write-ReportMessage }
        }
        else {
            Write-ReportMessage -Message ([string]$mailbox.DisplayName)
        }
    }

    Write-ReportMessage -Message $letters

    $summary = $Report.Summary
    Write-ReportMessage -Message ('Mailboxes: {0}  Pass: {1}  Fail: {2}  Unknown: {3}' -f $summary.Mailboxes, $summary.Pass, $summary.Fail, $summary.Unknown) -Color $script:ColorSystem
    foreach ($diagnostic in @($Report.Diagnostics)) {
        Write-ReportMessage -Message $diagnostic -Color $script:ColorWarn
    }
}

function ConvertTo-FlatRow {
    param([Parameter(Mandatory)][object]$Mailbox)
    $row = [ordered]@{
        DisplayName          = $Mailbox.DisplayName
        UserPrincipalName    = $Mailbox.UserPrincipalName
        PrimarySmtpAddress   = $Mailbox.PrimarySmtpAddress
        RecipientTypeDetails = $Mailbox.RecipientTypeDetails
        MailboxType          = $Mailbox.MailboxType
        Symbols              = $Mailbox.Symbols
    }
    foreach ($check in @($Mailbox.Checks)) {
        $column = '{0}_{1}' -f $check.Id, ($check.Name -replace '[^A-Za-z0-9]', '')
        $row[$column] = if ($check.Id -eq 'a') { $check.Value } else { $check.Result }
    }
    $row['FailCount'] = $Mailbox.FailCount
    $row['UnknownCount'] = $Mailbox.UnknownCount
    return [pscustomobject]$row
}

function ConvertTo-HtmlReport {
    param([Parameter(Mandatory)][object]$Report)
    $sb = New-Object System.Text.StringBuilder
    $letters = [string]$Report.ChecksIncluded
    $null = $sb.AppendLine('<!DOCTYPE html>')
    $null = $sb.AppendLine('<html><head><meta charset="utf-8"><title>Exchange user best practices check</title>')
    $null = $sb.AppendLine('<style>body{font-family:Segoe UI,Arial,sans-serif;margin:20px}table{border-collapse:collapse}th,td{border:1px solid #ccc;padding:4px 8px;text-align:center}td.name{text-align:left}th{background:#f0f0f0}</style>')
    $null = $sb.AppendLine('</head><body>')
    $null = $sb.AppendLine('<h1>Exchange user best practices check</h1>')
    $null = $sb.AppendLine(('<p>Script version {0} | Generated {1} | Baseline {2}</p>' -f (ConvertTo-HtmlText $Report.ScriptVersion), (ConvertTo-HtmlText $Report.GeneratedAt), (ConvertTo-HtmlText $Report.BaselineSource)))
    $summary = $Report.Summary
    $null = $sb.AppendLine(('<p>Mailboxes: {0} | Pass: {1} | Fail: {2} | Unknown: {3}</p>' -f $summary.Mailboxes, $summary.Pass, $summary.Fail, $summary.Unknown))
    $null = $sb.AppendLine('<table><tr><th>Mailbox</th><th>User principal name</th><th>Recipient type</th>')
    foreach ($definition in $script:CheckDefinitions) {
        if ($letters.IndexOf($definition.Id, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
            $null = $sb.AppendLine(('<th title="{0}">{1}</th>' -f (ConvertTo-HtmlText $definition.Description), (ConvertTo-HtmlText $definition.Id)))
        }
    }
    $null = $sb.AppendLine('</tr>')
    foreach ($mailbox in @($Report.Mailboxes)) {
        $null = $sb.AppendLine(('<tr><td class="name">{0}</td><td class="name">{1}</td><td>{2}</td>' -f (ConvertTo-HtmlText $mailbox.DisplayName), (ConvertTo-HtmlText $mailbox.UserPrincipalName), (ConvertTo-HtmlText $mailbox.RecipientTypeDetails)))
        foreach ($check in @($mailbox.Checks)) {
            if ($check.Id -eq 'a') {
                $symbol = switch ($check.Value) { 'Shared' { 'S' } 'Resource' { 'R' } default { 'U' } }
                $null = $sb.AppendLine(('<td title="{0}">{1}</td>' -f (ConvertTo-HtmlText $check.Value), $symbol))
            }
            else {
                $title = '{0}: {1} (expected {2})' -f $check.Name, $check.Value, $check.Expected
                $null = $sb.AppendLine(('<td style="color:{0}" title="{1}">{2}</td>' -f (Get-StateColor $check.Result), (ConvertTo-HtmlText $title), (Get-ResultSymbol $check.Result)))
            }
        }
        $null = $sb.AppendLine('</tr>')
    }
    $null = $sb.AppendLine('</table>')
    $null = $sb.AppendLine('<h2>Checks</h2><ul>')
    foreach ($definition in $script:CheckDefinitions) {
        if ($letters.IndexOf($definition.Id, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
            $null = $sb.AppendLine(('<li>{0} = {1}</li>' -f (ConvertTo-HtmlText $definition.Id), (ConvertTo-HtmlText $definition.Description)))
        }
    }
    $null = $sb.AppendLine('</ul>')
    if (@($Report.Diagnostics).Count -gt 0) {
        $null = $sb.AppendLine('<h2>Diagnostics</h2><ul>')
        foreach ($diagnostic in @($Report.Diagnostics)) {
            $null = $sb.AppendLine(('<li>{0}</li>' -f (ConvertTo-HtmlText $diagnostic)))
        }
        $null = $sb.AppendLine('</ul>')
    }
    $null = $sb.AppendLine('</body></html>')
    return $sb.ToString()
}

#endregion Output

#region Main

$exitCode = 0
try {
    if ($script:DebugRequested) {
        try {
            Start-Transcript -Path (Join-Path -Path '..' -ChildPath 'o365-mx-usr-all.txt') -Force -ErrorAction Stop | Out-Null
            $script:TranscriptStarted = $true
        }
        catch {
            Write-Verbose "Transcript could not be started: $($_.Exception.Message)"
        }
    }

    Write-Verbose ('Exchange user best practices script v{0} - Started' -f $script:ScriptVersion)

    # Prerequisites
    try {
        $exchangeModule = Get-Module -ListAvailable -Name ExchangeOnlineManagement | Select-Object -First 1
        if (-not $exchangeModule) { throw 'Exchange Online PowerShell module not installed.' }
        Import-Module ExchangeOnlineManagement -Verbose:$false -ErrorAction Stop

        $connectionCmdlet = Get-Command -Name Get-ConnectionInformation -ErrorAction SilentlyContinue
        if ($connectionCmdlet) {
            $connectionInfo = @(& $connectionCmdlet.Name -ErrorAction SilentlyContinue | Where-Object {
                    $state = Get-SafeProperty -InputObject $_ -Name 'State' -Default 'Connected'
                    [string]$state -ieq 'Connected'
                })
            if ($connectionInfo.Count -eq 0) {
                throw 'Not connected to Exchange Online. Run Connect-ExchangeOnline or the provided connect script first.'
            }
        }

        $mailboxCmdlet = Get-Command -Name Get-EXOMailbox -ErrorAction SilentlyContinue
        if (-not $mailboxCmdlet) { $mailboxCmdlet = Get-Command -Name Get-Mailbox -ErrorAction SilentlyContinue }
        if (-not $mailboxCmdlet) { throw 'Neither Get-EXOMailbox nor Get-Mailbox is available.' }

        $casMailboxCmdlet = Get-Command -Name Get-EXOCasMailbox -ErrorAction SilentlyContinue
        if (-not $casMailboxCmdlet) { $casMailboxCmdlet = Get-Command -Name Get-CASMailbox -ErrorAction SilentlyContinue }

        $userCmdlet = Get-Command -Name Get-User -ErrorAction SilentlyContinue
    }
    catch {
        Write-ReportMessage -Message "[001] - $($_.Exception.Message) Please install and re-run the script." -Color $script:ColorBad -Always
        Close-ScriptTranscript
        exit 1
    }

    # Checks to run
    $checksIncluded = 'abcdefghijklmnop'
    foreach ($setting in @($ExcludeSettings)) {
        if ($null -eq $setting) { continue }
        foreach ($char in ([string]$setting).ToCharArray()) {
            if ([string]$char -match '[a-pA-P]') {
                $checksIncluded = $checksIncluded -replace [regex]::Escape([string]$char), ''
            }
            elseif ([string]$char -notmatch '[\s,\-]') {
                Add-Diagnostic "Ignoring unknown check letter '$char' in -ExcludeSettings (valid letters are a-p)."
            }
        }
    }

    # Baseline
    Write-Verbose 'Get best practice settings'
    $baselineInfo = Get-BestPracticeBaseline
    $baseline = $baselineInfo.Baseline

    # Mailboxes
    Write-Verbose 'Get all user mailbox information'
    $mailboxProperties = @('IsMailboxEnabled', 'IsInactiveMailbox', 'RetainDeletedItemsFor', 'DeliverToMailboxAndForward', 'LitigationHoldEnabled', 'ArchiveStatus', 'AutoExpandingArchiveEnabled', 'HiddenFromAddressListsEnabled', 'AuditEnabled', 'IsShared', 'IsResource')
    try {
        $mailboxParams = @{ ResultSize = 'Unlimited'; ErrorAction = 'Stop' }
        if ($mailboxCmdlet.Parameters.ContainsKey('Properties')) { $mailboxParams['Properties'] = $mailboxProperties }
        $allMailboxes = @(& $mailboxCmdlet.Name @mailboxParams)
        if (-not $IncludeDiscoveryMailboxes) {
            $allMailboxes = @($allMailboxes | Where-Object {
                    $details = [string](Get-SafeProperty -InputObject $_ -Name 'RecipientTypeDetails' -Default '')
                    $name = [string](Get-SafeProperty -InputObject $_ -Name 'Name' -Default '')
                    -not ($details -ieq 'DiscoveryMailbox' -or $name -like 'DiscoverySearchMailbox{*')
                })
        }
    }
    catch {
        Write-ReportMessage -Message "[003] - Unable to retrieve mailboxes: $($_.Exception.Message)" -Color $script:ColorBad -Always
        Close-ScriptTranscript
        exit 2
    }

    # Selection
    $mailboxes = $allMailboxes
    if ($Select) {
        if (-not (Get-Command -Name Out-GridView -ErrorAction SilentlyContinue)) {
            Write-ReportMessage -Message '[004] - -Select requires Out-GridView, which is not available in this session.' -Color $script:ColorBad -Always
            Close-ScriptTranscript
            exit 1
        }
        $choices = @($allMailboxes | ForEach-Object {
                [pscustomobject]@{
                    DisplayName        = Get-SafeProperty -InputObject $_ -Name 'DisplayName'
                    UserPrincipalName  = Get-SafeProperty -InputObject $_ -Name 'UserPrincipalName'
                    PrimarySmtpAddress = Get-SafeProperty -InputObject $_ -Name 'PrimarySmtpAddress'
                    Key                = Get-MailboxIdentity -Mailbox $_
                }
            } | Sort-Object -Property DisplayName)
        $picked = @($choices | Out-GridView -PassThru -Title 'Select mailboxes (Multiple selections permitted)')
        $pickedKeys = @($picked | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_.Key })
        # Map the selection back to the full mailbox objects (the grid only shows a subset of properties).
        $mailboxes = @($allMailboxes | Where-Object { $pickedKeys -contains [string](Get-MailboxIdentity -Mailbox $_) })
        if ($mailboxes.Count -eq 0) {
            Add-Diagnostic 'No mailboxes were selected.'
        }
    }

    # Bulk lookups for CAS settings and Remote PowerShell (falls back to per-mailbox lookups).
    $casTable = @{}
    $casBulk = $false
    $casProperties = @('PopEnabled', 'ImapEnabled', 'EwsEnabled', 'EwsAllowOutlook', 'EwsAllowMacOutlook')
    if ($casMailboxCmdlet -and ($checksIncluded -match '[klmno]')) {
        try {
            $casParams = @{ ResultSize = 'Unlimited'; ErrorAction = 'Stop' }
            if ($casMailboxCmdlet.Parameters.ContainsKey('Properties')) { $casParams['Properties'] = $casProperties }
            foreach ($cas in @(& $casMailboxCmdlet.Name @casParams)) { Add-LookupEntry -Table $casTable -Item $cas }
            $casBulk = $true
        }
        catch {
            Add-Diagnostic "Bulk CAS mailbox lookup failed, falling back to per-mailbox lookups: $($_.Exception.Message)"
        }
    }
    elseif (-not $casMailboxCmdlet -and ($checksIncluded -match '[klmno]')) {
        Add-Diagnostic 'Neither Get-EXOCasMailbox nor Get-CASMailbox is available; POP, IMAP and EWS checks are reported as Unknown.'
    }

    $userTable = @{}
    if ($userCmdlet -and ($checksIncluded -match 'd')) {
        try {
            foreach ($user in @(& $userCmdlet.Name -ResultSize Unlimited -ErrorAction Stop)) { Add-LookupEntry -Table $userTable -Item $user }
        }
        catch {
            Add-Diagnostic "Bulk user lookup failed, falling back to per-user lookups: $($_.Exception.Message)"
        }
    }
    elseif (-not $userCmdlet -and ($checksIncluded -match 'd')) {
        Add-Diagnostic 'Get-User is not available; the Remote PowerShell check is reported as Unknown.'
    }

    Write-Verbose 'Start user check'

    $mailboxResults = New-Object 'System.Collections.Generic.List[object]'
    foreach ($mailbox in $mailboxes) {
        if ($null -eq $mailbox) { continue }
        $identity = Get-MailboxIdentity -Mailbox $mailbox
        $displayName = [string](Get-SafeProperty -InputObject $mailbox -Name 'DisplayName' -Default (Get-SafeProperty -InputObject $mailbox -Name 'UserPrincipalName' -Default (Get-SafeProperty -InputObject $mailbox -Name 'PrimarySmtpAddress' -Default '<unknown mailbox>')))

        $user = $null
        if ($userCmdlet -and ($checksIncluded -match 'd')) {
            $user = Find-LookupEntry -Table $userTable -Mailbox $mailbox
            if ($null -eq $user -and $identity) {
                try { $user = @(& $userCmdlet.Name -Identity $identity -ErrorAction Stop) | Select-Object -First 1 }
                catch { Add-Diagnostic ('User lookup failed for {0}: {1}' -f $displayName, (($_.Exception.Message -split "`r?`n")[0])) }
            }
        }

        $cas = $null
        if ($casMailboxCmdlet -and ($checksIncluded -match '[klmno]')) {
            $cas = Find-LookupEntry -Table $casTable -Mailbox $mailbox
            # When the bulk listing succeeded, a missing entry means the mailbox has no CAS settings
            # (for example scheduling mailboxes); do not retry individually.
            if ($null -eq $cas -and $identity -and -not $casBulk) {
                try {
                    $casParams = @{ Identity = $identity; ErrorAction = 'Stop' }
                    if ($casMailboxCmdlet.Parameters.ContainsKey('Properties')) { $casParams['Properties'] = $casProperties }
                    $cas = @(& $casMailboxCmdlet.Name @casParams) | Select-Object -First 1
                }
                catch { Add-Diagnostic ('CAS mailbox lookup failed for {0}: {1}' -f $displayName, (($_.Exception.Message -split "`r?`n")[0])) }
            }
        }

        $evaluation = Get-MailboxCheckSet -Mailbox $mailbox -User $user -CasMailbox $cas -Baseline $baseline -Checks $checksIncluded
        $checks = @($evaluation.Checks)
        $symbols = -join @($checks | ForEach-Object {
                if ($_.Id -eq 'a') { switch ($_.Value) { 'Shared' { 'S' } 'Resource' { 'R' } default { 'U' } } }
                else { Get-ResultSymbol -Result $_.Result }
            })

        $mailboxResults.Add([pscustomobject]@{
                DisplayName          = $displayName
                UserPrincipalName    = [string](Get-SafeProperty -InputObject $mailbox -Name 'UserPrincipalName' -Default '')
                PrimarySmtpAddress   = [string](Get-SafeProperty -InputObject $mailbox -Name 'PrimarySmtpAddress' -Default '')
                RecipientTypeDetails = [string](Get-SafeProperty -InputObject $mailbox -Name 'RecipientTypeDetails' -Default '')
                MailboxType          = $evaluation.MailboxType
                Symbols              = $symbols
                Checks               = $checks
                FailCount            = @($checks | Where-Object { $_.Result -eq 'Fail' }).Count
                UnknownCount         = @($checks | Where-Object { $_.Result -eq 'Unknown' }).Count
            })
    }

    $allChecks = @($mailboxResults | ForEach-Object { $_.Checks })
    $report = [pscustomobject]@{
        ScriptName     = 'o365-mx-usr-all.ps1'
        ScriptVersion  = $script:ScriptVersion
        GeneratedAt    = (Get-Date).ToString('s')
        BaselineSource = $baselineInfo.Source
        BaselineLoaded = ($null -ne $baseline)
        ChecksIncluded = $checksIncluded
        Summary        = [pscustomobject]@{
            Mailboxes = $mailboxResults.Count
            Pass      = @($allChecks | Where-Object { $_.Result -eq 'Pass' }).Count
            Fail      = @($allChecks | Where-Object { $_.Result -eq 'Fail' }).Count
            Unknown   = @($allChecks | Where-Object { $_.Result -eq 'Unknown' }).Count
        }
        Mailboxes      = $mailboxResults.ToArray()
        Diagnostics    = $script:Diagnostics.ToArray()
    }

    switch ($OutputMode) {
        { $_ -in @('Console', 'Plain') } {
            Write-MatrixReport -Report $report
        }
        'Object' {
            $report
        }
        'Json' {
            $file = Resolve-OutputFile -Path $OutputPath -Extension 'json'
            $report | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $file -Encoding UTF8
            Write-ReportMessage -Message "JSON report written to $file" -Color $script:ColorSystem -Always
        }
        'Csv' {
            $file = Resolve-OutputFile -Path $OutputPath -Extension 'csv'
            $rows = @($report.Mailboxes | ForEach-Object { ConvertTo-FlatRow -Mailbox $_ })
            if ($rows.Count -eq 0) {
                '"DisplayName","UserPrincipalName","PrimarySmtpAddress","RecipientTypeDetails","MailboxType","Symbols","FailCount","UnknownCount"' |
                    Set-Content -LiteralPath $file -Encoding UTF8
            }
            else {
                $rows | Export-Csv -LiteralPath $file -NoTypeInformation -Encoding UTF8
            }
            Write-ReportMessage -Message "CSV report written to $file" -Color $script:ColorSystem -Always
        }
        'Html' {
            $file = Resolve-OutputFile -Path $OutputPath -Extension 'html'
            ConvertTo-HtmlReport -Report $report | Set-Content -LiteralPath $file -Encoding UTF8
            Write-ReportMessage -Message "HTML report written to $file" -Color $script:ColorSystem -Always
        }
    }

    if ($PassThru -and $OutputMode -ne 'Object') { $report }

    Write-Verbose ('Exchange user best practices script v{0} - Finished' -f $script:ScriptVersion)

    if ($FailOnDeviation -and $report.Summary.Fail -gt 0) { $exitCode = 3 }
}
catch {
    Write-ReportMessage -Message "[005] - $($_.Exception.Message)" -Color $script:ColorBad -Always
    $exitCode = 1
}
finally {
    Close-ScriptTranscript
}

if ($exitCode -ne 0) { exit $exitCode }

#endregion Main
