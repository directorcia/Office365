<#
.SYNOPSIS
    Collect and display Microsoft Defender (Windows Security) configuration, ASR rule status, and definition versions.

.DESCRIPTION
    Queries local Microsoft Defender preferences, Attack Surface Reduction (ASR) rule states, scan/update settings,
    remediation actions, signature / engine versions (optionally comparing to Microsoft published latest),
    platform security (Device Guard, Credential Guard, Secure Boot, TPM, BitLocker), and enterprise features
    such as Microsoft Defender for Endpoint onboarding, EDR in Block Mode, Tamper Protection and Device Health
    Attestation.

    Every check result is recorded as a finding (section, setting, value, state) so that all output modes
    (Console, Plain, Object, Json, Csv, Html, Xml) contain the same complete audit. Optional checks that fail
    (missing registry keys, elevation required, unavailable cmdlets) are recorded as diagnostics instead of
    being silently ignored. The script is read-only.

    Output modes:
      - Console: Colored console summary (default)
      - Plain: Plain text (no colors)
      - Object: Returns the rich result object to the pipeline
      - Json: Writes a JSON file
      - Csv: Writes a CSV file with one row per finding
      - Html: Writes an HTML report (all dynamic values are HTML-encoded)
      - Xml: Writes XML using Export-Clixml

.PARAMETER Quiet
    Suppress standard informational output (only warnings/errors). Use -PassThru or -OutputMode Object to get results.

.PARAMETER OutputMode
    One of: Console (default), Plain, Object, Json, Csv, Html, Xml.

.PARAMETER OutputPath
    Destination file for Json, Csv, Html and Xml output. A directory is accepted; a timestamped file name is
    created inside it. Defaults to a file in the current directory. Missing parent folders are created.

.PARAMETER SkipOnlineCheck
    Skip web lookup of latest Defender signature / engine / platform versions (offline or faster execution).

.PARAMETER IncludeRaw
    Include raw Get-MpPreference and Get-MpComputerStatus objects in the structured result.

.PARAMETER SkipSlowChecks
    Skips potentially slow queries like Hyper-V feature state (DISM online), Windows Update hotfix history, and SMB share enumeration.
    Alias: -Fast

.PARAMETER TimeoutSeconds
    Timeout in seconds for the online version lookup. Default 15.

.PARAMETER PassThru
    Also emit the result object to the pipeline when a file or console output mode is used.

.EXAMPLE
    .\win10-def-get.ps1
    Runs with colored console output.

.EXAMPLE
    .\win10-def-get.ps1 -OutputMode Object | ConvertTo-Json -Depth 6

.EXAMPLE
    .\win10-def-get.ps1 -OutputMode Html -OutputPath C:\Reports -PassThru

.EXAMPLE
    .\win10-def-get.ps1 -OutputMode Json -OutputPath c:\temp\defender.json -SkipSlowChecks

.NOTES
    Requires: Windows 10/11 or Windows Server with Defender, PowerShell 5.1+ or PowerShell 7+, appropriate permissions.
    Some registry keys require elevation. Web lookup requires internet connectivity unless -SkipOnlineCheck is used.
    Version: 2.0

    Manual verification commands (run in elevated PowerShell):
    Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows Advanced Threat Protection\Status' | Select-Object OnboardingState, LastConnected, OrgId, SenseVersion
    Get-MpComputerStatus | Select-Object IsTamperProtected, TamperProtectionSource
    Get-CimInstance -ClassName Win32_DeviceGuard | Select-Object SecurityServicesConfigured, SecurityServicesRunning
    Get-ItemProperty -Path 'HKLM:\System\CurrentControlSet\Control\DeviceGuard' | Select-Object EnableVirtualizationBasedSecurity, RequirePlatformSecurityFeatures

.LINK
    https://github.com/directorcia/Office365/wiki/Windows-Security-Audit-Script

.LINK
    https://learn.microsoft.com/microsoft-365/security/defender-endpoint/attack-surface-reduction-rules-reference
#>

#Requires -Version 5.1
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Interactive console audit tool; coloured host output is the intended user interface.')]
[CmdletBinding()]
param(
    [switch]$Quiet,
    [ValidateSet('Console', 'Plain', 'Object', 'Json', 'Csv', 'Html', 'Xml')]
    [string]$OutputMode = 'Console',
    [string]$OutputPath,
    [switch]$SkipOnlineCheck,
    [switch]$IncludeRaw,
    [Alias('Fast')][switch]$SkipSlowChecks,
    [ValidateRange(1, 300)][int]$TimeoutSeconds = 15,
    [switch]$PassThru
)

Set-StrictMode -Version 3.0

$script:ScriptVersion = '2.0'
$script:Findings = New-Object 'System.Collections.Generic.List[object]'
$script:Diagnostics = New-Object 'System.Collections.Generic.List[object]'
$script:CurrentSection = 'General'
$script:LabelWidth = 62
$script:SilentConsole = $false
$script:UseColor = $false

# Script parameters are read inside Invoke-DefenderAudit; keep references visible at script scope.
$null = $Quiet, $OutputMode, $OutputPath, $SkipOnlineCheck, $IncludeRaw, $SkipSlowChecks, $TimeoutSeconds, $PassThru

$script:ColorGood = 'Green'
$script:ColorBad = 'Red'
$script:ColorWarn = 'Yellow'

#region Helpers

function Get-SafeProperty {
    # StrictMode-safe property read for CIM, registry, Defender and JSON objects.
    param([object]$InputObject, [Parameter(Mandatory)][string]$Name, [object]$Default = $null)
    if ($null -eq $InputObject) { return $Default }
    if ($InputObject -is [System.Collections.IDictionary]) {
        foreach ($k in $InputObject.Keys) {
            if ([string]$k -eq $Name) { return $InputObject[$k] }
        }
        return $Default
    }
    $prop = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $prop) { return $Default }
    if ($null -eq $prop.Value) { return $Default }
    return $prop.Value
}

function ConvertTo-DisplayText {
    param([object]$Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [string]) { return $Value }
    if ($Value -is [datetime]) { return $Value.ToString('yyyy-MM-dd HH:mm:ss') }
    if ($Value -is [System.Collections.IEnumerable] -and -not ($Value -is [System.Collections.IDictionary])) {
        return (@($Value | ForEach-Object { [string]$_ }) -join ', ')
    }
    return [string]$Value
}

function ConvertTo-SafeText {
    # Remove terminal escape sequences and control characters from values shown on the console.
    param([object]$Value)
    $text = ConvertTo-DisplayText -Value $Value
    $text = [regex]::Replace($text, '\x1B\[[0-9;?]*[ -/]*[@-~]', '')
    return [regex]::Replace($text, '[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]', '')
}

function ConvertTo-HtmlSafe {
    param([object]$Value)
    return [System.Net.WebUtility]::HtmlEncode((ConvertTo-DisplayText -Value $Value))
}

function Add-Diagnostic {
    param([Parameter(Mandatory)][string]$Area, [Parameter(Mandatory)][string]$Message)
    $script:Diagnostics.Add([PSCustomObject]@{
            Section = $script:CurrentSection
            Area    = $Area
            Message = (ConvertTo-SafeText -Value $Message)
        })
    Write-Verbose ("[{0}] {1}" -f $Area, $Message)
}

function Add-Finding {
    param(
        [Parameter(Mandatory)][string]$Setting,
        [object]$Value,
        [ValidateSet('Good', 'Warn', 'Bad', 'Neutral')][string]$State = 'Neutral',
        [switch]$Detail
    )
    $display = ConvertTo-DisplayText -Value $Value
    if ([string]::IsNullOrWhiteSpace($display)) { $display = '(Not Set)' }
    $script:Findings.Add([PSCustomObject]@{
            Section = $script:CurrentSection
            Setting = $Setting.Trim()
            Value   = $display
            State   = $State
            Detail  = [bool]$Detail
        })
}

function Test-ConsoleColor {
    try { $null = $Host.UI.RawUI.ForegroundColor; return $true } catch { return $false }
}

function Write-Info {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Console UI.')]
    param([string]$Message, [string]$Color = 'Gray')
    if ($Quiet -or $script:SilentConsole) { return }
    $text = ConvertTo-SafeText -Value $Message
    if ($script:UseColor) { Write-Host -ForegroundColor $Color $text }
    else { Write-Host $text }
}

function Write-Section {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Console UI.')]
    param([Parameter(Mandatory)][string]$Title)
    $script:CurrentSection = $Title
    if ($Quiet -or $script:SilentConsole) { return }
    $width = 60
    try {
        $consoleWidth = [Console]::WindowWidth
        if ($consoleWidth -gt 0) { $width = [Math]::Min($consoleWidth, 80) }
    } catch {
        Write-Verbose 'Console width unavailable; using default section width.'
    }
    $bar = '-' * $width
    if ($script:UseColor) {
        Write-Host ''
        Write-Host -ForegroundColor Cyan $bar
        Write-Host -ForegroundColor White "[ $Title ]"
        Write-Host -ForegroundColor Cyan $bar
    } else {
        Write-Host "`n$bar"
        Write-Host "[ $Title ]"
        Write-Host $bar
    }
}

function Get-StateColor {
    param([string]$State)
    switch ($State) {
        'Good' { $script:ColorGood }
        'Warn' { $script:ColorWarn }
        'Bad' { $script:ColorBad }
        default { 'White' }
    }
}

function Write-Status {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Console UI.')]
    param([string]$Label, [object]$Value, [ValidateSet('Good', 'Warn', 'Bad', 'Neutral')][string]$State = 'Neutral')
    Add-Finding -Setting $Label -Value $Value -State $State
    if ($script:SilentConsole) { return }
    if ($Quiet -and $State -eq 'Neutral') { return }
    $msg = '{0} = {1}' -f (ConvertTo-SafeText -Value $Label), (ConvertTo-SafeText -Value $Value)
    if ($script:UseColor) { Write-Host -ForegroundColor (Get-StateColor -State $State) $msg } else { Write-Host $msg }
}

function Write-KV {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Console UI.')]
    param(
        [Parameter(Mandatory)][string]$Label,
        [object]$Value,
        [ValidateSet('Good', 'Warn', 'Bad', 'Neutral')][string]$State = 'Neutral',
        [switch]$Detail
    )
    Add-Finding -Setting $Label -Value $Value -State $State -Detail:$Detail
    if ($script:SilentConsole) { return }
    if ($Quiet -and $State -eq 'Neutral') { return }
    $displayValue = ConvertTo-SafeText -Value $Value
    if ([string]::IsNullOrWhiteSpace($displayValue)) { $displayValue = '(Not Set)' }
    $labelText = (ConvertTo-SafeText -Value $Label).TrimEnd(':') + ':'
    $pad = if ($script:LabelWidth -gt $labelText.Length) { ' ' * ($script:LabelWidth - $labelText.Length) } else { ' ' }
    $msg = '{0}{1}{2}' -f $labelText, $pad, $displayValue
    if ($script:UseColor) { Write-Host -ForegroundColor (Get-StateColor -State $State) $msg } else { Write-Host $msg }
}

function Write-Detail {
    param([Parameter(Mandatory)][string]$Detail)
    $parts = $Detail -split ': ', 2
    if ($parts.Count -eq 2) {
        Write-KV -Label ('  - ' + $parts[0]) -Value $parts[1] -State Neutral -Detail
    }
}

function Test-Admin {
    try {
        $current = [Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
        return $current.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch {
        Write-Verbose "Unable to determine elevation: $($_.Exception.Message)"
        return $false
    }
}

function Test-IsWindowsPlatform {
    if ($PSVersionTable.PSVersion.Major -lt 6) { return $true }
    return [bool]$IsWindows
}

function Get-RegistryValue {
    # Returns a registry key's properties, or $null when the key is missing/inaccessible (recorded as diagnostic).
    param([Parameter(Mandatory)][string]$Path, [string]$Area = 'Registry')
    try {
        if (-not (Test-Path -LiteralPath $Path -ErrorAction Stop)) { return $null }
        return Get-ItemProperty -LiteralPath $Path -ErrorAction Stop
    } catch {
        Add-Diagnostic -Area $Area -Message ("{0}: {1}" -f $Path, $_.Exception.Message)
        return $null
    }
}

function Get-LookupValue {
    # Bounds-safe lookup into arrays / hashtables keyed by Defender enum values.
    param([object]$Map, [object]$Key, [string]$Default = 'Unknown')
    if ($null -eq $Key -or $null -eq $Map) { return $Default }
    try {
        if ($Map -is [System.Collections.IDictionary]) {
            $intKey = 0
            if ([int]::TryParse([string]$Key, [ref]$intKey) -and $Map.ContainsKey($intKey)) { return [string]$Map[$intKey] }
            if ($Map.Contains($Key)) { return [string]$Map[$Key] }
            return ('{0} ({1})' -f $Default, $Key)
        }
        $items = @($Map)
        $index = 0
        if ([int]::TryParse(([string]$Key), [ref]$index) -and $index -ge 0 -and $index -lt $items.Count) { return [string]$items[$index] }
        return ('{0} ({1})' -f $Default, $Key)
    } catch {
        return ('{0} ({1})' -f $Default, $Key)
    }
}

function ConvertTo-AsrStateCode {
    # Normalizes ASR action values: 0=Not Enabled, 1=Enabled(Block), 2=Audit, 6=Warn
    param([object]$StateRaw)
    if ($null -eq $StateRaw) { return 0 }
    if ($StateRaw -is [string]) {
        switch ($StateRaw.Trim().ToLowerInvariant()) {
            '0' { return 0 }
            '1' { return 1 }
            '2' { return 2 }
            '6' { return 6 }
            'disabled' { return 0 }
            'not configured' { return 0 }
            'notconfigured' { return 0 }
            'not enabled' { return 0 }
            'enabled' { return 1 }
            'block' { return 1 }
            'audit' { return 2 }
            'auditmode' { return 2 }
            'warn' { return 6 }
            default {
                $parsed = 0
                if ([int]::TryParse($StateRaw.Trim(), [ref]$parsed)) { return $parsed }
                return 0
            }
        }
    }
    try { return [int]$StateRaw } catch { return 0 }
}

function Get-AsrRuleStatus {
    param([object]$Preference, [Parameter(Mandatory)][System.Collections.IDictionary]$RuleMap)
    $stateNames = @{ 0 = 'Not Enabled'; 1 = 'Enabled'; 2 = 'Audit'; 6 = 'Warn' }
    $precedence = @{ 1 = 4; 6 = 3; 2 = 2; 0 = 1 }
    $upperMap = @{}
    foreach ($k in $RuleMap.Keys) { $upperMap[([string]$k).ToUpperInvariant()] = $RuleMap[$k] }
    $ids = @(Get-SafeProperty -InputObject $Preference -Name 'AttackSurfaceReductionRules_Ids' -Default @())
    $actions = @(Get-SafeProperty -InputObject $Preference -Name 'AttackSurfaceReductionRules_Actions' -Default @())
    $asrMap = [ordered]@{}
    for ($i = 0; $i -lt $ids.Count; $i++) {
        $rawId = $ids[$i]
        if ([string]::IsNullOrWhiteSpace([string]$rawId)) { continue }
        $normId = ([string]$rawId -replace '[{}]', '').Trim().ToUpperInvariant()
        $stateRaw = if ($i -lt $actions.Count) { $actions[$i] } else { $null }
        $stateCode = ConvertTo-AsrStateCode -StateRaw $stateRaw
        $stateText = if ($stateNames.ContainsKey($stateCode)) { $stateNames[$stateCode] } else { "Unknown($stateCode)" }
        if ($asrMap.Contains($normId)) {
            $prev = $asrMap[$normId]
            $prevPrec = if ($precedence.ContainsKey([int]$prev.StateCode)) { $precedence[[int]$prev.StateCode] } else { 0 }
            $newPrec = if ($precedence.ContainsKey($stateCode)) { $precedence[$stateCode] } else { 0 }
            if ($newPrec -gt $prevPrec) {
                $prev.StateCode = $stateCode
                $prev.State = $stateText
            }
        } else {
            $name = if ($upperMap.ContainsKey($normId)) { $upperMap[$normId] } else { 'Unknown ASR rule' }
            $asrMap[$normId] = [PSCustomObject]@{ GUID = $normId; Name = $name; StateCode = $stateCode; State = $stateText }
        }
    }
    $configured = @($asrMap.Values)
    # Include known rules that are not configured so reports always list every rule.
    foreach ($k in @($upperMap.Keys | Sort-Object { $upperMap[$_] })) {
        if (-not $asrMap.Contains($k)) {
            $configured += [PSCustomObject]@{ GUID = $k; Name = $upperMap[$k]; StateCode = 0; State = 'Not Enabled' }
        }
    }
    return @($configured | Sort-Object Name)
}

function Get-ComplianceScore {
    # Scores core Defender protections plus ASR rules in Block mode.
    param([object]$Preference, [object]$ComputerStatus, [object[]]$AsrStatus)
    $good = 0
    $total = 0
    $checks = @(
        @{ Source = 'ComputerStatus'; Name = 'RealTimeProtectionEnabled' },
        @{ Source = 'ComputerStatus'; Name = 'BehaviorMonitorEnabled' },
        @{ Source = 'ComputerStatus'; Name = 'IoavProtectionEnabled' },
        @{ Source = 'Preference'; Name = 'EnableNetworkProtection' },
        @{ Source = 'Preference'; Name = 'PUAProtection' }
    )
    foreach ($c in $checks) {
        $src = if ($c.Source -eq 'Preference') { $Preference } else { $ComputerStatus }
        $value = Get-SafeProperty -InputObject $src -Name $c.Name
        if ($null -eq $value) { continue }
        $total++
        if ($c.Source -eq 'Preference') {
            if ([string]$value -eq '1' -or [string]$value -eq 'Enabled') { $good++ }
        } elseif ($value -eq $true -or [string]$value -eq 'True' -or [string]$value -eq 'Enabled' -or [string]$value -eq '1') {
            $good++
        }
    }
    $asr = @($AsrStatus | Where-Object { $null -ne $_ })
    if ($asr.Count -gt 0) {
        $good += @($asr | Where-Object { $_.StateCode -eq 1 }).Count
        $total += $asr.Count
    }
    $percent = if ($total -gt 0) { [math]::Round(($good / $total) * 100, 1) } else { 0 }
    $state = if ($percent -ge 80) { 'Good' } elseif ($percent -ge 60) { 'Warn' } else { 'Bad' }
    return [PSCustomObject]@{ Percent = $percent; Good = $good; Total = $total; State = $state }
}

function Get-LatestDefenderVersion {
    # Parses the Microsoft Defender update page HTML. Tolerant of attribute/case changes.
    param([string]$Html)
    $result = [ordered]@{ LatestSignature = $null; LatestEngine = $null; LatestPlatform = $null; LatestReleaseDate = $null }
    if ([string]::IsNullOrWhiteSpace($Html)) { return [PSCustomObject]$result }
    $patterns = [ordered]@{
        LatestSignature   = '(?is)<li>\s*Version:\s*<span[^>]*>(.*?)</span>'
        LatestEngine      = '(?is)<li>\s*Engine version:\s*<span[^>]*>(.*?)</span>'
        LatestPlatform    = '(?is)<li>\s*Platform version:\s*<span[^>]*>(.*?)</span>'
        LatestReleaseDate = '(?is)<li>\s*Released:\s*<span[^>]*>(.*?)</span>'
    }
    foreach ($key in @($patterns.Keys)) {
        $m = [regex]::Match($Html, $patterns[$key])
        if ($m.Success) {
            $value = [System.Net.WebUtility]::HtmlDecode(($m.Groups[1].Value -replace '<[^>]+>', '')).Trim()
            if ($value) { $result[$key] = $value }
        }
    }
    return [PSCustomObject]$result
}

function Resolve-ReportPath {
    param([string]$Path, [Parameter(Mandatory)][string]$DefaultName)
    $cwd = (Get-Location).ProviderPath
    if ([string]::IsNullOrWhiteSpace($Path)) { return (Join-Path -Path $cwd -ChildPath $DefaultName) }
    $full = $Path
    if (-not [System.IO.Path]::IsPathRooted($full)) { $full = Join-Path -Path $cwd -ChildPath $full }
    $isDir = (Test-Path -LiteralPath $full -PathType Container) -or $Path.EndsWith('\') -or $Path.EndsWith('/')
    if ($isDir) { $full = Join-Path -Path $full -ChildPath $DefaultName }
    $parent = Split-Path -Parent $full
    if ($parent -and -not (Test-Path -LiteralPath $parent -PathType Container)) {
        $null = New-Item -ItemType Directory -Path $parent -Force
    }
    return $full
}

function ConvertTo-ReportRow {
    # Flattens the result object into Section/Setting/Value/State rows for CSV and HTML.
    param([Parameter(Mandatory)][object]$Result)
    $rows = New-Object 'System.Collections.Generic.List[object]'
    $rows.Add([PSCustomObject]@{ Section = 'General'; Setting = 'ScriptVersion'; Value = $Result.ScriptVersion; State = 'Neutral' })
    $rows.Add([PSCustomObject]@{ Section = 'General'; Setting = 'Timestamp'; Value = (ConvertTo-DisplayText -Value $Result.Timestamp); State = 'Neutral' })
    $rows.Add([PSCustomObject]@{ Section = 'General'; Setting = 'ComputerName'; Value = $Result.ComputerName; State = 'Neutral' })
    $rows.Add([PSCustomObject]@{ Section = 'General'; Setting = 'IsAdministrator'; Value = $Result.IsAdministrator; State = 'Neutral' })
    foreach ($f in @($Result.Findings)) {
        if ($null -eq $f) { continue }
        $rows.Add([PSCustomObject]@{ Section = $f.Section; Setting = $f.Setting; Value = $f.Value; State = $f.State })
    }
    foreach ($d in @($Result.Diagnostics)) {
        if ($null -eq $d) { continue }
        $rows.Add([PSCustomObject]@{ Section = 'Diagnostics'; Setting = ('{0} / {1}' -f $d.Section, $d.Area); Value = $d.Message; State = 'Neutral' })
    }
    return $rows.ToArray()
}

function ConvertTo-HtmlReport {
    param([Parameter(Mandatory)][object]$Result)
    $sb = New-Object System.Text.StringBuilder
    $null = $sb.AppendLine('<!DOCTYPE html>')
    $null = $sb.AppendLine('<html lang="en"><head><meta charset="utf-8">')
    $null = $sb.AppendLine(('<title>Windows Defender Security Report - {0}</title>' -f (ConvertTo-HtmlSafe $Result.ComputerName)))
    $null = $sb.AppendLine(@'
<style>
    body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; margin: 20px; background-color: #f5f5f5; }
    .container { max-width: 1200px; margin: 0 auto; background-color: white; padding: 20px; border-radius: 8px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); }
    h1 { color: #0078d4; border-bottom: 2px solid #0078d4; padding-bottom: 10px; }
    h2 { color: #106ebe; margin-top: 30px; }
    table { border-collapse: collapse; width: 100%; margin: 10px 0; }
    th, td { border: 1px solid #ddd; padding: 8px; text-align: left; vertical-align: top; word-break: break-word; }
    th { background-color: #f8f9fa; }
    .good { color: #107c10; font-weight: 600; }
    .warn { color: #d83b01; font-weight: 600; }
    .bad { color: #a4262c; font-weight: 600; }
    .neutral { color: #605e5c; }
    .detail td:first-child { padding-left: 28px; }
</style>
'@)
    $null = $sb.AppendLine('</head><body><div class="container">')
    $null = $sb.AppendLine('<h1>Windows Defender Security Report</h1>')
    $null = $sb.AppendLine(('<p>Computer: {0}<br>Generated on: {1}<br>Script version: {2}<br>Run as administrator: {3}</p>' -f `
        (ConvertTo-HtmlSafe $Result.ComputerName), (ConvertTo-HtmlSafe (ConvertTo-DisplayText -Value $Result.Timestamp)),
        (ConvertTo-HtmlSafe $Result.ScriptVersion), (ConvertTo-HtmlSafe $Result.IsAdministrator)))
    $c = $Result.Compliance
    if ($null -ne $c) {
        $null = $sb.AppendLine(('<p class="{0}">Security compliance: {1}% ({2}/{3})</p>' -f `
            (ConvertTo-HtmlSafe ([string]$c.State).ToLowerInvariant()), (ConvertTo-HtmlSafe $c.Percent), (ConvertTo-HtmlSafe $c.Good), (ConvertTo-HtmlSafe $c.Total)))
    }

    $sections = [ordered]@{}
    foreach ($f in @($Result.Findings)) {
        if ($null -eq $f) { continue }
        if (-not $sections.Contains($f.Section)) { $sections[$f.Section] = New-Object 'System.Collections.Generic.List[object]' }
        $sections[$f.Section].Add($f)
    }
    foreach ($name in @($sections.Keys)) {
        $null = $sb.AppendLine(('<h2>{0}</h2><table><tr><th>Setting</th><th>Value</th><th>State</th></tr>' -f (ConvertTo-HtmlSafe $name)))
        foreach ($f in $sections[$name]) {
            $cls = ([string]$f.State).ToLowerInvariant()
            $rowCls = if ($f.Detail) { ' class="detail"' } else { '' }
            $null = $sb.AppendLine(('<tr{0}><td>{1}</td><td class="{2}">{3}</td><td>{4}</td></tr>' -f $rowCls,
                (ConvertTo-HtmlSafe $f.Setting), (ConvertTo-HtmlSafe $cls), (ConvertTo-HtmlSafe $f.Value), (ConvertTo-HtmlSafe $f.State)))
        }
        $null = $sb.AppendLine('</table>')
    }

    $versions = $Result.Versions
    if ($null -ne $versions) {
        $null = $sb.AppendLine('<h2>Version Summary</h2><table><tr><th>Item</th><th>Value</th></tr>')
        foreach ($p in $versions.PSObject.Properties) {
            $null = $sb.AppendLine(('<tr><td>{0}</td><td>{1}</td></tr>' -f (ConvertTo-HtmlSafe $p.Name), (ConvertTo-HtmlSafe $p.Value)))
        }
        $null = $sb.AppendLine('</table>')
    }

    $diag = @($Result.Diagnostics | Where-Object { $null -ne $_ })
    if ($diag.Count -gt 0) {
        $null = $sb.AppendLine('<h2>Diagnostics</h2><table><tr><th>Section</th><th>Area</th><th>Message</th></tr>')
        foreach ($d in $diag) {
            $null = $sb.AppendLine(('<tr><td>{0}</td><td>{1}</td><td>{2}</td></tr>' -f (ConvertTo-HtmlSafe $d.Section), (ConvertTo-HtmlSafe $d.Area), (ConvertTo-HtmlSafe $d.Message)))
        }
        $null = $sb.AppendLine('</table>')
    }
    $null = $sb.AppendLine('</div></body></html>')
    return $sb.ToString()
}

function Export-AuditResult {
    param([Parameter(Mandatory)][object]$Result, [Parameter(Mandatory)][string]$Mode, [string]$Path)
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    switch ($Mode) {
        'Json' {
            $target = Resolve-ReportPath -Path $Path -DefaultName 'defender-status.json'
            [System.IO.File]::WriteAllText($target, ($Result | ConvertTo-Json -Depth 6), $utf8Bom)
            Write-Info "JSON written to $target"
        }
        'Csv' {
            $target = Resolve-ReportPath -Path $Path -DefaultName "defender-report-$stamp.csv"
            $csv = @(ConvertTo-ReportRow -Result $Result | ConvertTo-Csv -NoTypeInformation)
            [System.IO.File]::WriteAllLines($target, [string[]]$csv, $utf8Bom)
            Write-Info "CSV written to $target"
        }
        'Html' {
            $target = Resolve-ReportPath -Path $Path -DefaultName "defender-report-$stamp.html"
            [System.IO.File]::WriteAllText($target, (ConvertTo-HtmlReport -Result $Result), $utf8Bom)
            Write-Info "HTML written to $target"
        }
        'Xml' {
            $target = Resolve-ReportPath -Path $Path -DefaultName "defender-report-$stamp.xml"
            $Result | Export-Clixml -LiteralPath $target
            Write-Info "XML written to $target"
        }
    }
}

#endregion

#region Main

function Invoke-DefenderAudit {
    $FastMode = [bool]$SkipSlowChecks
    $ScriptVersion = $script:ScriptVersion
    $isAdmin = Test-Admin
    if ($isAdmin) {
        Write-Info 'Session is running as administrator.' 'Green'
    } else {
        Write-Status -Label 'Elevation' -Value 'Session is NOT running as administrator. Some settings may be unavailable.' -State Warn
    }
    Write-Info "Script version $ScriptVersion starting`n"

    $AsrRuleMap = @{
        'BE9BA2D9-53EA-4CDC-84E5-9B1EEEE46550' = 'Block executable content from email client and webmail'
        'D4F940AB-401B-4EFC-AADC-AD5F3C50688A' = 'Block all Office applications from creating child processes'
        '3B576869-A4EC-4529-8536-B80A7769E899' = 'Block Office applications from creating executable content'
        '75668C1F-73B5-4CF0-BB93-3ECF5CB7CC84' = 'Block Office applications from injecting code into other processes'
        'D3E037E1-3EB8-44C8-A917-57927947596D' = 'Block JavaScript or VBScript from launching downloaded executable content'
        '5BEB7EFE-FD9A-4556-801D-275E5FFC04CC' = 'Block execution of potentially obfuscated scripts'
        '92E97FA1-2EDF-4476-BDD6-9DD0B4DDDC7B' = 'Block Win32 API calls from Office macros'
        '01443614-CD74-433A-B99E-2ECDC07BFC25' = 'Block executable files from running unless they meet criteria'
        'C1DB55AB-C21A-4637-BB3F-A12568109D35' = 'Use advanced protection against ransomware'
        '9E6C4E1F-7D60-472F-BA1A-A39EF669E4B2' = 'Block credential stealing from LSASS'
        'D1E49AAC-8F56-4280-B9BA-993A6D77406C' = 'Block process creations from PSExec and WMI'
        'B2B3F03D-6A65-4F7B-A9C7-1C7EF74A9BA4' = 'Block untrusted / unsigned processes from USB'
        '26190899-1602-49E8-8B27-EB1D0A1CE869' = 'Block Office communication app from creating child processes'
        '7674BA52-37EB-4A4F-A9A1-F0F9A1619A2C' = 'Block Adobe Reader from creating child processes'
        'E6DB77E5-3DF2-4CF1-B95A-636979351E5B' = 'Block persistence through WMI event subscription'
        'A8F5898E-1DC8-49A9-9878-85004B8A61E6' = 'Block Webshell creation for Servers'
        '56A863A9-875E-4185-98A7-B882C64B5CE5' = 'Block abuse of exploited vulnerable signed drivers'
        '33DDEDF1-C6E0-47CB-833E-DE6133960387' = 'Block rebooting machine in Safe Mode'
        'C0033C00-D16D-4114-A5A0-DC9B3A7D2CEB' = 'Block use of copied or impersonated system tools'
    }
    $asrStateNames = @{ 0 = 'Not Enabled'; 1 = 'Enabled'; 2 = 'Audit'; 6 = 'Warn' }

    $results = $null
    try { $results = Get-MpPreference -ErrorAction Stop } catch { Add-Diagnostic -Area 'Get-MpPreference' -Message $_.Exception.Message }

    Write-Section 'Attack Surface Reduction Rules'
    $AsrStatus = @(Get-AsrRuleStatus -Preference $results -RuleMap $AsrRuleMap)
    foreach ($rule in $AsrStatus) {
        $stateCat = switch ([int]$rule.StateCode) { 1 { 'Good' } 6 { 'Warn' } 2 { 'Warn' } default { 'Bad' } }
        Write-Status -Label $rule.Name -Value $rule.State -State $stateCat
    }

    Write-Section 'Defender Settings'
    $pua = Get-SafeProperty -InputObject $results -Name 'PUAProtection'
    $PUAState = if ([string]$pua -eq '1') { 'Good' } elseif ([string]$pua -eq '2') { 'Warn' } else { 'Bad' }
    Write-KV -Label 'Potentially Unwanted Application Protection' -Value (Get-LookupValue -Map $asrStateNames -Key $pua -Default 'Not Enabled') -State $PUAState

    $toggles = @(
        @{ Label = 'Scan archive files (.zip/.cab) for malware'; Name = 'DisableArchiveScanning' },
        @{ Label = 'Automatic Exclusions feature for server'; Name = 'DisableAutoExclusions' },
        @{ Label = 'Behavior Monitoring'; Name = 'DisableBehaviorMonitoring' },
        @{ Label = 'Block at first seen'; Name = 'DisableBlockAtFirstSeen' },
        @{ Label = 'Privacy mode (hide threat history to non-admins)'; Name = 'DisablePrivacyMode' }
    )
    foreach ($t in $toggles) {
        $raw = Get-SafeProperty -InputObject $results -Name $t.Name
        if ($null -eq $raw) { Write-KV -Label $t.Label -Value 'Unknown' -State Neutral; continue }
        $disabled = [bool]$raw
        Write-KV -Label $t.Label -Value $(if ($disabled) { 'Disabled' } else { 'Enabled' }) -State $(if ($disabled) { 'Bad' } else { 'Good' })
    }
    $uiLock = [bool](Get-SafeProperty -InputObject $results -Name 'UILockdown' -Default $false)
    Write-KV -Label 'UI Lockdown Mode' -Value $(if ($uiLock) { 'Enabled' } else { 'Disabled' }) -State Neutral
    $np = Get-SafeProperty -InputObject $results -Name 'EnableNetworkProtection'
    $npState = switch ([string]$np) { '1' { 'Good' } '2' { 'Warn' } default { 'Bad' } }
    Write-KV -Label 'Network protection' -Value (Get-LookupValue -Map @('Off', 'On', 'Audit') -Key $np) -State $npState
    Write-KV -Label 'Cmdlet throttle limit' -Value (Get-SafeProperty -InputObject $results -Name 'ThrottleLimit') -State Neutral
    Write-KV -Label 'Sample submission consent' -Value (Get-LookupValue -Map @('Always Prompt', 'Send Safe sample automatically', 'Never send', 'Send all samples automatically') -Key (Get-SafeProperty -InputObject $results -Name 'SubmitSamplesConsent')) -State Neutral
    Write-KV -Label 'Threat ID default actions (IDs)' -Value (@(Get-SafeProperty -InputObject $results -Name 'ThreatIDDefaultAction_Ids' -Default @()) -join ',') -State Neutral
    Write-KV -Label 'Threat ID default actions (Actions)' -Value (@(Get-SafeProperty -InputObject $results -Name 'ThreatIDDefaultAction_Actions' -Default @()) -join ',') -State Neutral

    Write-Section 'Scanning Settings'
    $scanToggles = @(
        @{ Label = 'Full scan catch up'; Name = 'DisableCatchupFullScan'; OffState = 'Bad' },
        @{ Label = 'Quick scan catch up'; Name = 'DisableCatchupQuickScan'; OffState = 'Bad' },
        @{ Label = 'Throttle CPU on idle scans'; Name = 'DisableCpuThrottleOnIdleScans'; OffState = 'Bad' },
        @{ Label = 'Email scanning'; Name = 'DisableEmailScanning'; OffState = 'Bad' },
        @{ Label = 'Exploit network protection'; Name = 'DisableIntrusionPreventionSystem'; OffState = 'Bad' },
        @{ Label = 'Downloaded files & attachments scan'; Name = 'DisableIOAVProtection'; OffState = 'Bad' },
        @{ Label = 'Real-time protection'; Name = 'DisableRealtimeMonitoring'; OffState = 'Bad' },
        @{ Label = 'Removable drive scanning (full scan)'; Name = 'DisableRemovableDriveScanning'; OffState = 'Bad' },
        @{ Label = 'Restore point scanning'; Name = 'DisableRestorePoint'; OffState = 'Bad' },
        @{ Label = 'Mapped network drives scan'; Name = 'DisableScanningMappedNetworkDrivesForFullScan'; OffState = 'Bad' },
        @{ Label = 'Network files scan (discouraged)'; Name = 'DisableScanningNetworkFiles'; OffState = 'Good'; OnState = 'Warn' },
        @{ Label = 'Script scanning'; Name = 'DisableScriptScanning'; OffState = 'Bad' }
    )
    foreach ($t in $scanToggles) {
        $raw = Get-SafeProperty -InputObject $results -Name $t.Name
        if ($null -eq $raw) { Write-KV -Label $t.Label -Value 'Unknown' -State Neutral; continue }
        $disabled = [bool]$raw
        $onState = if ($t.ContainsKey('OnState')) { $t.OnState } else { 'Good' }
        Write-KV -Label $t.Label -Value $(if ($disabled) { 'Disabled' } else { 'Enabled' }) -State $(if ($disabled) { $t.OffState } else { $onState })
    }
    Write-KV -Label 'Excluded extensions' -Value (@(Get-SafeProperty -InputObject $results -Name 'ExclusionExtension' -Default @()) -join ',') -State Neutral
    Write-KV -Label 'Excluded paths' -Value (@(Get-SafeProperty -InputObject $results -Name 'ExclusionPath' -Default @()) -join ';') -State Neutral
    Write-KV -Label 'Excluded processes' -Value (@(Get-SafeProperty -InputObject $results -Name 'ExclusionProcess' -Default @()) -join ',') -State Neutral
    Write-KV -Label 'MAPS membership' -Value (Get-LookupValue -Map @('Disabled', 'Basic Membership', 'Advanced Membership') -Key (Get-SafeProperty -InputObject $results -Name 'MAPSReporting')) -State Neutral
    Write-KV -Label 'Quarantine retention (days)' -Value (Get-SafeProperty -InputObject $results -Name 'QuarantinePurgeItemsAfterDelay') -State Neutral
    Write-KV -Label 'Randomize scheduled task times' -Value $(if ([bool](Get-SafeProperty -InputObject $results -Name 'RandomizeScheduleTaskTimes' -Default $false)) { 'Enabled' } else { 'Disabled' }) -State Neutral
    $weekday = @('Everyday', 'Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Never')
    Write-KV -Label 'Real-time scan direction' -Value (Get-LookupValue -Map @('Both', 'Incoming', 'Outgoing') -Key (Get-SafeProperty -InputObject $results -Name 'RealTimeScanDirection')) -State Neutral
    Write-KV -Label 'Remediation scheduled full scan day' -Value (Get-LookupValue -Map $weekday -Key (Get-SafeProperty -InputObject $results -Name 'RemediationScheduleDay')) -State Neutral
    Write-KV -Label 'Remediation scheduled scan time (mins after midnight)' -Value (Get-SafeProperty -InputObject $results -Name 'RemediationScheduleTime') -State Neutral
    Write-KV -Label 'Reporting additional action timeout (mins)' -Value (Get-SafeProperty -InputObject $results -Name 'ReportingAdditionalActionTimeOut') -State Neutral
    Write-KV -Label 'Reporting critical failure timeout (mins)' -Value (Get-SafeProperty -InputObject $results -Name 'ReportingCriticalFailureTimeOut') -State Neutral
    Write-KV -Label 'Reporting non-critical timeout (mins)' -Value (Get-SafeProperty -InputObject $results -Name 'ReportingNonCriticalTimeOut') -State Neutral
    Write-KV -Label 'Max CPU percent for scan' -Value (Get-SafeProperty -InputObject $results -Name 'ScanAvgCPULoadFactor') -State Neutral
    $idleOnly = [bool](Get-SafeProperty -InputObject $results -Name 'ScanOnlyIfIdleEnabled' -Default $false)
    Write-KV -Label 'Scheduled scan only if idle' -Value $(if ($idleOnly) { 'Enabled' } else { 'Disabled' }) -State $(if ($idleOnly) { 'Good' } else { 'Warn' })
    Write-KV -Label 'Scheduled scan type' -Value (Get-LookupValue -Map @('Quick scan', 'Full scan') -Key (Get-SafeProperty -InputObject $results -Name 'ScanParameters')) -State Neutral
    Write-KV -Label 'Scan history retention (days)' -Value (Get-SafeProperty -InputObject $results -Name 'ScanPurgeItemsAfterDelay') -State Neutral
    Write-KV -Label 'Scheduled scan day' -Value (Get-LookupValue -Map $weekday -Key (Get-SafeProperty -InputObject $results -Name 'ScanScheduleDay')) -State Neutral
    Write-KV -Label 'Scheduled quick scan time (mins after midnight)' -Value (Get-SafeProperty -InputObject $results -Name 'ScanScheduleQuickScanTime') -State Neutral
    Write-KV -Label 'Signature grace period (mins)' -Value (Get-SafeProperty -InputObject $results -Name 'SignatureAuGracePeriod') -State Neutral
    Write-KV -Label 'Definition update file share sources' -Value (@(Get-SafeProperty -InputObject $results -Name 'SignatureDefinitionUpdateFileSharesSources' -Default @()) -join ',') -State Neutral

    Write-Section 'Remediation Actions'
    $hta = @('NoAction', 'Clean', 'Quarantine', 'Remove', 'Allow', 'UserDefined', 'Block')
    $remediationvalue = @('Apply action based on SIU (default)', 'Clean the detected threat', 'Quarantine the detected threat', 'Remove the detected threat', 'Allow (not recommended)', 'User defined', 'Block the detected threat')
    foreach ($level in @('Low', 'Moderate', 'High', 'Severe', 'Unknown')) {
        $action = Get-SafeProperty -InputObject $results -Name ($level + 'ThreatDefaultAction')
        Write-KV -Label "$level threat default action" -Value ('{0} ({1})' -f (Get-LookupValue -Map $hta -Key $action), (Get-LookupValue -Map $remediationvalue -Key $action)) -State Neutral
    }

    Write-Section 'Update Settings'
    $noUpdStart = [bool](Get-SafeProperty -InputObject $results -Name 'SignatureDisableUpdateOnStartupWithoutEngine' -Default $false)
    Write-KV -Label 'Update on startup without engine' -Value $(if ($noUpdStart) { 'Disabled' } else { 'Enabled' }) -State $(if ($noUpdStart) { 'Bad' } else { 'Good' })
    Write-KV -Label 'Definition source fallback order' -Value (Get-SafeProperty -InputObject $results -Name 'SignatureFallbackOrder') -State Neutral
    Write-KV -Label 'Definition first grace period (mins)' -Value (Get-SafeProperty -InputObject $results -Name 'SignatureFirstAuGracePeriod') -State Neutral
    Write-KV -Label 'Definition update schedule day' -Value (Get-LookupValue -Map $weekday -Key (Get-SafeProperty -InputObject $results -Name 'SignatureScheduleDay')) -State Neutral
    Write-KV -Label 'Definition update schedule time (mins after midnight)' -Value (Get-SafeProperty -InputObject $results -Name 'SignatureScheduleTime') -State Neutral
    Write-KV -Label 'Definition catch-up interval (days)' -Value (Get-SafeProperty -InputObject $results -Name 'SignatureUpdateCatchupInterval') -State Neutral
    Write-KV -Label 'Definition update interval (hours)' -Value (Get-SafeProperty -InputObject $results -Name 'SignatureUpdateInterval') -State Neutral

    Write-Section 'Latest Signature / Engine Versions'
    # Reference: https://learn.microsoft.com/en-us/previous-versions/windows/desktop/defender/msft-mpcomputerstatus
    $localdefender = $null
    try { $localdefender = Get-MpComputerStatus -ErrorAction Stop } catch { Add-Diagnostic -Area 'Get-MpComputerStatus' -Message $_.Exception.Message }
    $latest = [PSCustomObject]@{ LatestSignature = $null; LatestEngine = $null; LatestPlatform = $null; LatestReleaseDate = $null }
    if (-not $SkipOnlineCheck) {
        try {
            Write-Info 'Querying Microsoft for latest signature versions...'
            $info = Invoke-WebRequest -Uri 'https://www.microsoft.com/en-us/wdsi/defenderupdates' -UseBasicParsing -TimeoutSec $TimeoutSeconds -ErrorAction Stop
            $latest = Get-LatestDefenderVersion -Html ([string]$info.Content)
            if (-not $latest.LatestSignature) { Add-Diagnostic -Area 'Online Version Lookup' -Message 'Latest signature version not found on the Microsoft update page.' }
        } catch {
            Add-Diagnostic -Area 'Online Version Lookup' -Message $_.Exception.Message
            Write-Status -Label 'Online Version Lookup' -Value "Failed: $($_.Exception.Message)" -State Warn
        }
    } else {
        Write-Info 'Skipping online version lookup (-SkipOnlineCheck)'
    }
    $versionChecks = @(
        @{ Label = 'Signature Version'; Local = (Get-SafeProperty -InputObject $localdefender -Name 'AntispywareSignatureVersion'); Latest = $latest.LatestSignature },
        @{ Label = 'Engine Version'; Local = (Get-SafeProperty -InputObject $localdefender -Name 'AMEngineVersion'); Latest = $latest.LatestEngine },
        @{ Label = 'Platform Version'; Local = (Get-SafeProperty -InputObject $localdefender -Name 'AMServiceVersion'); Latest = $latest.LatestPlatform }
    )
    foreach ($v in $versionChecks) {
        if ($v.Latest) {
            $st = if ([string]$v.Local -eq [string]$v.Latest) { 'Good' } else { 'Warn' }
            Write-Status -Label $v.Label -Value ('{0} (Latest: {1})' -f $v.Local, $v.Latest) -State $st
        } else {
            Write-Status -Label $v.Label -Value $v.Local
        }
    }
    if ($latest.LatestReleaseDate) { Write-Status -Label 'Latest Release Date' -Value $latest.LatestReleaseDate }
    Write-KV -Label 'Last signature update time' -Value (Get-SafeProperty -InputObject $localdefender -Name 'AntivirusSignatureLastUpdated') -State Neutral
    Write-KV -Label 'Anti-Malware mode' -Value (Get-SafeProperty -InputObject $localdefender -Name 'AMRunningMode') -State Neutral
    foreach ($s in @(
            @{ Label = 'Anti-Malware service enabled'; Name = 'AMServiceEnabled' },
            @{ Label = 'Anti-Spyware service enabled'; Name = 'AntispywareEnabled' },
            @{ Label = 'Anti-Virus service enabled'; Name = 'AntivirusEnabled' },
            @{ Label = 'Behavior monitoring enabled'; Name = 'BehaviorMonitorEnabled' },
            @{ Label = 'Download/attachment scanning enabled'; Name = 'IoavProtectionEnabled' },
            @{ Label = 'Tamper protection enabled'; Name = 'IsTamperProtected' },
            @{ Label = 'NRI engine enabled'; Name = 'NISEnabled' },
            @{ Label = 'On-access protection enabled'; Name = 'OnAccessProtectionEnabled' },
            @{ Label = 'Real-time protection enabled'; Name = 'RealTimeProtectionEnabled' })) {
        $val = Get-SafeProperty -InputObject $localdefender -Name $s.Name
        Write-KV -Label $s.Label -Value $val -State $(if ($val -eq $true) { 'Good' } elseif ($null -eq $val) { 'Neutral' } else { 'Bad' })
    }

    Write-Section 'Defender & Security Features'
    try {
        foreach ($fwProfile in @(Get-NetFirewallProfile -ErrorAction Stop)) {
            $enabled = [string]$fwProfile.Enabled -in @('True', '1')
            Write-KV -Label ('Firewall ({0})' -f $fwProfile.Name) -Value $(if ($enabled) { 'Enabled' } else { 'Disabled' }) -State $(if ($enabled) { 'Good' } else { 'Warn' })
        }
    } catch {
        Add-Diagnostic -Area 'Firewall' -Message $_.Exception.Message
        Write-KV -Label 'Firewall Status' -Value 'Unknown' -State Warn
    }

    # Exploit Protection
    $epStatus = 'Unknown'
    $epDetails = @()
    try {
        $epSettings = Get-ProcessMitigation -System -ErrorAction Stop
        $mitigations = @()
        if ([string](Get-SafeProperty -InputObject (Get-SafeProperty -InputObject $epSettings -Name 'DEP') -Name 'Enable') -eq 'ON') { $mitigations += 'DEP' }
        if ([string](Get-SafeProperty -InputObject (Get-SafeProperty -InputObject $epSettings -Name 'ASLR') -Name 'ForceRelocateImages') -eq 'ON') { $mitigations += 'ASLR' }
        if ([string](Get-SafeProperty -InputObject (Get-SafeProperty -InputObject $epSettings -Name 'CFG') -Name 'Enable') -eq 'ON') { $mitigations += 'CFG' }
        if ([string](Get-SafeProperty -InputObject (Get-SafeProperty -InputObject $epSettings -Name 'SEHOP') -Name 'Enable') -eq 'ON') { $mitigations += 'SEHOP' }
        if ([string](Get-SafeProperty -InputObject (Get-SafeProperty -InputObject $epSettings -Name 'Heap') -Name 'TerminateOnError') -eq 'ON') { $mitigations += 'Heap' }
        if ($mitigations.Count -gt 0) {
            $epStatus = 'Enabled'
            $epDetails += 'Mitigations: ' + ($mitigations -join ', ')
        } else {
            $epStatus = 'Limited'
            $epDetails += 'System: Basic protections only'
        }
    } catch {
        Add-Diagnostic -Area 'Exploit Protection (Get-ProcessMitigation)' -Message $_.Exception.Message
        $epReg = Get-RegistryValue -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\kernel' -Area 'Exploit Protection'
        $sehopRaw = Get-SafeProperty -InputObject $epReg -Name 'DisableExceptionChainValidation'
        if ($null -ne $sehopRaw) {
            $sehop = if ($sehopRaw -eq 0) { 'Enabled' } else { 'Disabled' }
            $epDetails += "SEHOP: $sehop"
            $epStatus = if ($sehop -eq 'Enabled') { 'Partial' } else { 'Limited' }
        }
    }
    $egReg = Get-RegistryValue -Path 'HKLM:\SOFTWARE\Microsoft\Windows Defender\Windows Defender Exploit Guard\Exploit Protection' -Area 'Exploit Protection'
    if ($null -ne $egReg) {
        $epDetails += 'Defender EG: Configured'
        if ($epStatus -eq 'Unknown') { $epStatus = 'Configured' }
    }
    $epState = switch ($epStatus) { 'Enabled' { 'Good' } 'Configured' { 'Good' } default { 'Warn' } }
    Write-KV -Label 'Exploit Protection' -Value $epStatus -State $epState
    foreach ($d in $epDetails) { Write-Detail -Detail $d }

    # Controlled Folder Access
    $cfa = Get-SafeProperty -InputObject $results -Name 'EnableControlledFolderAccess'
    $cfaDetails = @()
    if ($null -eq $cfa) {
        $cfaReg = Get-RegistryValue -Path 'HKLM:\SOFTWARE\Microsoft\Windows Defender\Windows Defender Exploit Guard\Controlled Folder Access' -Area 'Controlled Folder Access'
        $cfa = Get-SafeProperty -InputObject $cfaReg -Name 'EnableControlledFolderAccess'
        if ($null -ne $cfa) { $cfaDetails += 'Source: Registry' }
    }
    $cfaStatus = switch ([string]$cfa) { '1' { 'Enabled' } '2' { 'Audit Mode' } '3' { 'Block disk modification only' } '4' { 'Audit disk modification only' } default { 'Disabled' } }
    if ($cfaStatus -ne 'Disabled') {
        $folders = @(Get-SafeProperty -InputObject $results -Name 'ControlledFolderAccessProtectedFolders' -Default @() | Where-Object { $_ })
        $cfaDetails += if ($folders.Count -gt 0) { "Protected Folders: $($folders.Count)" } else { 'Protected Folders: Default system folders' }
        $apps = @(Get-SafeProperty -InputObject $results -Name 'ControlledFolderAccessAllowedApplications' -Default @() | Where-Object { $_ })
        if ($apps.Count -gt 0) { $cfaDetails += "Allowed Apps: $($apps.Count)" }
    }
    if ($null -ne (Get-RegistryValue -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows Defender\Windows Defender Exploit Guard\Controlled Folder Access' -Area 'Controlled Folder Access')) {
        $cfaDetails += 'Policy: Configured'
    }
    $cfaState = switch ($cfaStatus) { 'Enabled' { 'Good' } 'Block disk modification only' { 'Good' } default { 'Warn' } }
    Write-KV -Label 'Controlled Folder Access' -Value $cfaStatus -State $cfaState
    foreach ($d in $cfaDetails) { Write-Detail -Detail $d }

    # Ransomware Protection
    $ransomStatus = 'Disabled'
    $ransomDetails = @()
    if ($cfaStatus -ne 'Disabled') {
        $ransomStatus = $cfaStatus
        $ransomDetails += "Controlled Folder Access: $cfaStatus"
    }
    $ransomwareAsrRules = @('C1DB55AB-C21A-4637-BB3F-A12568109D35', '9E6C4E1F-7D60-472F-BA1A-A39EF669E4B2', 'D1E49AAC-8F56-4280-B9BA-993A6D77406C')
    $asrRansom = @($AsrStatus | Where-Object { $ransomwareAsrRules -contains $_.GUID -and $_.StateCode -eq 1 })
    if ($asrRansom.Count -gt 0) {
        $ransomDetails += "ASR Anti-Ransomware: $($asrRansom.Count) rules enabled"
        if ($ransomStatus -eq 'Disabled') { $ransomStatus = 'Partial (ASR Only)' }
    }
    if ($null -ne (Get-RegistryValue -Path 'HKCU:\SOFTWARE\Microsoft\OneDrive\Accounts' -Area 'Ransomware Protection')) {
        $ransomDetails += 'OneDrive: Files Restore available'
    }
    if ($null -ne (Get-RegistryValue -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsBackup' -Area 'Ransomware Protection')) {
        $ransomDetails += 'Windows Backup: Configured'
    }
    $fh = Get-RegistryValue -Path 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\FileHistory' -Area 'Ransomware Protection'
    if ((Get-SafeProperty -InputObject $fh -Name 'Enabled') -eq 1) { $ransomDetails += 'File History: Enabled' }
    if ($ransomStatus -eq 'Disabled' -and $ransomDetails.Count -gt 1) { $ransomStatus = 'Basic Protection' }
    $ransomState = switch ($ransomStatus) { 'Enabled' { 'Good' } 'Disabled' { 'Bad' } default { 'Warn' } }
    Write-KV -Label 'Ransomware Protection' -Value $ransomStatus -State $ransomState
    foreach ($d in $ransomDetails) { Write-Detail -Detail $d }

    # Cloud-delivered Protection
    $maps = Get-SafeProperty -InputObject $results -Name 'MAPSReporting'
    $cloudStatus = switch ([string]$maps) { '2' { 'Advanced' } '1' { 'Basic' } default { 'Disabled' } }
    $cloudDetails = @("MAPS Reporting: $cloudStatus")
    $blockLevel = Get-SafeProperty -InputObject $results -Name 'CloudBlockLevel'
    if ($null -ne $blockLevel) {
        $blockLevelText = switch ([string]$blockLevel) { '0' { 'Default' } '2' { 'High' } '4' { 'High+' } '6' { 'Zero Tolerance' } default { "Level $blockLevel" } }
        $cloudDetails += 'Block Level: ' + $blockLevelText
    }
    $timeout = Get-SafeProperty -InputObject $results -Name 'CloudExtendedTimeout' -Default 0
    if ($timeout -gt 0) { $cloudDetails += "Extended Timeout: ${timeout}s" }
    if (-not [bool](Get-SafeProperty -InputObject $results -Name 'DisableBlockAtFirstSeen' -Default $false)) { $cloudDetails += 'Block at First Seen: Enabled' }
    if ($cloudStatus -eq 'Disabled') {
        $cloudReg = Get-RegistryValue -Path 'HKLM:\SOFTWARE\Microsoft\Windows Defender\Spynet' -Area 'Cloud Protection'
        $spynet = Get-SafeProperty -InputObject $cloudReg -Name 'SpynetReporting'
        if ($null -ne $spynet -and $spynet -gt 0) {
            $cloudStatus = 'Basic (Registry)'
            $cloudDetails += 'Source: Registry configuration'
        }
    }
    $cloudState = if ($cloudStatus -eq 'Disabled') { 'Warn' } else { 'Good' }
    Write-KV -Label 'Cloud-delivered Protection' -Value $cloudStatus -State $cloudState
    foreach ($d in $cloudDetails) { Write-Detail -Detail $d }

    Write-KV -Label 'Automatic Sample Submission' -Value (Get-LookupValue -Map @('Always Prompt', 'Send Safe samples automatically', 'Never send', 'Send all samples automatically') -Key (Get-SafeProperty -InputObject $results -Name 'SubmitSamplesConsent')) -State Neutral
    $sigChannel = Get-SafeProperty -InputObject $results -Name 'SignatureUpdateChannel'
    $channelText = if ($null -eq $sigChannel) { '(Not Set)' } else { switch ([string]$sigChannel) { '0' { 'Broad' } '1' { 'Current' } '2' { 'Staged' } default { [string]$sigChannel } } }
    Write-KV -Label 'Security Intelligence Channel' -Value $channelText -State Neutral

    try {
        $threats = @(Get-MpThreatDetection -ErrorAction Stop | Sort-Object -Property InitialDetectionTime -Descending)
        foreach ($t in @($threats | Select-Object -First 5)) {
            $name = Get-SafeProperty -InputObject $t -Name 'ThreatID' -Default 'Unknown'
            try {
                $threatInfo = Get-MpThreat -ThreatID $t.ThreatID -ErrorAction Stop | Select-Object -First 1
                $tn = Get-SafeProperty -InputObject $threatInfo -Name 'ThreatName'
                if ($tn) { $name = $tn }
            } catch {
                Add-Diagnostic -Area 'Threat History (Get-MpThreat)' -Message $_.Exception.Message
            }
            $statusId = Get-SafeProperty -InputObject $t -Name 'ThreatStatusID'
            $statusText = switch ([string]$statusId) { '1' { 'Detected' } '2' { 'Cleaned' } '3' { 'Quarantined' } '4' { 'Removed' } '5' { 'Allowed' } '6' { 'Blocked' } default { "Status $statusId" } }
            Write-KV -Label ("Threat: {0}" -f $name) -Value $statusText -State $(if ([string]$statusId -in @('2', '3', '4', '6')) { 'Good' } else { 'Warn' })
        }
        $qCount = @($threats | Where-Object { [string](Get-SafeProperty -InputObject $_ -Name 'ThreatStatusID') -eq '3' }).Count
        Write-KV -Label 'Quarantine Items' -Value $qCount -State $(if ($qCount -gt 0) { 'Warn' } else { 'Good' })
    } catch {
        Add-Diagnostic -Area 'Threat History' -Message $_.Exception.Message
        Write-KV -Label 'Threat History' -Value 'Unavailable' -State Neutral
    }

    Write-Section 'Platform Security'
    $dg = Get-RegistryValue -Path 'HKLM:\System\CurrentControlSet\Control\DeviceGuard' -Area 'Device Guard'
    $dgEnabled = (Get-SafeProperty -InputObject $dg -Name 'EnableVirtualizationBasedSecurity') -eq 1
    Write-KV -Label 'Device Guard virtualization-based security' -Value $(if ($dgEnabled) { 'Enabled' } else { 'Disabled' }) -State $(if ($dgEnabled) { 'Good' } else { 'Warn' })

    $sbText = $null; $sbState = 'Warn'
    try {
        $sb = Confirm-SecureBootUEFI -ErrorAction Stop
        if ($sb -is [bool]) { $sbText = if ($sb) { 'On' } else { 'Off' } }
    } catch {
        Add-Diagnostic -Area 'Secure Boot (Confirm-SecureBootUEFI)' -Message $_.Exception.Message
        $sbReg = Get-RegistryValue -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\SecureBoot\State' -Area 'Secure Boot'
        $sbVal = Get-SafeProperty -InputObject $sbReg -Name 'UEFISecureBootEnabled'
        if ($null -ne $sbVal) { $sbText = if ($sbVal -eq 1) { 'On' } else { 'Off' } }
    }
    if ($sbText -eq 'On') { $sbState = 'Good' }
    Write-KV -Label 'Secure Boot state' -Value $sbText -State $sbState

    $biosMode = $null
    $fw = Get-RegistryValue -Path 'HKLM:\HARDWARE\DESCRIPTION\System' -Area 'BIOS Mode'
    $fwType = Get-SafeProperty -InputObject $fw -Name 'PEFirmwareType'
    if ($null -ne $fwType) {
        $biosMode = switch ([int]$fwType) { 1 { 'Legacy' } 2 { 'UEFI' } 3 { 'UEFI-CSM' } default { "Unknown ($fwType)" } }
    }
    if (-not $biosMode) {
        try {
            $cs = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
            $biosMode = if ((Get-SafeProperty -InputObject $cs -Name 'BootupState' -Default '') -match 'EFI|UEFI') { 'UEFI' } else { 'Unknown' }
        } catch {
            Add-Diagnostic -Area 'BIOS Mode' -Message $_.Exception.Message
            $biosMode = 'Unknown'
        }
    }
    Write-KV -Label 'BIOS Mode' -Value $biosMode -State Neutral

    $tpmPresent = $false
    $tpmSpec = $null
    try {
        $tpm = Get-Tpm -ErrorAction Stop
        if ($tpm) {
            $tpmPresent = [bool](Get-SafeProperty -InputObject $tpm -Name 'TpmPresent' -Default $false)
            $tpmSpec = Get-SafeProperty -InputObject $tpm -Name 'ManufacturerVersion'
        }
    } catch {
        Add-Diagnostic -Area 'TPM (Get-Tpm)' -Message $_.Exception.Message
    }
    if (-not $tpmPresent -or -not $tpmSpec) {
        try {
            $tpmWmi = Get-CimInstance -Namespace 'root\CIMV2\Security\MicrosoftTpm' -ClassName Win32_Tpm -ErrorAction Stop
            if ($tpmWmi) {
                if (-not $tpmPresent) {
                    $tpmPresent = [bool](Get-SafeProperty -InputObject $tpmWmi -Name 'IsEnabled_InitialValue' -Default $false) -or [bool](Get-SafeProperty -InputObject $tpmWmi -Name 'IsActivated_InitialValue' -Default $false)
                }
                if (-not $tpmSpec) { $tpmSpec = Get-SafeProperty -InputObject $tpmWmi -Name 'SpecVersion' }
            }
        } catch {
            Add-Diagnostic -Area 'TPM (CIM)' -Message $_.Exception.Message
        }
    }
    if ($tpmSpec -and [string]$tpmSpec -match '^(\d+\.\d+)') { $tpmSpec = $Matches[1] }

    $pcr7 = 'Binding Not Possible'
    $isUefi = ($biosMode -eq 'UEFI' -or $biosMode -eq 'UEFI-CSM')
    if ($isUefi -and $tpmPresent -and $sbText -eq 'On') { $pcr7 = 'Capable (UEFI, TPM and Secure Boot present)' }
    Write-KV -Label 'PCR7 Configuration' -Value $pcr7 -State Neutral

    Write-KV -Label 'TPM Present' -Value $tpmPresent -State $(if ($tpmPresent) { 'Good' } else { 'Warn' })
    Write-KV -Label 'TPM Spec Version' -Value $tpmSpec -State Neutral

    $tcgAvailable = $false
    if ($env:windir) {
        foreach ($p in @((Join-Path $env:windir 'Logs\MeasuredBoot'), (Join-Path $env:windir 'System32\Logs\MeasuredBoot'))) {
            try {
                if (Test-Path -LiteralPath $p) {
                    if (@(Get-ChildItem -LiteralPath $p -File -ErrorAction Stop | Where-Object { $_.Length -gt 0 }).Count -gt 0) { $tcgAvailable = $true; break }
                }
            } catch {
                Add-Diagnostic -Area 'TCG Log' -Message ("{0}: {1}" -f $p, $_.Exception.Message)
            }
        }
    }
    Write-KV -Label 'TCG Log Available' -Value $tcgAvailable -State $(if ($tcgAvailable) { 'Good' } else { 'Warn' })

    try {
        $bitlocker = Get-BitLockerVolume -MountPoint $env:SystemDrive -ErrorAction Stop
        $blStatus = [string](Get-SafeProperty -InputObject $bitlocker -Name 'ProtectionStatus' -Default 'Unknown')
        Write-KV -Label 'BitLocker Protection' -Value $blStatus -State $(switch ($blStatus) { 'On' { 'Good' } 'Off' { 'Warn' } default { 'Neutral' } })
        Write-KV -Label 'BitLocker Encryption Method' -Value (Get-SafeProperty -InputObject $bitlocker -Name 'EncryptionMethod') -State Neutral
    } catch {
        Add-Diagnostic -Area 'BitLocker' -Message $_.Exception.Message
        Write-KV -Label 'BitLocker Status' -Value 'Unknown' -State Warn
    }

    $helloReg = Get-RegistryValue -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Biometrics' -Area 'Windows Hello'
    $helloEnabled = if ((Get-SafeProperty -InputObject $helloReg -Name 'Enabled') -eq 0) { 'Disabled by policy' } else { 'Available' }
    Write-KV -Label 'Windows Hello' -Value $helloEnabled -State Neutral

    $hypervisorPresent = $null
    try {
        $cs = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
        $hypervisorPresent = [bool](Get-SafeProperty -InputObject $cs -Name 'HypervisorPresent' -Default $false)
    } catch {
        Add-Diagnostic -Area 'Hypervisor' -Message $_.Exception.Message
    }
    if ($FastMode) {
        Write-Info 'Skipping Hyper-V feature check due to -Fast/-SkipSlowChecks'
        Write-KV -Label 'Hyper-V Feature' -Value '(Skipped in Fast mode)' -State Neutral
    } else {
        $hyperVStateValue = $null
        try {
            $opt = Get-CimInstance -ClassName Win32_OptionalFeature -Filter "Name='Microsoft-Hyper-V-All'" -ErrorAction Stop
            if ($null -ne $opt) {
                $hyperVStateValue = switch ([int](Get-SafeProperty -InputObject $opt -Name 'InstallState' -Default 0)) { 1 { 'Enabled' } 2 { 'Disabled' } 3 { 'Absent' } default { 'Unknown' } }
            }
        } catch {
            Add-Diagnostic -Area 'Hyper-V (CIM)' -Message $_.Exception.Message
        }
        if ($null -eq $hyperVStateValue -and $isAdmin) {
            foreach ($fname in @('Microsoft-Hyper-V-All', 'Microsoft-Hyper-V')) {
                try {
                    $f = Get-WindowsOptionalFeature -Online -FeatureName $fname -ErrorAction Stop
                    if ($null -ne $f) { $hyperVStateValue = [string]$f.State; break }
                } catch {
                    Add-Diagnostic -Area "Hyper-V (DISM $fname)" -Message $_.Exception.Message
                }
            }
        }
        if ($null -eq $hyperVStateValue) {
            $hyperVStateValue = if ($isAdmin) { 'Not Applicable' } else { 'Unknown (try running as administrator)' }
        }
        if ($hypervisorPresent -eq $true -and $hyperVStateValue -notlike 'Enabled*') { $hyperVStateValue = 'Enabled (Hypervisor Present)' }
        Write-KV -Label 'Hyper-V Feature' -Value $hyperVStateValue -State $(if ($hyperVStateValue -like 'Enabled*') { 'Good' } elseif ($hyperVStateValue -eq 'Disabled') { 'Warn' } else { 'Neutral' })
    }
    if ($null -ne $hypervisorPresent) {
        Write-KV -Label 'Hypervisor Present' -Value $(if ($hypervisorPresent) { 'Yes' } else { 'No' }) -State $(if ($hypervisorPresent) { 'Good' } else { 'Neutral' })
    } else {
        Write-KV -Label 'Hypervisor Present' -Value 'Unknown' -State Neutral
    }

    if ($FastMode) {
        Write-Info 'Skipping Windows Update history due to -Fast/-SkipSlowChecks'
        Write-KV -Label 'Last Update Installed' -Value '(Skipped in Fast mode)' -State Neutral
        Write-KV -Label 'Last Update KB' -Value '(Skipped in Fast mode)' -State Neutral
    } else {
        try {
            $wu = Get-HotFix -ErrorAction Stop | Where-Object { $null -ne $_.InstalledOn } | Sort-Object -Property InstalledOn -Descending | Select-Object -First 1
            Write-KV -Label 'Last Update Installed' -Value (Get-SafeProperty -InputObject $wu -Name 'InstalledOn') -State Neutral
            Write-KV -Label 'Last Update KB' -Value (Get-SafeProperty -InputObject $wu -Name 'HotFixID') -State Neutral
        } catch {
            Add-Diagnostic -Area 'Windows Update' -Message $_.Exception.Message
            Write-KV -Label 'Windows Update Status' -Value 'Unknown' -State Warn
        }
    }

    $uac = Get-RegistryValue -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -Area 'UAC'
    $uacRaw = Get-SafeProperty -InputObject $uac -Name 'ConsentPromptBehaviorAdmin'
    if ($null -ne $uacRaw) {
        $uacLevel = switch ([int]$uacRaw) {
            0 { 'Never notify' } 1 { 'Prompt for credentials on secure desktop' } 2 { 'Prompt for consent on secure desktop' }
            3 { 'Prompt for credentials' } 4 { 'Prompt for consent' } 5 { 'Prompt for consent for non-Windows binaries' } default { 'Unknown' }
        }
        $uacOn = (Get-SafeProperty -InputObject $uac -Name 'EnableLUA' -Default 1) -eq 1
        if (-not $uacOn) { $uacLevel = 'Disabled (EnableLUA = 0)' }
        Write-KV -Label 'UAC Level' -Value $uacLevel -State $(if ($uacOn -and [int]$uacRaw -ge 2) { 'Good' } else { 'Warn' })
    } else {
        Write-KV -Label 'UAC Level' -Value 'Unknown' -State Warn
    }

    try {
        $localAdmins = @(Get-LocalGroupMember -SID 'S-1-5-32-544' -ErrorAction Stop | Where-Object { $_.ObjectClass -eq 'User' -and $_.PrincipalSource -eq 'Local' })
        Write-KV -Label 'Local Admin Accounts' -Value $localAdmins.Count -State $(if ($localAdmins.Count -gt 2) { 'Warn' } else { 'Good' })
    } catch {
        Add-Diagnostic -Area 'Local Administrators' -Message $_.Exception.Message
        Write-KV -Label 'Local Admin Accounts' -Value 'Unknown' -State Warn
    }

    $rdp = Get-RegistryValue -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\Terminal Server' -Area 'Remote Desktop'
    $deny = Get-SafeProperty -InputObject $rdp -Name 'fDenyTSConnections'
    if ($null -ne $deny) {
        Write-KV -Label 'Remote Desktop' -Value $(if ($deny -eq 0) { 'Enabled' } else { 'Disabled' }) -State $(if ($deny -eq 0) { 'Warn' } else { 'Good' })
    } else {
        Write-KV -Label 'Remote Desktop' -Value 'Unknown' -State Warn
    }

    Write-Section 'Network Shares (non-admin)'
    if ($FastMode) {
        Write-Info 'Skipping SMB share enumeration due to -Fast/-SkipSlowChecks'
        Write-KV -Label 'Network Shares (non-admin)' -Value '(Skipped in Fast mode)' -State Neutral
    } else {
        try {
            $shares = @(Get-SmbShare -ErrorAction Stop | Where-Object { $_.Name -notin @('IPC$', 'ADMIN$') -and $_.Name -notmatch '^[A-Z]\$$' })
            Write-KV -Label 'Network Shares (non-admin)' -Value $shares.Count -State $(if ($shares.Count -gt 0) { 'Warn' } else { 'Good' })
            foreach ($s in $shares) { Write-Detail -Detail ("{0}: {1}" -f $s.Name, $s.Path) }
        } catch {
            Add-Diagnostic -Area 'SMB Shares' -Message $_.Exception.Message
            Write-KV -Label 'Network Shares' -Value 'Unknown' -State Warn
        }
    }

    Write-Section 'Advanced Defender Features'
    $mdeReg = Get-RegistryValue -Path 'HKLM:\SOFTWARE\Microsoft\Windows Advanced Threat Protection\Status' -Area 'Defender for Endpoint'
    $onboardingState = Get-SafeProperty -InputObject $mdeReg -Name 'OnboardingState'

    $edrBlock = $null
    $edrRaw = Get-SafeProperty -InputObject $localdefender -Name 'EDRInBlockMode'
    if ($null -ne $edrRaw) { $edrBlock = [bool]$edrRaw }
    if ($null -eq $edrBlock) {
        $edrReg = Get-SafeProperty -InputObject $mdeReg -Name 'EDRInBlockMode'
        if ($null -ne $edrReg) { $edrBlock = [bool]$edrReg }
    }
    if ($null -eq $edrBlock) {
        $mdeOnboard = if ($onboardingState -eq 1) { 'Yes' } else { 'No' }
        Write-KV -Label 'EDR in Block Mode' -Value "Unknown (MDE Onboarded: $mdeOnboard)" -State Neutral
    } else {
        Write-KV -Label 'EDR in Block Mode' -Value $(if ($edrBlock) { 'Enabled' } else { 'Disabled' }) -State $(if ($edrBlock) { 'Good' } else { 'Warn' })
    }

    $tp = $null
    $tpRaw = Get-SafeProperty -InputObject $localdefender -Name 'IsTamperProtected'
    if ($null -ne $tpRaw) { $tp = [bool]$tpRaw }
    $featuresReg = Get-RegistryValue -Path 'HKLM:\SOFTWARE\Microsoft\Windows Defender\Features' -Area 'Tamper Protection'
    if ($null -eq $tp) {
        $tpReg = Get-SafeProperty -InputObject $featuresReg -Name 'TamperProtection'
        if ($null -ne $tpReg) { $tp = ([int]$tpReg -eq 5 -or [int]$tpReg -eq 1) }
    }
    if ($null -eq $tp) {
        $tpReg2 = Get-SafeProperty -InputObject (Get-RegistryValue -Path 'HKLM:\SOFTWARE\Microsoft\Windows Defender\Real-Time Protection' -Area 'Tamper Protection') -Name 'TamperProtection'
        if ($null -ne $tpReg2) { $tp = ([int]$tpReg2 -eq 1) }
    }
    if ($null -ne $tp) {
        Write-KV -Label 'Tamper Protection' -Value $(if ($tp) { 'Enabled' } else { 'Disabled' }) -State $(if ($tp) { 'Good' } else { 'Warn' })
    } elseif ((Get-SafeProperty -InputObject $featuresReg -Name 'TamperProtectionSource') -eq 1) {
        Write-KV -Label 'Tamper Protection' -Value 'Cloud Managed (Status Unknown)' -State Neutral
    } else {
        Write-KV -Label 'Tamper Protection' -Value 'Unknown (Check Windows Security)' -State Warn
    }

    $dhaStatus = 'Not Available'
    $dhaDetails = @()
    $dhaService = Get-RegistryValue -Path 'HKLM:\SYSTEM\CurrentControlSet\Services\DeviceHealthAttestation' -Area 'Device Health Attestation'
    $dhaStart = Get-SafeProperty -InputObject $dhaService -Name 'Start'
    if ($null -ne $dhaStart) {
        $dhaStartText = switch ([int]$dhaStart) { 0 { 'Boot' } 1 { 'System' } 2 { 'Automatic' } 3 { 'Manual' } 4 { 'Disabled' } default { "Unknown($dhaStart)" } }
        $dhaDetails += 'Service: ' + $dhaStartText
        if ([int]$dhaStart -le 2) { $dhaStatus = 'Available' }
    }
    try {
        $dhaSvc = Get-Service -Name 'DeviceHealthAttestationService' -ErrorAction SilentlyContinue
        if ($dhaSvc) {
            $dhaDetails += "Status: $($dhaSvc.Status)"
            if ($dhaSvc.Status -eq 'Running' -or $dhaSvc.StartType -eq 'Automatic') { $dhaStatus = 'Available' }
        }
    } catch {
        Add-Diagnostic -Area 'Device Health Attestation (service)' -Message $_.Exception.Message
    }
    $dhaReg = Get-RegistryValue -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\DeviceHealthAttestation' -Area 'Device Health Attestation'
    if ($null -ne $dhaReg) {
        $dhaDetails += 'Registry: Configured'
        if ((Get-SafeProperty -InputObject $dhaReg -Name 'Enabled') -eq 1) { $dhaStatus = 'Available' }
    }
    $dhaPol = Get-RegistryValue -Path 'HKLM:\SOFTWARE\Policies\Microsoft\DeviceHealthAttestation' -Area 'Device Health Attestation'
    if ($null -ne $dhaPol) {
        $dhaDetails += 'Policy: Configured'
        if ((Get-SafeProperty -InputObject $dhaPol -Name 'EnableDeviceHealthAttestation') -eq 1) { $dhaStatus = 'Available' }
    }
    if (-not $tpmPresent -and $dhaStatus -eq 'Available') { $dhaStatus = 'Not Available (No TPM)' }
    Write-KV -Label 'Device Health Attestation' -Value $dhaStatus -State $(switch ($dhaStatus) { 'Available' { 'Good' } 'Not Available (No TPM)' { 'Warn' } default { 'Neutral' } })
    foreach ($d in $dhaDetails) { Write-Detail -Detail $d }

    $mdeStatus = 'Not Onboarded'
    $mdeDetails = @()
    if ($null -ne $onboardingState) {
        $mdeDetails += "OnboardingState: $onboardingState"
        if ($onboardingState -eq 1) {
            $mdeStatus = 'Onboarded'
            $lastConnected = Get-SafeProperty -InputObject $mdeReg -Name 'LastConnected'
            if ($lastConnected) {
                try { $mdeDetails += 'Last Connected: ' + [DateTime]::FromFileTime([int64]$lastConnected).ToString('yyyy-MM-dd HH:mm') }
                catch { $mdeDetails += "Last Connected: $lastConnected" }
            }
            $orgId = [string](Get-SafeProperty -InputObject $mdeReg -Name 'OrgId' -Default '')
            if ($orgId) { $mdeDetails += 'OrgId: ' + $orgId.Substring(0, [Math]::Min(8, $orgId.Length)) + '...' }
        }
    }
    $senseVer = Get-SafeProperty -InputObject $mdeReg -Name 'SenseVersion'
    if ($senseVer) { $mdeDetails += "Version: $senseVer" }
    try {
        $senseService = Get-Service -Name 'Sense' -ErrorAction SilentlyContinue
        if ($senseService) {
            $mdeDetails += "Sense Service: $($senseService.Status)"
            if ($senseService.Status -eq 'Running' -and $mdeStatus -eq 'Not Onboarded') { $mdeStatus = 'Service Running (Check Onboarding)' }
        } else {
            $mdeDetails += 'Sense Service: Not Installed'
        }
    } catch {
        Add-Diagnostic -Area 'Defender for Endpoint (Sense)' -Message $_.Exception.Message
    }
    try {
        $wdFilter = Get-Service -Name 'WdFilter' -ErrorAction SilentlyContinue
        if ($wdFilter -and $wdFilter.Status -eq 'Running') { $mdeDetails += 'WdFilter: Running' }
    } catch {
        Add-Diagnostic -Area 'Defender for Endpoint (WdFilter)' -Message $_.Exception.Message
    }
    Write-KV -Label 'Defender for Endpoint' -Value $mdeStatus -State $(switch ($mdeStatus) { 'Onboarded' { 'Good' } 'Service Running (Check Onboarding)' { 'Warn' } default { 'Neutral' } })
    if ($mdeStatus -eq 'Onboarded') {
        foreach ($d in $mdeDetails) { Write-Detail -Detail $d }
    } else {
        $keyDetails = @($mdeDetails | Where-Object { $_ -match '^(Sense Service|OnboardingState):' } | Select-Object -First 2)
        if ($keyDetails.Count -gt 0) { Write-KV -Label '  - Details' -Value ($keyDetails -join ', ') -State Neutral -Detail }
    }

    $deviceGuardCim = $null
    try { $deviceGuardCim = Get-CimInstance -Namespace 'root\Microsoft\Windows\DeviceGuard' -ClassName Win32_DeviceGuard -ErrorAction Stop }
    catch { Add-Diagnostic -Area 'Credential Guard (Win32_DeviceGuard)' -Message $_.Exception.Message }
    $running = @(Get-SafeProperty -InputObject $deviceGuardCim -Name 'SecurityServicesRunning' -Default @())
    $configured = @(Get-SafeProperty -InputObject $deviceGuardCim -Name 'SecurityServicesConfigured' -Default @())
    $lsaReg = Get-RegistryValue -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\Lsa' -Area 'Credential Guard'
    $lsaCfg = Get-SafeProperty -InputObject $lsaReg -Name 'LsaCfgFlags'
    $cgConfigured = ($configured -contains 1) -or ($null -ne $lsaCfg -and [int]$lsaCfg -gt 0)
    if ($running -contains 1) {
        $cgResult = 'Running'
        Write-KV -Label 'Credential Guard' -Value $cgResult -State Good
    } elseif ($cgConfigured -and $dgEnabled) {
        $cgResult = 'Configured (Not Running)'
        Write-KV -Label 'Credential Guard' -Value $cgResult -State Warn
    } elseif ($cgConfigured) {
        $cgResult = 'Configured (VBS Disabled)'
        Write-KV -Label 'Credential Guard' -Value $cgResult -State Warn
    } elseif ($dgEnabled) {
        $cgResult = 'VBS Enabled (CG Not Configured)'
        Write-KV -Label 'Credential Guard' -Value $cgResult -State Warn
    } else {
        $cgResult = 'Not Configured'
        Write-KV -Label 'Credential Guard' -Value $cgResult -State Neutral
    }

    Write-Section 'Report Summary'
    $compliance = Get-ComplianceScore -Preference $results -ComputerStatus $localdefender -AsrStatus $AsrStatus
    Write-KV -Label 'Security Compliance' -Value ('{0}% ({1}/{2})' -f $compliance.Percent, $compliance.Good, $compliance.Total) -State $compliance.State
    Write-KV -Label 'Report Generated' -Value (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') -State Neutral
    if ($script:Diagnostics.Count -gt 0) {
        Write-KV -Label 'Diagnostics recorded' -Value ('{0} (use -Verbose to see details)' -f $script:Diagnostics.Count) -State Neutral
    }

    Write-Section 'Script Information'
    Write-Info "CIAOPS Windows Security Audit script version $ScriptVersion"
    Write-Info "`nScript Finished"

    $dgOut = $null
    if ($null -ne $dg) {
        $dgOut = [PSCustomObject]@{
            EnableVirtualizationBasedSecurity = Get-SafeProperty -InputObject $dg -Name 'EnableVirtualizationBasedSecurity'
            RequirePlatformSecurityFeatures   = Get-SafeProperty -InputObject $dg -Name 'RequirePlatformSecurityFeatures'
            Locked                            = Get-SafeProperty -InputObject $dg -Name 'Locked'
        }
    }
    return [PSCustomObject]@{
        ScriptVersion   = $ScriptVersion
        Timestamp       = (Get-Date)
        ComputerName    = [string]$env:COMPUTERNAME
        IsAdministrator = $isAdmin
        ASR             = $AsrStatus
        Findings        = $script:Findings.ToArray()
        Compliance      = $compliance
        Diagnostics     = $script:Diagnostics.ToArray()
        Preferences     = $(if ($IncludeRaw) { $results } else { $null })
        ComputerStatus  = $(if ($IncludeRaw) { $localdefender } else { $null })
        Versions        = [PSCustomObject]@{
            LocalSignature    = Get-SafeProperty -InputObject $localdefender -Name 'AntispywareSignatureVersion'
            LatestSignature   = $latest.LatestSignature
            LocalEngine       = Get-SafeProperty -InputObject $localdefender -Name 'AMEngineVersion'
            LatestEngine      = $latest.LatestEngine
            LocalPlatform     = Get-SafeProperty -InputObject $localdefender -Name 'AMServiceVersion'
            LatestPlatform    = $latest.LatestPlatform
            LatestReleaseDate = $latest.LatestReleaseDate
        }
        DeviceGuard     = $dgOut
        CredentialGuard = [PSCustomObject]@{
            Status                     = $cgResult
            SecurityServicesConfigured = ($configured -join ',')
            SecurityServicesRunning    = ($running -join ',')
            LsaCfgFlags                = $lsaCfg
        }
    }
}

# When dot-sourced (for testing) define functions only.
if ($MyInvocation.InvocationName -eq '.') { return }

$script:UseColor = ($OutputMode -eq 'Console') -and (Test-ConsoleColor)
$script:SilentConsole = $OutputMode -eq 'Object'

if (-not (Test-IsWindowsPlatform)) {
    Write-Error 'win10-def-get.ps1 audits Microsoft Defender on Windows and must be run on Windows 10/11 or Windows Server.' -Category NotImplemented
    return
}

$ResultObject = Invoke-DefenderAudit

switch ($OutputMode) {
    'Object' { $ResultObject }
    'Json' { Export-AuditResult -Result $ResultObject -Mode 'Json' -Path $OutputPath; $ResultObject }
    { $_ -in @('Csv', 'Html', 'Xml') } { Export-AuditResult -Result $ResultObject -Mode $OutputMode -Path $OutputPath }
}
if ($PassThru -and $OutputMode -notin @('Object', 'Json')) { $ResultObject }

#endregion
