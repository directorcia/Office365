<#
.SYNOPSIS
    Check Exchange Online Mail Flow settings against ASD Blueprint requirements.

.DESCRIPTION
    Validates Exchange Online Mail Flow configuration against the Australian Signals
    Directorate (ASD) Blueprint for Secure Cloud requirements. Checks 13 organization
    and transport configuration settings covering plus addressing, alias sending,
    SMTP client authentication, legacy TLS clients, reply-all storm protection,
    and cloud-based message recall.

    Reference: https://blueprint.asd.gov.au/configuration/exchange-online/settings/mail-flow/

.EXAMPLE
    .\asd-mailflow-get.ps1

    Connects to Exchange Online, downloads the latest ASD baseline from GitHub,
    checks mail flow settings, generates an HTML report in the parent directory,
    and opens it in the default browser.

.EXAMPLE
    .\asd-mailflow-get.ps1 -ExportToCSV -NoBrowser

    Runs the compliance check without opening a browser and exports both HTML and CSV reports.

.EXAMPLE
    .\asd-mailflow-get.ps1 -BaselinePath "C:\Baselines\prod-mailflow.json" -HTMLPath "C:\Reports\mailflow.html" -PassThru

    Uses a custom baseline JSON file, writes the HTML report to a custom path,
    and returns the check result objects on the pipeline.

.EXAMPLE
    .\asd-mailflow-get.ps1 -DetailedLogging -LogPath "C:\Logs\custom-log.log"

    Runs the check with detailed logging written to a custom log file location.

.NOTES
    Author: CIAOPS
    Date: 18-12-2026
    Version: 2.0

    Requirements:
    - ExchangeOnlineManagement PowerShell module
    - Exchange Online read permissions (Exchange Administrator, Global Administrator,
      Global Reader, View-Only Organization Management, or Compliance Administrator)
    - Internet connection (to download baseline from GitHub by default)

    Baseline Sources (in order of precedence):
    1. Custom path or URL specified via -BaselinePath
    2. GitHub (default): https://raw.githubusercontent.com/directorcia/bp/main/ASD/Exchange-Online/Settings/mailflow.json
    3. Built-in ASD Blueprint defaults (fallback if GitHub unavailable)

.LINK
    https://github.com/directorcia/Office365/wiki/ASD-Mail-Flow-Configuration-Check

.LINK
    https://github.com/directorcia/Office365/blob/master/asd-mailflow-get.ps1

.LINK
    https://github.com/directorcia/bp/wiki/Exchange-Online-Mail-Flow-Security-Controls

.LINK
    https://blueprint.asd.gov.au/configuration/exchange-online/settings/mail-flow/
#>

#Requires -Modules ExchangeOnlineManagement

[CmdletBinding()]
param(
    [Parameter(HelpMessage = "Export compliance check results to CSV")]
    [switch]$ExportToCSV,

    [Parameter(HelpMessage = "Path for CSV export. Defaults to parent directory with timestamp")]
    [string]$CSVPath,

    [Parameter(HelpMessage = "Path for HTML report. Defaults to parent directory with timestamp")]
    [string]$HTMLPath,

    [Parameter(HelpMessage = "Path or URL to baseline JSON file. Defaults to GitHub URL for latest ASD Blueprint settings")]
    [string]$BaselinePath,

    [Parameter(HelpMessage = "Enable detailed logging to file")]
    [switch]$DetailedLogging,

    [Parameter(HelpMessage = "Path to log file. Defaults to parent directory with timestamp")]
    [string]$LogPath,

    [Parameter(HelpMessage = "Do not automatically open the HTML report in the default browser")]
    [switch]$NoBrowser,

    [Parameter(HelpMessage = "Return check result objects to the pipeline")]
    [switch]$PassThru
)

Set-StrictMode -Version 3.0

# Get script and parent directory paths
$scriptPath = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Definition }
$parentPath = Split-Path -Parent $scriptPath
if ([string]::IsNullOrWhiteSpace($parentPath)) {
    $parentPath = $scriptPath
}
$runTimestamp = Get-Date -Format 'yyyyMMdd-HHmmss'

# Default GitHub URL for baseline settings
$defaultGitHubURL = "https://raw.githubusercontent.com/directorcia/bp/main/ASD/Exchange-Online/Settings/mailflow.json"

if (-not $CSVPath) {
    $CSVPath = Join-Path $parentPath "asd-mailflow-get-$runTimestamp.csv"
}

if (-not $HTMLPath) {
    $HTMLPath = Join-Path $parentPath "asd-mailflow-get-$runTimestamp.html"
}

if ($DetailedLogging -and -not $LogPath) {
    $LogPath = Join-Path $parentPath "asd-mailflow-get-$runTimestamp.log"
}

if (-not $BaselinePath) {
    $BaselinePath = $defaultGitHubURL
}

# Script-scope variables for tracking state
$script:BaselinePath = $BaselinePath
$script:baselineLoaded = $false
$script:HTMLPath = $HTMLPath
$script:LogPath = $LogPath
$script:DetailedLogging = [bool]$DetailedLogging
$script:CachedOrgConfig = $null

$scriptVersion = "2.0"
$scriptName = "ASD Mail Flow Settings Check"

function Write-ConsoleLine {
    param(
        [AllowEmptyString()]
        [string]$Message = ""
    )

    Write-Information -MessageData $Message -InformationAction Continue
}

function Initialize-OutputDirectory {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,
        [Parameter(Mandatory = $true)]
        [string]$Purpose
    )

    $directory = Split-Path -Parent $Path
    if ([string]::IsNullOrWhiteSpace($directory)) {
        return
    }

    if (-not (Test-Path -Path $directory)) {
        New-Item -Path $directory -ItemType Directory -Force -ErrorAction Stop | Out-Null
        Write-ConsoleLine "Created $Purpose directory: $directory"
    }
}

function Write-ScriptLog {
    param(
        [string]$Message,
        [string]$Level = "INFO"
    )

    if ($script:DetailedLogging -and $script:LogPath) {
        try {
            $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
            $logEntry = "[$timestamp] [$Level] $Message"
            Add-Content -Path $script:LogPath -Value $logEntry -ErrorAction Stop
        }
        catch {
            Write-Warning "Failed to write to log file: $($_.Exception.Message)"
        }
    }
}

function Write-ColorOutput {
    param(
        [string]$Message,
        [string]$Type = "Info"
    )

    $logLevel = switch ($Type) {
        "Success" { "INFO" }
        "Warning" { "WARN" }
        "Error"   { "ERROR" }
        "Info"    { "INFO" }
        default   { "INFO" }
    }

    Write-ScriptLog -Message $Message -Level $logLevel
    Write-ConsoleLine -Message $Message
}

function Get-BaselineValue {
    param(
        [object]$Parent,
        [string]$Property,
        [object]$Default
    )

    if ($null -eq $Parent) { return $Default }
    try {
        $prop = $Parent.PSObject.Properties[$Property]
        if ($null -eq $prop -or $null -eq $prop.Value) { return $Default }
        return $prop.Value
    }
    catch {
        return $Default
    }
}

function ConvertTo-RecallAgeDay {
    param(
        [object]$Value
    )

    if ($null -eq $Value) {
        return 0
    }

    if ($Value -is [TimeSpan]) {
        return [int]$Value.Days
    }

    if ($Value.PSObject.Properties['Days'] -and $null -ne $Value.Days) {
        return [int]$Value.Days
    }

    $text = $Value.ToString().Trim()
    if ([string]::IsNullOrWhiteSpace($text)) {
        return 0
    }

    $parsed = [TimeSpan]::Zero
    if ([TimeSpan]::TryParse($text, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$parsed)) {
        return [int]$parsed.Days
    }

    if ($text -match '^(\d+)\.\d{1,2}:\d{2}:\d{2}') {
        return [int]$matches[1]
    }

    if ($text -match '^\d+$') {
        return [int]$text
    }

    return 0
}

function Test-BaselineSchema {
    param(
        [object]$Baseline
    )

    $requiredFields = @(
        @{ Path = 'general'; Description = 'General mail flow settings' },
        @{ Path = 'security'; Description = 'Security settings' },
        @{ Path = 'replyAllStormProtection'; Description = 'Reply all storm protection configuration' },
        @{ Path = 'messageRecall'; Description = 'Message recall configuration' }
    )

    $missingFields = @()

    foreach ($field in $requiredFields) {
        $pathParts = $field.Path -split '\.'
        $current = $Baseline
        $found = $true

        foreach ($part in $pathParts) {
            if ($null -eq $current) {
                $found = $false
                break
            }

            $prop = $current.PSObject.Properties[$part]
            if ($null -eq $prop -or $null -eq $prop.Value) {
                $found = $false
                break
            }
            $current = $prop.Value
        }

        if (-not $found) {
            $missingFields += @{
                Path        = $field.Path
                Description = $field.Description
            }
        }
    }

    if ($missingFields.Count -gt 0) {
        Write-ColorOutput "`n===================================================" -Type Error
        Write-ColorOutput "ERROR: BASELINE JSON SCHEMA VALIDATION FAILED" -Type Error
        Write-ColorOutput "===================================================" -Type Error
        Write-ConsoleLine ""
        Write-ColorOutput "Missing required fields:" -Type Error
        foreach ($missing in $missingFields) {
            Write-ConsoleLine "  - $($missing.Path)"
            Write-ConsoleLine "    -> $($missing.Description)"
        }
        Write-ConsoleLine ""
        Write-ColorOutput "The baseline JSON file does not conform to the expected schema." -Type Warning
        Write-ColorOutput "Please check the file format or use the default GitHub baseline." -Type Warning
        Write-ConsoleLine ""
        Write-ColorOutput "===================================================" -Type Error
        return $false
    }

    return $true
}

function Get-BaselineSetting {
    param(
        [string]$Path
    )

    Write-ScriptLog "Starting baseline settings load from: $Path" -Level "INFO"

    $baselineSettings = $null
    $script:baselineLoaded = $false

    $isUrl = $Path -match '^https?://'
    Write-ScriptLog "Baseline source type: $(if ($isUrl) { 'URL' } else { 'Local File' })" -Level "INFO"

    if ($isUrl) {
        try {
            Write-Progress -Activity "Loading Baseline" -Status "Downloading from GitHub..." -PercentComplete 30
            Write-ColorOutput "Downloading baseline settings from: $Path" -Type Info
            $jsonContent = (Invoke-WebRequest -Uri $Path -UseBasicParsing -ErrorAction Stop).Content
            Write-Progress -Activity "Loading Baseline" -Status "Parsing JSON..." -PercentComplete 60
            $json = $jsonContent | ConvertFrom-Json -ErrorAction Stop

            Write-Progress -Activity "Loading Baseline" -Status "Validating schema..." -PercentComplete 80
            if (Test-BaselineSchema -Baseline $json) {
                $baselineSettings = $json
                $script:baselineLoaded = $true
                Write-Progress -Activity "Loading Baseline" -Completed
                Write-ScriptLog "Baseline loaded successfully from GitHub" -Level "INFO"
                Write-ColorOutput "[OK] Baseline loaded successfully from GitHub.`n" -Type Success
            }
            else {
                Write-Progress -Activity "Loading Baseline" -Completed
                Write-ScriptLog "Baseline schema validation failed" -Level "ERROR"
                $baselineSettings = $null
            }
        }
        catch {
            Write-Progress -Activity "Loading Baseline" -Completed
            Write-ScriptLog "Failed to download baseline from URL: $($_.Exception.Message)" -Level "ERROR"
            Write-ColorOutput "Failed to download or parse baseline from URL: $($_.Exception.Message)" -Type Error
            Write-ColorOutput "[WARN] Using built-in ASD Blueprint defaults instead`n" -Type Warning
            $baselineSettings = $null
        }
    }
    elseif (Test-Path -Path $Path) {
        try {
            Write-Progress -Activity "Loading Baseline" -Status "Reading local file..." -PercentComplete 30
            Write-ColorOutput "Loading baseline settings from: $Path" -Type Info
            $json = Get-Content -Path $Path -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop

            Write-Progress -Activity "Loading Baseline" -Status "Validating schema..." -PercentComplete 70
            if (Test-BaselineSchema -Baseline $json) {
                $baselineSettings = $json
                $script:baselineLoaded = $true
                Write-Progress -Activity "Loading Baseline" -Completed
                Write-ScriptLog "Baseline loaded successfully from local file" -Level "INFO"
                Write-ColorOutput "[OK] Baseline loaded successfully from JSON file.`n" -Type Success
            }
            else {
                Write-Progress -Activity "Loading Baseline" -Completed
                Write-ScriptLog "Baseline schema validation failed for local file" -Level "ERROR"
                $baselineSettings = $null
            }
        }
        catch {
            Write-Progress -Activity "Loading Baseline" -Completed
            Write-ScriptLog "Failed to parse baseline JSON: $($_.Exception.Message)" -Level "ERROR"
            Write-ColorOutput "Failed to parse baseline JSON: $($_.Exception.Message)" -Type Error
            Write-ColorOutput "[WARN] Using built-in ASD Blueprint defaults instead`n" -Type Warning
            $baselineSettings = $null
        }
    }
    else {
        Write-Progress -Activity "Loading Baseline" -Completed
        Write-ScriptLog "Baseline file not found at: $Path - using defaults" -Level "WARN"
        Write-ColorOutput "Baseline file not found at: $Path" -Type Warning
        Write-ColorOutput "[WARN] Using built-in ASD Blueprint defaults instead`n" -Type Warning
    }

    # Safely extract sections (handles $null under Set-StrictMode -Version 3.0)
    $generalSection = Get-BaselineValue -Parent $baselineSettings -Property 'general' -Default $null
    $securitySection = Get-BaselineValue -Parent $baselineSettings -Property 'security' -Default $null
    $stormSection = Get-BaselineValue -Parent $baselineSettings -Property 'replyAllStormProtection' -Default $null
    $recallSection = Get-BaselineValue -Parent $baselineSettings -Property 'messageRecall' -Default $null

    # Support both official mailflow.json keys (plusAddressingEnabled / sendFromAliasesEnabled)
    # and legacy keys (disablePlusAddressInRecipients / sendFromAliasEnabled)
    $plusAddressingEnabled = Get-BaselineValue -Parent $generalSection -Property 'plusAddressingEnabled' -Default $null
    $disablePlusDefault = if ($null -ne $plusAddressingEnabled) {
        -not [bool]$plusAddressingEnabled
    }
    else {
        Get-BaselineValue -Parent $generalSection -Property 'disablePlusAddressInRecipients' -Default $true
    }

    $sendFromAliases = Get-BaselineValue -Parent $generalSection -Property 'sendFromAliasesEnabled' -Default $null
    $sendFromAliasDefault = if ($null -ne $sendFromAliases) {
        [bool]$sendFromAliases
    }
    else {
        Get-BaselineValue -Parent $generalSection -Property 'sendFromAliasEnabled' -Default $false
    }

    return @{
        # General settings
        DisablePlusAddressInRecipients       = $disablePlusDefault
        SendFromAliasEnabled                 = $sendFromAliasDefault

        # Security settings
        SmtpAuthProtocolEnabled              = (Get-BaselineValue -Parent $securitySection -Property 'smtpAuthProtocolEnabled' -Default $false)
        LegacyTlsClientsAllowed              = (Get-BaselineValue -Parent $securitySection -Property 'legacyTlsClientsAllowed' -Default $false)

        # Reply all storm protection
        ReplyAllStormEnabled                 = (Get-BaselineValue -Parent $stormSection -Property 'enabled' -Default $true)
        ReplyAllStormMinimumRecipients       = (Get-BaselineValue -Parent $stormSection -Property 'minimumRecipients' -Default 2500)
        ReplyAllStormMinimumReplyAlls        = (Get-BaselineValue -Parent $stormSection -Property 'minimumReplyAlls' -Default 10)
        ReplyAllStormBlockDurationHours      = (Get-BaselineValue -Parent $stormSection -Property 'blockDurationHours' -Default 6)

        # Message recall
        MessageRecallEnabled                 = (Get-BaselineValue -Parent $recallSection -Property 'enabled' -Default $true)
        MessageRecallAllowRecallReadMessages = (Get-BaselineValue -Parent $recallSection -Property 'allowRecallReadMessages' -Default $true)
        MessageRecallEnableRecipientAlerts   = (Get-BaselineValue -Parent $recallSection -Property 'enableRecipientAlerts' -Default $true)
        MessageRecallAlertReadMessagesOnly   = (Get-BaselineValue -Parent $recallSection -Property 'alertReadMessagesOnly' -Default $true)
        MessageRecallMaxAgeDays              = (Get-BaselineValue -Parent $recallSection -Property 'maxAgeDays' -Default 1)
    }
}

function Test-ExchangeModule {
    Write-ScriptLog "Checking for ExchangeOnlineManagement module" -Level "INFO"
    Write-ColorOutput "Checking for ExchangeOnlineManagement module..." -Type Info

    if (Get-Module -Name ExchangeOnlineManagement) {
        Write-ScriptLog "ExchangeOnlineManagement module already loaded" -Level "INFO"
        Write-ColorOutput "ExchangeOnlineManagement module already loaded." -Type Success
        return $true
    }

    if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
        Write-ScriptLog "ExchangeOnlineManagement module not found" -Level "ERROR"
        Write-ColorOutput "ExchangeOnlineManagement module not found!" -Type Error
        Write-ColorOutput "Install it with: Install-Module -Name ExchangeOnlineManagement -Scope CurrentUser" -Type Warning
        return $false
    }

    Write-ScriptLog "Loading ExchangeOnlineManagement module" -Level "INFO"
    Write-ColorOutput "Loading ExchangeOnlineManagement module..." -Type Info
    try {
        Import-Module ExchangeOnlineManagement -ErrorAction Stop
        Write-ScriptLog "ExchangeOnlineManagement module loaded successfully" -Level "INFO"
        Write-ColorOutput "ExchangeOnlineManagement module loaded successfully." -Type Success
        return $true
    }
    catch {
        Write-ScriptLog "Failed to load module: $($_.Exception.Message)" -Level "ERROR"
        Write-ColorOutput "Failed to load ExchangeOnlineManagement module: $($_.Exception.Message)" -Type Error
        return $false
    }
}

function Connect-EXO {
    Write-ScriptLog "Checking Exchange Online connection status" -Level "INFO"
    Write-ColorOutput "`nChecking Exchange Online connection..." -Type Info

    try {
        $existingConnection = Get-ConnectionInformation -ErrorAction SilentlyContinue |
            Where-Object { $_.State -eq 'Connected' } |
            Select-Object -First 1

        if ($existingConnection) {
            Write-ScriptLog "Already connected to Exchange Online" -Level "INFO"
            Write-ColorOutput "Already connected to Exchange Online." -Type Success
            return $true
        }

        Write-ScriptLog "Not connected - initiating Exchange Online connection" -Level "INFO"
        Write-ColorOutput "Not connected. Connecting to Exchange Online..." -Type Info
        Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
        Write-ScriptLog "Successfully connected to Exchange Online" -Level "INFO"
        Write-ColorOutput "Successfully connected to Exchange Online." -Type Success
        return $true
    }
    catch {
        Write-ScriptLog "Failed to connect to Exchange Online: $($_.Exception.Message)" -Level "ERROR"
        Write-ColorOutput "Failed to connect to Exchange Online: $($_.Exception.Message)" -Type Error
        return $false
    }
}

function Test-ExchangePermission {
    Write-ColorOutput "`nValidating Exchange Online permissions..." -Type Info

    try {
        $script:CachedOrgConfig = Get-OrganizationConfig -ErrorAction Stop
        Write-ColorOutput "Permission validation passed." -Type Success
        return $true
    }
    catch {
        $errorMessage = $_.Exception.Message

        if ($errorMessage -match "Access.*Denied|not have permission|Insufficient|Unauthorized|Authorization|forbidden") {
            Write-ScriptLog "Permission validation failed due to insufficient permissions: $errorMessage" -Level "ERROR"
            Write-ColorOutput "`n===================================================" -Type Error
            Write-ColorOutput "ERROR: INSUFFICIENT PERMISSIONS" -Type Error
            Write-ColorOutput "===================================================" -Type Error
            Write-ConsoleLine ""
            Write-ColorOutput "This script requires Exchange Online read permissions." -Type Warning
            Write-ConsoleLine ""
            Write-ColorOutput "Required Roles (one of the following):" -Type Info
            Write-ConsoleLine "  - Exchange Administrator"
            Write-ConsoleLine "  - Global Administrator"
            Write-ConsoleLine "  - Global Reader"
            Write-ConsoleLine "  - View-Only Organization Management"
            Write-ConsoleLine "  - Compliance Administrator"
            Write-ConsoleLine ""
            Write-ColorOutput "Error Details:" -Type Warning
            Write-ConsoleLine "  $errorMessage"
            Write-ConsoleLine ""
            Write-ColorOutput "Action Required:" -Type Info
            Write-ConsoleLine "  1. Contact your Exchange Online administrator"
            Write-ConsoleLine "  2. Request one of the roles listed above"
            Write-ConsoleLine "  3. Wait for role assignment to propagate (may take a few minutes)"
            Write-ConsoleLine "  4. Re-run this script after role assignment"
            Write-ConsoleLine ""
            Write-ColorOutput "===================================================" -Type Error
            return $false
        }
        else {
            Write-ScriptLog "Permission validation failed due to unexpected error: $errorMessage" -Level "ERROR"
            Write-ColorOutput "Permission check failed: $errorMessage" -Type Error
            Write-ColorOutput "Please verify your Exchange Online connection and try again." -Type Warning
            return $false
        }
    }
}

function Test-Setting {
    param(
        [string]$SettingName,
        [object]$CurrentValue,
        [object]$RequiredValue,
        [string]$Description
    )

    $compliant = $false
    $status = "FAIL"

    if ($null -eq $RequiredValue -and $null -eq $CurrentValue) {
        $compliant = $true
        $status = "PASS"
    }
    elseif ($null -eq $RequiredValue) {
        $compliant = $true
        $status = "PASS"
    }
    elseif ($CurrentValue -eq $RequiredValue) {
        $compliant = $true
        $status = "PASS"
    }

    $result = [PSCustomObject]@{
        Setting       = $SettingName
        Description   = $Description
        CurrentValue  = if ($null -eq $CurrentValue) { "Not set" } else { $CurrentValue.ToString() }
        RequiredValue = if ($null -eq $RequiredValue) { "Not set" } else { $RequiredValue.ToString() }
        Compliant     = $compliant
        Status        = $status
    }

    $logMsg = "Check: $SettingName - Current: $($result.CurrentValue), Required: $($result.RequiredValue), Status: $($result.Status)"
    Write-ScriptLog -Message $logMsg -Level $(if ($result.Compliant) { "INFO" } else { "WARN" })

    return $result
}

function Export-HTMLReport {
    param(
        [array]$CheckResults,
        [object]$OrgConfig,
        [string]$OutputPath
    )

    $totalChecks = @($CheckResults).Count
    $passedChecks = @($CheckResults | Where-Object { $_.Compliant }).Count
    $failedChecks = $totalChecks - $passedChecks
    $compliancePercentage = if ($totalChecks -gt 0) {
        [math]::Round(($passedChecks / $totalChecks) * 100, 2)
    }
    else {
        0
    }
    $overallStatus = if ($compliancePercentage -eq 100) { "COMPLIANT" } else { "NON-COMPLIANT" }
    $statusColor = if ($compliancePercentage -eq 100) { "#28a745" } else { "#dc3545" }

    $reportDate = Get-Date -Format "dd MMMM yyyy - HH:mm:ss"

    $encodedDisplayName = [System.Net.WebUtility]::HtmlEncode([string]$OrgConfig.DisplayName)
    $encodedIdentity = [System.Net.WebUtility]::HtmlEncode([string]$OrgConfig.Identity)
    $baselineSourceLabel = if ($script:baselineLoaded) {
        $fileName = Split-Path -Leaf $script:BaselinePath
        $location = if ($script:BaselinePath -match '^https?://') { "Online" } else { "Local" }
        "$fileName ($location)"
    }
    else {
        "Built-in Defaults"
    }
    $encodedBaselineSource = [System.Net.WebUtility]::HtmlEncode($baselineSourceLabel)

    $html = @"
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>ASD Mail Flow Settings Compliance Report</title>
    <style>
        * {
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }

        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            padding: 20px;
            line-height: 1.6;
        }

        .container {
            max-width: 1200px;
            margin: 0 auto;
            background: white;
            border-radius: 10px;
            box-shadow: 0 10px 40px rgba(0,0,0,0.3);
            overflow: hidden;
        }

        .header {
            background: linear-gradient(135deg, #1e3c72 0%, #2a5298 100%);
            color: white;
            padding: 30px;
            text-align: center;
        }

        .header h1 {
            font-size: 2.5em;
            margin-bottom: 10px;
            text-shadow: 2px 2px 4px rgba(0,0,0,0.3);
        }

        .header p {
            font-size: 1.1em;
            opacity: 0.9;
        }

        .summary {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
            gap: 20px;
            padding: 30px;
            background: #f8f9fa;
        }

        .summary-card {
            background: white;
            padding: 20px;
            border-radius: 8px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
            text-align: center;
            transition: transform 0.3s ease;
        }

        .summary-card:hover {
            transform: translateY(-5px);
            box-shadow: 0 5px 20px rgba(0,0,0,0.15);
        }

        .summary-card h3 {
            color: #6c757d;
            font-size: 0.9em;
            text-transform: uppercase;
            margin-bottom: 10px;
            letter-spacing: 1px;
        }

        .summary-card .value {
            font-size: 2.5em;
            font-weight: bold;
            margin: 10px 0;
        }

        .summary-card.total .value { color: #007bff; }
        .summary-card.passed .value { color: #28a745; }
        .summary-card.failed .value { color: #dc3545; }
        .summary-card.compliance .value { color: $statusColor; }

        .info-section {
            padding: 30px;
            background: white;
            border-bottom: 1px solid #e9ecef;
        }

        .info-section h2 {
            color: #2a5298;
            margin-bottom: 15px;
            font-size: 1.5em;
            border-bottom: 2px solid #2a5298;
            padding-bottom: 10px;
        }

        .info-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(300px, 1fr));
            gap: 15px;
            margin-top: 15px;
        }

        .info-item {
            background: #f8f9fa;
            padding: 12px;
            border-radius: 5px;
            border-left: 4px solid #2a5298;
            word-wrap: break-word;
            overflow-wrap: break-word;
        }

        .info-item strong {
            color: #495057;
            display: inline-block;
            min-width: 120px;
        }

        .results-section {
            padding: 30px;
        }

        .results-section h2 {
            color: #2a5298;
            margin-bottom: 20px;
            font-size: 1.5em;
            border-bottom: 2px solid #2a5298;
            padding-bottom: 10px;
        }

        .result-table {
            width: 100%;
            border-collapse: collapse;
            margin-top: 20px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }

        .result-table thead {
            background: linear-gradient(135deg, #1e3c72 0%, #2a5298 100%);
            color: white;
        }

        .result-table th {
            padding: 15px;
            text-align: left;
            font-weight: 600;
            text-transform: uppercase;
            font-size: 0.85em;
            letter-spacing: 0.5px;
        }

        .result-table td {
            padding: 12px 15px;
            border-bottom: 1px solid #e9ecef;
        }

        .result-table tbody tr {
            background: white;
            transition: background-color 0.2s ease;
        }

        .result-table tbody tr:hover {
            background: #f8f9fa;
        }

        .result-table tbody tr:nth-child(even) {
            background: #f8f9fa;
        }

        .result-table tbody tr:nth-child(even):hover {
            background: #e9ecef;
        }

        .status-badge {
            display: inline-block;
            padding: 5px 12px;
            border-radius: 20px;
            font-weight: bold;
            font-size: 0.85em;
            text-transform: uppercase;
        }

        .status-pass {
            background: #d4edda;
            color: #155724;
            border: 1px solid #c3e6cb;
        }

        .status-fail {
            background: #f8d7da;
            color: #721c24;
            border: 1px solid #f5c6cb;
        }

        .status-icon {
            font-size: 1.2em;
            margin-right: 5px;
        }

        .overall-status {
            text-align: center;
            padding: 30px;
            background: $statusColor;
            color: white;
        }

        .overall-status h2 {
            font-size: 2.5em;
            margin-bottom: 10px;
            text-shadow: 2px 2px 4px rgba(0,0,0,0.3);
        }

        .footer {
            padding: 20px;
            text-align: center;
            background: #f8f9fa;
            color: #6c757d;
            font-size: 0.9em;
        }

        .footer a {
            color: #2a5298;
            text-decoration: none;
            font-weight: bold;
        }

        .footer a:hover {
            text-decoration: underline;
        }

        .timestamp {
            color: #ffffff;
            font-size: 1em;
            margin-top: 10px;
            opacity: 0.95;
        }

        @media print {
            body {
                background: white;
                padding: 0;
            }

            .container {
                box-shadow: none;
            }

            .summary-card:hover {
                transform: none;
            }
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>ASD Mail Flow Settings Compliance Report</h1>
            <p>Exchange Online Mail Flow Configuration Check</p>
            <p class="timestamp">Generated: $reportDate</p>
        </div>

        <div class="summary">
            <div class="summary-card total">
                <h3>Total Checks</h3>
                <div class="value">$totalChecks</div>
            </div>
            <div class="summary-card passed">
                <h3>Passed</h3>
                <div class="value">$passedChecks</div>
            </div>
            <div class="summary-card failed">
                <h3>Failed</h3>
                <div class="value">$failedChecks</div>
            </div>
            <div class="summary-card compliance">
                <h3>Compliance</h3>
                <div class="value">$compliancePercentage%</div>
            </div>
        </div>

        <div class="info-section">
            <h2>Organization Information</h2>
            <div class="info-grid">
                <div class="info-item">
                    <strong>Organization:</strong> $encodedDisplayName
                </div>
                <div class="info-item">
                    <strong>Identity:</strong> $encodedIdentity
                </div>
                <div class="info-item">
                    <strong>Baseline Source:</strong> $encodedBaselineSource
                </div>
            </div>
        </div>

        <div class="results-section">
            <h2>Detailed Check Results</h2>
            <table class="result-table">
                <thead>
                    <tr>
                        <th>Status</th>
                        <th>Setting</th>
                        <th>Description</th>
                        <th>Current Value</th>
                        <th>Required Value</th>
                    </tr>
                </thead>
                <tbody>
"@

    foreach ($result in $CheckResults) {
        $statusClass = if ($result.Compliant) { "status-pass" } else { "status-fail" }
        $statusIcon = if ($result.Compliant) { "+" } else { "x" }
        $statusText = if ($result.Compliant) { "PASS" } else { "FAIL" }

        $encSetting = [System.Net.WebUtility]::HtmlEncode([string]$result.Setting)
        $encDesc = [System.Net.WebUtility]::HtmlEncode([string]$result.Description)
        $encCurrent = [System.Net.WebUtility]::HtmlEncode([string]$result.CurrentValue)
        $encRequired = [System.Net.WebUtility]::HtmlEncode([string]$result.RequiredValue)

        $html += @"
                    <tr>
                        <td>
                            <span class="status-badge $statusClass">
                                <span class="status-icon">$statusIcon</span>$statusText
                            </span>
                        </td>
                        <td><strong>$encSetting</strong></td>
                        <td>$encDesc</td>
                        <td>$encCurrent</td>
                        <td>$encRequired</td>
                    </tr>
"@
    }

    $html += @"
                </tbody>
            </table>
        </div>

        <div class="overall-status">
            <h2>Overall Status: $overallStatus</h2>
            <p style="font-size: 1.2em; margin-top: 10px;">
                $passedChecks out of $totalChecks checks passed
            </p>
        </div>

        <div class="footer">
            <p><strong>Reference:</strong> <a href="https://blueprint.asd.gov.au/configuration/exchange-online/settings/mail-flow/" target="_blank">ASD's Blueprint for Secure Cloud - Mail Flow Settings</a></p>
            <p style="margin-top: 10px;"><strong>Security Controls Explanation:</strong> <a href="https://github.com/directorcia/bp/wiki/Exchange-Online-Mail-Flow-Security-Controls" target="_blank">Why These Recommendations Matter</a></p>
        </div>
    </div>
</body>
</html>
"@

    try {
        $html | Out-File -FilePath $OutputPath -Encoding UTF8 -Force
        return $true
    }
    catch {
        Write-ColorOutput "Failed to generate HTML report: $($_.Exception.Message)" -Type Error
        return $false
    }
}

function Invoke-MailFlowCheck {
    param(
        [hashtable]$Requirements,
        [object]$OrgConfig = $null,
        [switch]$NoBrowser
    )

    Write-ColorOutput "`n========================================" -Type Info
    Write-ColorOutput "  $scriptName v$scriptVersion" -Type Info
    Write-ColorOutput "  ASD Blueprint Compliance Check" -Type Info
    Write-ColorOutput "========================================`n" -Type Info

    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Initializing..." -PercentComplete 0
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Retrieving organization configuration..." -PercentComplete 10
    Write-ColorOutput "Retrieving organization mail flow configuration..." -Type Info

    try {
        if ($null -eq $OrgConfig) {
            $OrgConfig = if ($null -ne $script:CachedOrgConfig) {
                $script:CachedOrgConfig
            }
            else {
                Get-OrganizationConfig -ErrorAction Stop
            }
        }

        if (-not $OrgConfig) {
            Write-ColorOutput "Organization configuration not found!" -Type Error
            return @()
        }

        Write-ColorOutput "Organization configuration retrieved: $($OrgConfig.DisplayName)" -Type Success

        Write-ColorOutput "Retrieving transport configuration..." -Type Info
        $transportConfig = Get-TransportConfig -ErrorAction Stop

        if (-not $transportConfig) {
            Write-ColorOutput "Transport configuration not found!" -Type Error
            return @()
        }

        Write-ColorOutput "Transport configuration retrieved.`n" -Type Success
    }
    catch {
        Write-Progress -Activity "ASD Mail Flow Settings Check" -Completed
        Write-ColorOutput "Failed to retrieve configuration: $($_.Exception.Message)" -Type Error
        return @()
    }

    $checkResults = @()

    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Checking settings against ASD Blueprint requirements..." -PercentComplete 20
    Write-ColorOutput "Checking settings against ASD Blueprint requirements...`n" -Type Info

    $totalChecks = 13
    $currentCheck = 0

    # 1. General Settings - Plus Addressing
    $currentCheck++
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Checking DisablePlusAddressInRecipients ($currentCheck of $totalChecks)" -PercentComplete (20 + ($currentCheck / $totalChecks * 40))
    $disablePlusAddressValue = if ($null -eq $OrgConfig.DisablePlusAddressInRecipients) { $false } else { [bool]$OrgConfig.DisablePlusAddressInRecipients }
    $checkResults += Test-Setting -SettingName "DisablePlusAddressInRecipients" `
        -CurrentValue $disablePlusAddressValue `
        -RequiredValue $Requirements.DisablePlusAddressInRecipients `
        -Description "Disable plus addressing (user+tag@domain.com) - ASD recommends disabling"

    # 2. General Settings - Send From Aliases
    $currentCheck++
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Checking SendFromAliasEnabled ($currentCheck of $totalChecks)" -PercentComplete (20 + ($currentCheck / $totalChecks * 40))
    $sendFromAliasValue = if ($null -eq $OrgConfig.SendFromAliasEnabled) { $false } else { [bool]$OrgConfig.SendFromAliasEnabled }
    $checkResults += Test-Setting -SettingName "SendFromAliasEnabled" `
        -CurrentValue $sendFromAliasValue `
        -RequiredValue $Requirements.SendFromAliasEnabled `
        -Description "Allow sending from email aliases"

    # 3. Security Settings - SMTP Auth (property lives on Get-TransportConfig)
    $currentCheck++
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Checking SmtpClientAuthenticationDisabled ($currentCheck of $totalChecks)" -PercentComplete (20 + ($currentCheck / $totalChecks * 40))
    $rawSmtpAuth = Get-BaselineValue -Parent $transportConfig -Property 'SmtpClientAuthenticationDisabled' -Default $null
    $smtpAuthDisabledValue = if ($null -eq $rawSmtpAuth) { $true } else { [bool]$rawSmtpAuth }
    $checkResults += Test-Setting -SettingName "SmtpClientAuthenticationDisabled" `
        -CurrentValue $smtpAuthDisabledValue `
        -RequiredValue (-not $Requirements.SmtpAuthProtocolEnabled) `
        -Description "SMTP client authentication (should be disabled)"

    # 4. Security Settings - Legacy TLS (property lives on Get-TransportConfig)
    $currentCheck++
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Checking AllowLegacyTLSClients ($currentCheck of $totalChecks)" -PercentComplete (20 + ($currentCheck / $totalChecks * 40))
    $rawLegacyTls = Get-BaselineValue -Parent $transportConfig -Property 'AllowLegacyTLSClients' -Default $null
    $allowLegacyTlsValue = if ($null -eq $rawLegacyTls) { $false } else { [bool]$rawLegacyTls }
    $checkResults += Test-Setting -SettingName "AllowLegacyTLSClients" `
        -CurrentValue $allowLegacyTlsValue `
        -RequiredValue $Requirements.LegacyTlsClientsAllowed `
        -Description "Allow legacy TLS clients (TLS 1.0/1.1)"

    # 5. Reply All Storm Protection - Enabled
    $currentCheck++
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Checking ReplyAllStormProtectionEnabled ($currentCheck of $totalChecks)" -PercentComplete (20 + ($currentCheck / $totalChecks * 40))
    $replyAllStormEnabledValue = if ($null -eq $transportConfig.ReplyAllStormProtectionEnabled) { $false } else { [bool]$transportConfig.ReplyAllStormProtectionEnabled }
    $checkResults += Test-Setting -SettingName "ReplyAllStormProtectionEnabled" `
        -CurrentValue $replyAllStormEnabledValue `
        -RequiredValue $Requirements.ReplyAllStormEnabled `
        -Description "Enable reply all storm protection"

    # 6. Reply All Storm Protection - Minimum Recipients
    $currentCheck++
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Checking ReplyAllStormDetectionMinimumRecipients ($currentCheck of $totalChecks)" -PercentComplete (20 + ($currentCheck / $totalChecks * 40))
    $replyAllStormMinRecipientsValue = if ($null -eq $transportConfig.ReplyAllStormDetectionMinimumRecipients) { 0 } else { [int]$transportConfig.ReplyAllStormDetectionMinimumRecipients }
    $checkResults += Test-Setting -SettingName "ReplyAllStormProtectionMinimumRecipients" `
        -CurrentValue $replyAllStormMinRecipientsValue `
        -RequiredValue $Requirements.ReplyAllStormMinimumRecipients `
        -Description "Minimum recipients to trigger protection"

    # 7. Reply All Storm Protection - Minimum Reply Alls
    $currentCheck++
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Checking ReplyAllStormDetectionMinimumReplies ($currentCheck of $totalChecks)" -PercentComplete (20 + ($currentCheck / $totalChecks * 40))
    $replyAllStormMinRepliesValue = if ($null -eq $transportConfig.ReplyAllStormDetectionMinimumReplies) { 0 } else { [int]$transportConfig.ReplyAllStormDetectionMinimumReplies }
    $checkResults += Test-Setting -SettingName "ReplyAllStormProtectionMinimumReplies" `
        -CurrentValue $replyAllStormMinRepliesValue `
        -RequiredValue $Requirements.ReplyAllStormMinimumReplyAlls `
        -Description "Minimum reply-alls to trigger protection"

    # 8. Reply All Storm Protection - Block Duration
    $currentCheck++
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Checking ReplyAllStormBlockDurationHours ($currentCheck of $totalChecks)" -PercentComplete (20 + ($currentCheck / $totalChecks * 40))
    $replyAllStormBlockDurationValue = if ($null -eq $transportConfig.ReplyAllStormBlockDurationHours) { 0 } else { [int]$transportConfig.ReplyAllStormBlockDurationHours }
    $checkResults += Test-Setting -SettingName "ReplyAllStormBlockDurationHours" `
        -CurrentValue $replyAllStormBlockDurationValue `
        -RequiredValue $Requirements.ReplyAllStormBlockDurationHours `
        -Description "Block duration in hours"

    # 9. Message Recall - Enabled (null/blank defaults to True per Microsoft docs)
    $currentCheck++
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Checking MessageRecallEnabled ($currentCheck of $totalChecks)" -PercentComplete (20 + ($currentCheck / $totalChecks * 40))
    $messageRecallEnabledValue = if ($null -eq $OrgConfig.MessageRecallEnabled -or [string]::IsNullOrWhiteSpace($OrgConfig.MessageRecallEnabled.ToString())) { $true } else { [bool]$OrgConfig.MessageRecallEnabled }
    $checkResults += Test-Setting -SettingName "MessageRecallEnabled" `
        -CurrentValue $messageRecallEnabledValue `
        -RequiredValue $Requirements.MessageRecallEnabled `
        -Description "Enable message recall"

    # 10. Message Recall - Allow Recall Read Messages (null/blank defaults to True per Microsoft docs)
    $currentCheck++
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Checking RecallReadMessagesEnabled ($currentCheck of $totalChecks)" -PercentComplete (20 + ($currentCheck / $totalChecks * 40))
    $recallReadMessagesValue = if ($null -eq $OrgConfig.RecallReadMessagesEnabled -or [string]::IsNullOrWhiteSpace($OrgConfig.RecallReadMessagesEnabled.ToString())) { $true } else { [bool]$OrgConfig.RecallReadMessagesEnabled }
    $checkResults += Test-Setting -SettingName "RecallReadMessagesEnabled" `
        -CurrentValue $recallReadMessagesValue `
        -RequiredValue $Requirements.MessageRecallAllowRecallReadMessages `
        -Description "Allow recalling already-read messages"

    # 11. Message Recall - Enable Recipient Alerts
    $currentCheck++
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Checking MessageRecallAlertRecipientsEnabled ($currentCheck of $totalChecks)" -PercentComplete (20 + ($currentCheck / $totalChecks * 40))
    $messageRecallAlertRecipientsValue = if ($null -eq $OrgConfig.MessageRecallAlertRecipientsEnabled) { $false } else { [bool]$OrgConfig.MessageRecallAlertRecipientsEnabled }
    $checkResults += Test-Setting -SettingName "MessageRecallAlertRecipientsEnabled" `
        -CurrentValue $messageRecallAlertRecipientsValue `
        -RequiredValue $Requirements.MessageRecallEnableRecipientAlerts `
        -Description "Enable recipient alerts for recalls"

    # 12. Message Recall - Alert Read Messages Only
    $currentCheck++
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Checking MessageRecallAlertRecipientsReadMessagesOnlyEnabled ($currentCheck of $totalChecks)" -PercentComplete (20 + ($currentCheck / $totalChecks * 40))
    $messageRecallAlertReadOnlyValue = if ($null -eq $OrgConfig.MessageRecallAlertRecipientsReadMessagesOnlyEnabled) { $false } else { [bool]$OrgConfig.MessageRecallAlertRecipientsReadMessagesOnlyEnabled }
    $alertReadOnlyDescription = "Alert recipients only for read messages"
    if (-not $messageRecallAlertRecipientsValue) {
        $alertReadOnlyDescription += " (Requires MessageRecallAlertRecipientsEnabled to be True first)"
    }
    $checkResults += Test-Setting -SettingName "MessageRecallAlertRecipientsReadMessagesOnlyEnabled" `
        -CurrentValue $messageRecallAlertReadOnlyValue `
        -RequiredValue $Requirements.MessageRecallAlertReadMessagesOnly `
        -Description $alertReadOnlyDescription

    # 13. Message Recall - Max Age Days
    $currentCheck++
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Checking MessageRecallMaxRecallableAge ($currentCheck of $totalChecks)" -PercentComplete (20 + ($currentCheck / $totalChecks * 40))
    $messageRecallMaxAgeValue = ConvertTo-RecallAgeDay -Value $OrgConfig.MessageRecallMaxRecallableAge
    $checkResults += Test-Setting -SettingName "MessageRecallMaxRecallableAge" `
        -CurrentValue $messageRecallMaxAgeValue `
        -RequiredValue $Requirements.MessageRecallMaxAgeDays `
        -Description "Maximum age of messages that can be recalled (days)"

    # Display results
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Analyzing results..." -PercentComplete 60
    Write-ColorOutput "`n========================================" -Type Info
    Write-ColorOutput "  CHECK RESULTS" -Type Info
    Write-ColorOutput "========================================`n" -Type Info

    foreach ($result in $checkResults) {
        $statusColor = if ($result.Compliant) { "Success" } else { "Error" }
        $statusSymbol = if ($result.Compliant) { "[OK]" } else { "[X]" }

        Write-ColorOutput "$statusSymbol $($result.Setting)" -Type $statusColor
        Write-ConsoleLine "    Description : $($result.Description)"
        Write-ConsoleLine "    Current     : $($result.CurrentValue)"
        Write-ConsoleLine "    Required    : $($result.RequiredValue)"
        Write-ConsoleLine "    Status      : $($result.Status)"
        Write-ConsoleLine ""
    }

    # Summary
    $totalChecks = @($checkResults).Count
    $passedChecks = @($checkResults | Where-Object { $_.Compliant }).Count
    $failedChecks = $totalChecks - $passedChecks
    $compliancePercentage = if ($totalChecks -gt 0) {
        [math]::Round(($passedChecks / $totalChecks) * 100, 2)
    }
    else {
        0
    }

    Write-ColorOutput "========================================" -Type Info
    Write-ColorOutput "  SUMMARY" -Type Info
    Write-ColorOutput "========================================" -Type Info
    Write-ConsoleLine "Total Checks    : $totalChecks"
    Write-ColorOutput "Passed          : $passedChecks" -Type Success

    if ($failedChecks -gt 0) {
        Write-ColorOutput "Failed          : $failedChecks" -Type Error
    }
    else {
        Write-ColorOutput "Failed          : $failedChecks" -Type Success
    }

    Write-ConsoleLine "Compliance      : $compliancePercentage%"

    if ($compliancePercentage -eq 100) {
        Write-ColorOutput "`nStatus          : COMPLIANT [OK]" -Type Success
    }
    else {
        Write-ColorOutput "`nStatus          : NON-COMPLIANT [X]" -Type Error
    }

    Write-ColorOutput "========================================`n" -Type Info

    # Export to CSV if requested
    if ($ExportToCSV) {
        Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Exporting results to CSV..." -PercentComplete 70
        try {
            $checkResults |
                Select-Object Setting, Description, CurrentValue, RequiredValue, Status |
                Export-Csv -Path $CSVPath -NoTypeInformation -Encoding UTF8
            Write-ColorOutput "Results exported to: $CSVPath" -Type Success
        }
        catch {
            Write-ColorOutput "Failed to export results: $($_.Exception.Message)" -Type Error
        }
    }

    # Generate HTML Report
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Generating HTML report..." -PercentComplete 80
    Write-ColorOutput "`nGenerating HTML report..." -Type Info
    if (Export-HTMLReport -CheckResults $checkResults -OrgConfig $OrgConfig -OutputPath $script:HTMLPath) {
        Write-ColorOutput "HTML report generated: $script:HTMLPath" -Type Success
        if (-not $NoBrowser) {
            Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Opening report in browser..." -PercentComplete 90
            Write-ColorOutput "Opening report in default browser..." -Type Info
            try {
                Start-Process $script:HTMLPath -ErrorAction Stop
            }
            catch {
                Write-ColorOutput "Could not automatically open browser: $($_.Exception.Message)" -Type Warning
                Write-ColorOutput "Please open the report manually: $script:HTMLPath" -Type Warning
            }
        }
    }
    else {
        Write-ColorOutput "Failed to generate HTML report." -Type Error
    }

    Write-Progress -Activity "ASD Mail Flow Settings Check" -Status "Completed" -PercentComplete 100
    Write-Progress -Activity "ASD Mail Flow Settings Check" -Completed

    return $checkResults
}

# Main execution (skipped when dot-sourced for testing)
if ($MyInvocation.InvocationName -ne '.') {
    try {
        Initialize-OutputDirectory -Path $script:HTMLPath -Purpose "HTML report"
        if ($ExportToCSV) {
            Initialize-OutputDirectory -Path $CSVPath -Purpose "CSV export"
        }
        if ($script:DetailedLogging -and -not [string]::IsNullOrWhiteSpace($script:LogPath)) {
            Initialize-OutputDirectory -Path $script:LogPath -Purpose "log"
        }

        if ($script:DetailedLogging) {
            Write-ScriptLog "=== ASD Mail Flow Settings Check Started ===" -Level "INFO"
            Write-ScriptLog "Script Version: $scriptVersion" -Level "INFO"
            Write-ScriptLog "PowerShell Version: $($PSVersionTable.PSVersion)" -Level "INFO"
            Write-ScriptLog "Detailed Logging: Enabled" -Level "INFO"
            Write-ScriptLog "Log Path: $script:LogPath" -Level "INFO"
        }

        Write-ColorOutput "`n========================================" -Type Info
        Write-ColorOutput "  ASD Mail Flow Settings Check" -Type Info
        Write-ColorOutput "========================================" -Type Info
        $isUrl = $script:BaselinePath -match '^https?://'
        if ($isUrl) {
            Write-ColorOutput "Baseline: GitHub (latest)" -Type Info
        }
        elseif (Test-Path -Path $script:BaselinePath) {
            Write-ColorOutput "Baseline: Local File (found)" -Type Success
        }
        else {
            Write-ColorOutput "Baseline: Local File (not found - will use defaults)" -Type Warning
        }
        Write-ColorOutput "Location: $script:BaselinePath" -Type Info
        Write-ColorOutput "Output:   $(Split-Path -Parent $script:HTMLPath)`n" -Type Info

        if ($script:DetailedLogging) {
            Write-ColorOutput "Logging:  $script:LogPath" -Type Info
        }

        $asdRequirements = Get-BaselineSetting -Path $BaselinePath

        if (-not $asdRequirements) {
            Write-ColorOutput "`nFailed to load baseline settings. Cannot proceed." -Type Error
            exit 1
        }

        if (-not (Test-ExchangeModule)) {
            Write-ColorOutput "`nExchangeOnlineManagement module is required. Please install it first." -Type Error
            exit 1
        }

        if (-not (Connect-EXO)) {
            Write-ColorOutput "`nFailed to connect to Exchange Online. Cannot proceed." -Type Error
            exit 1
        }

        if (-not (Test-ExchangePermission)) {
            Write-ColorOutput "`nScript cannot continue without proper permissions." -Type Error
            exit 1
        }

        Write-ScriptLog "Starting mail flow settings compliance check" -Level "INFO"
        $results = Invoke-MailFlowCheck -Requirements $asdRequirements -OrgConfig $script:CachedOrgConfig -NoBrowser:$NoBrowser

        if (@($results).Count -gt 0) {
            Write-ScriptLog "Script completed successfully" -Level "INFO"
            Write-ColorOutput "`nScript completed successfully." -Type Success

            if ($script:DetailedLogging) {
                Write-ColorOutput "Detailed log saved to: $script:LogPath" -Type Info
            }
        }
        else {
            Write-ScriptLog "Script completed with warnings" -Level "WARN"
            Write-ColorOutput "`nScript completed with warnings. Please review the results." -Type Warning
        }

        if ($script:DetailedLogging) {
            Write-ScriptLog "=== ASD Mail Flow Settings Check Completed ===" -Level "INFO"
            Write-ScriptLog "HTML Report: $script:HTMLPath" -Level "INFO"
            if ($ExportToCSV) {
                Write-ScriptLog "CSV Export: $CSVPath" -Level "INFO"
            }
        }

        if ($PassThru) {
            $results
        }
    }
    catch {
        Write-ScriptLog "SCRIPT EXECUTION FAILED: $($_.Exception.Message)" -Level "ERROR"
        Write-ScriptLog "Error Location: Line $($_.InvocationInfo.ScriptLineNumber) - $($_.InvocationInfo.Line.Trim())" -Level "ERROR"
        if ($_.ScriptStackTrace) {
            Write-ScriptLog "Stack Trace: $($_.ScriptStackTrace)" -Level "ERROR"
        }

        Write-ColorOutput "`n===================================================" -Type Error
        Write-ColorOutput "ERROR: SCRIPT EXECUTION FAILED" -Type Error
        Write-ColorOutput "===================================================" -Type Error
        Write-ConsoleLine ""
        Write-ColorOutput "Error Message:" -Type Error
        Write-ConsoleLine "  $($_.Exception.Message)"
        Write-ConsoleLine ""
        Write-ColorOutput "Error Location:" -Type Warning
        Write-ConsoleLine "  Line: $($_.InvocationInfo.ScriptLineNumber)"
        Write-ConsoleLine "  Command: $($_.InvocationInfo.Line.Trim())"
        Write-ConsoleLine ""
        if ($_.ScriptStackTrace) {
            Write-ColorOutput "Stack Trace:" -Type Warning
            Write-ConsoleLine "  $($_.ScriptStackTrace)"
        }
        Write-ConsoleLine ""
        Write-ColorOutput "===================================================" -Type Error

        if ($script:DetailedLogging) {
            Write-ConsoleLine ""
            Write-ColorOutput "Detailed error log saved to: $script:LogPath" -Type Info
        }

        exit 1
    }
}
