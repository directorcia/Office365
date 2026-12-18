<#
.SYNOPSIS
    Check Intune Windows Compliance Policy settings against ASD Blueprint requirements.

.DESCRIPTION
    Checks Intune Windows 10/11 Compliance Policies against the ASD Blueprint baseline
    defined in JSON (downloaded from GitHub by default). Compares each policy's settings,
    reports PASS/FAIL per setting, generates an HTML compliance dashboard, and optionally
    exports results to CSV or returns them on the pipeline.

.EXAMPLE
    .\asd-wincomp-get.ps1

    Connects to Microsoft Graph, downloads the latest Windows compliance baseline from GitHub,
    checks all Windows 10/11 compliance policies, and generates an HTML report in the parent directory.

.EXAMPLE
    .\asd-wincomp-get.ps1 -ExportToCSV -NoBrowser

    Runs headless without opening a browser and writes both HTML and CSV reports.

.EXAMPLE
    .\asd-wincomp-get.ps1 -BaselinePath "C:\Baselines\win-compliance.json" -PolicyName "ASD Windows" -PassThru

    Checks a specific policy against a local baseline JSON file and emits check objects to the pipeline.

.NOTES
    Author: CIAOPS
    Date: 18-12-2026
    Version: 2.0

    Requirements:
    - Microsoft.Graph.Authentication PowerShell module
    - Permissions: DeviceManagementConfiguration.Read.All (or Global Reader)
    - Internet connection when using the default GitHub baseline

    Default Baseline:
    https://raw.githubusercontent.com/directorcia/bp/main/Intune/Policies/ASD/windows-compliance.json

.LINK
    https://github.com/directorcia/Office365/wiki/Windows-Compliance-Policy-Check

.LINK
    https://github.com/directorcia/Office365/blob/master/asd-wincomp-get.ps1

.LINK
    https://blueprint.asd.gov.au/configuration/intune/devices/compliance-policies/policies/windows-10-11-compliance-policy/
#>

[CmdletBinding()]
param(
    [Parameter(HelpMessage = "Export compliance check results to CSV")]
    [switch]$ExportToCSV,

    [Parameter(HelpMessage = "Custom path for CSV export. Defaults to parent directory with timestamp")]
    [string]$CSVPath,

    [Parameter(HelpMessage = "Path or URL to baseline JSON file. Defaults to GitHub URL for latest ASD Blueprint settings")]
    [string]$BaselinePath,

    [Parameter(HelpMessage = "Enable detailed logging to file")]
    [switch]$DetailedLogging,

    [Parameter(HelpMessage = "Path to log file. Defaults to parent directory with timestamp")]
    [string]$LogPath,

    [Parameter(HelpMessage = "Custom output path for HTML compliance report. Defaults to timestamped file in parent directory.")]
    [Alias('OutputPath')]
    [string]$HTMLPath,

    [Parameter(HelpMessage = "Target a specific compliance policy by display name. If not specified, all Windows compliance policies are checked.")]
    [string]$PolicyName,

    [Parameter(HelpMessage = "Skip opening the generated report in the default browser")]
    [switch]$NoBrowser,

    [Parameter(HelpMessage = "Skip automatic installation of missing Microsoft Graph modules")]
    [switch]$SkipModuleInstall,

    [Parameter(HelpMessage = "Return check result objects to the pipeline")]
    [switch]$PassThru
)

Set-StrictMode -Version 3.0

$scriptPath = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Definition }
$parentPath = Split-Path -Parent $scriptPath
if ([string]::IsNullOrWhiteSpace($parentPath)) {
    $parentPath = $scriptPath
}
$runTimestamp = Get-Date -Format 'yyyyMMdd-HHmmss'

function Resolve-OutputPath {
    param(
        [string]$Path,
        [string]$DefaultName
    )

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return Join-Path $parentPath $DefaultName
    }

    if ([IO.Path]::IsPathRooted($Path)) {
        $resolvedPath = $Path
    }
    else {
        $resolvedPath = Join-Path $parentPath $Path
    }

    $folder = Split-Path -Parent $resolvedPath
    if ($folder -and -not (Test-Path -Path $folder)) {
        New-Item -ItemType Directory -Path $folder -Force -ErrorAction Stop | Out-Null
    }

    return $resolvedPath
}

$defaultGitHubURL = "https://raw.githubusercontent.com/directorcia/bp/main/Intune/Policies/ASD/windows-compliance.json"
if (-not $BaselinePath) { $BaselinePath = $defaultGitHubURL }

$script:BaselinePath = $BaselinePath
$script:baselineLoaded = $false
$script:CSVPath = Resolve-OutputPath -Path $CSVPath -DefaultName "asd-wincomp-get-$runTimestamp.csv"
$script:HTMLPath = Resolve-OutputPath -Path $HTMLPath -DefaultName "asd-wincomp-get-$runTimestamp.html"
$script:LogPath = if ($DetailedLogging -or -not [string]::IsNullOrWhiteSpace($LogPath)) {
    Resolve-OutputPath -Path $LogPath -DefaultName "asd-wincomp-get-$runTimestamp.log"
}
else {
    $null
}
$script:DetailedLogging = [bool]$DetailedLogging
$script:connectedDomain = "Unknown"

$scriptVersion = "2.0"
$scriptName = "ASD Windows Compliance Policy Check"

function Write-ConsoleLine {
    param(
        [AllowEmptyString()]
        [string]$Message = ""
    )

    Write-Information -MessageData $Message -InformationAction Continue
}

function Write-ScriptLog {
    param(
        [string]$Message,
        [string]$Level = "INFO"
    )

    if ($script:DetailedLogging -and $script:LogPath) {
        try {
            $ts = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
            Add-Content -Path $script:LogPath -Value "[$ts] [$Level] $Message" -ErrorAction Stop
        }
        catch {
            Write-Warning "Failed to write to log file '$script:LogPath': $($_.Exception.Message)"
        }
    }
}

function Write-ColorOutput {
    param(
        [string]$Message,
        [string]$Type = "Info"
    )

    $lvl = switch ($Type) {
        'Warning' { 'WARN' }
        'Error'   { 'ERROR' }
        default   { 'INFO' }
    }
    Write-ScriptLog -Message $Message -Level $lvl
    Write-ConsoleLine -Message $Message
}

function Test-BaselineSchema {
    param([object]$Baseline)

    if ($null -eq $Baseline) { return $false }
    $odataProp = $Baseline.PSObject.Properties['@odata.type']
    if ($null -eq $odataProp -or [string]::IsNullOrWhiteSpace([string]$odataProp.Value)) { return $false }
    if ([string]$odataProp.Value -notlike '*windows10CompliancePolicy*') { return $false }
    return $true
}

function Get-BaselineSetting {
    param([string]$Path)

    Write-ScriptLog "Loading baseline from: $Path"
    $json = $null
    $isUrl = $Path -match '^https?://'
    try {
        if ($isUrl) {
            Write-ColorOutput "Downloading baseline from GitHub..." -Type Info
            $content = (Invoke-WebRequest -Uri $Path -UseBasicParsing -ErrorAction Stop).Content
            $json = $content | ConvertFrom-Json -ErrorAction Stop
        }
        elseif (Test-Path -Path $Path) {
            Write-ColorOutput "Loading baseline from local file..." -Type Info
            $json = Get-Content -Path $Path -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
        }
        else {
            Write-ColorOutput "Baseline not found at path: $Path" -Type Warning
            return $null
        }
    }
    catch {
        Write-ColorOutput "Failed to load/parse baseline JSON: $($_.Exception.Message)" -Type Error
        return $null
    }

    if (-not (Test-BaselineSchema -Baseline $json)) {
        Write-ColorOutput "Baseline JSON schema validation failed. Expecting Windows Compliance Policy JSON." -Type Error
        return $null
    }

    $script:baselineLoaded = $true
    return $json
}

function Install-GraphModule {
    param([switch]$SkipInstall)

    $moduleName = 'Microsoft.Graph.Authentication'
    if (Get-Module -ListAvailable -Name $moduleName) {
        return $true
    }

    if ($SkipInstall) {
        Write-ColorOutput "Missing module $moduleName and automatic installation was skipped." -Type Warning
        return $false
    }

    Write-ColorOutput "Installing missing Microsoft Graph module..." -Type Info
    try {
        if (Get-Command Install-Module -ErrorAction SilentlyContinue) {
            Install-Module -Name $moduleName -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        }
        elseif (Get-Command Install-PSResource -ErrorAction SilentlyContinue) {
            Install-PSResource -Name $moduleName -Scope CurrentUser -TrustRepository -ErrorAction Stop
        }
        else {
            throw 'Neither Install-Module nor Install-PSResource is available.'
        }

        Write-ColorOutput "Microsoft Graph module installed successfully." -Type Success
        return $true
    }
    catch {
        Write-ColorOutput "Failed to install Microsoft.Graph.Authentication: $($_.Exception.Message)" -Type Error
        Write-ColorOutput "Install it manually with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser" -Type Warning
        return $false
    }
}

function Test-GraphModule {
    param([switch]$SkipInstall)

    Write-ColorOutput "Checking for Microsoft.Graph.Authentication module..." -Type Info
    try {
        if (-not (Get-Module -ListAvailable -Name 'Microsoft.Graph.Authentication')) {
            if (-not (Install-GraphModule -SkipInstall:$SkipInstall)) {
                return $false
            }
        }

        Import-Module Microsoft.Graph.Authentication -ErrorAction Stop | Out-Null
        Write-ColorOutput "Microsoft.Graph.Authentication module loaded." -Type Success
        return $true
    }
    catch {
        Write-ColorOutput "Failed to load Microsoft.Graph.Authentication module: $($_.Exception.Message)" -Type Error
        Write-ColorOutput "Install with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser" -Type Warning
        return $false
    }
}

function Get-ConnectedDomain {
    try {
        $org = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/organization" -ErrorAction Stop
        if ($org -and $org['value'] -and @($org['value']).Count -gt 0) {
            $firstOrg = @($org['value'])[0]
            $domain = @($firstOrg['verifiedDomains']) |
                Where-Object { $_['isDefault'] -eq $true } |
                Select-Object -First 1 -ExpandProperty name
            if ($domain) {
                $script:connectedDomain = [string]$domain
                Write-ColorOutput "Domain: $domain" -Type Info
            }
        }
    }
    catch {
        Write-ScriptLog "Failed to retrieve organization domain: $($_.Exception.Message)" -Level WARN
    }
}

function Connect-MSGraph {
    param([switch]$ForceReconnect)

    Write-ColorOutput "`nChecking Microsoft Graph connection..." -Type Info
    try {
        $context = Get-MgContext -ErrorAction SilentlyContinue
        if ($context -and -not $ForceReconnect) {
            Write-ColorOutput "Already connected to Microsoft Graph." -Type Success
            Write-ColorOutput "Tenant: $($context.TenantId)" -Type Info

            $requiredScope = "DeviceManagementConfiguration.Read.All"
            if ($context.Scopes -notcontains $requiredScope) {
                Write-ColorOutput "`nWarning: Current connection missing required permission: $requiredScope" -Type Warning
                Write-ColorOutput "Disconnecting and reconnecting with correct permissions..." -Type Info
                Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
                Start-Sleep -Seconds 1
            }
            else {
                Get-ConnectedDomain
                return $true
            }
        }
        elseif ($ForceReconnect -and $context) {
            Write-ColorOutput "Force reconnect requested. Disconnecting..." -Type Info
            Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
            Start-Sleep -Seconds 1
        }

        Write-ColorOutput "Connecting to Microsoft Graph..." -Type Info
        Connect-MgGraph -Scopes "DeviceManagementConfiguration.Read.All" -NoWelcome -ErrorAction Stop
        Write-ColorOutput "Connected to Microsoft Graph." -Type Success
        Get-ConnectedDomain
        return $true
    }
    catch {
        Write-ColorOutput "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -Type Error
        return $false
    }
}

function Test-GraphPermission {
    Write-ColorOutput "`nValidating Microsoft Graph permissions..." -Type Info
    $url = "https://graph.microsoft.com/beta/deviceManagement/deviceCompliancePolicies?`$top=1"
    try {
        $null = Invoke-MgGraphRequest -Method GET -Uri $url -ErrorAction Stop
        Write-ColorOutput "Permission validation passed." -Type Success
        return $true
    }
    catch {
        Write-ColorOutput "Permission validation failed: $($_.Exception.Message)" -Type Error
        Write-ColorOutput "Required permission: DeviceManagementConfiguration.Read.All" -Type Warning

        if ($_.Exception.Message -like "*BadRequest*" -or $_.Exception.Message -like "*Forbidden*" -or $_.Exception.Message -like "*Unauthorized*") {
            Write-ColorOutput "`nInsufficient permissions detected. Attempting to reconnect with correct scope..." -Type Warning
            if (Connect-MSGraph -ForceReconnect) {
                Write-ColorOutput "`nRetrying permission validation..." -Type Info
                try {
                    $null = Invoke-MgGraphRequest -Method GET -Uri $url -ErrorAction Stop
                    Write-ColorOutput "Permission validation passed after reconnection." -Type Success
                    return $true
                }
                catch {
                    Write-ColorOutput "Permission validation still failed: $($_.Exception.Message)" -Type Error
                    Write-ColorOutput "You may need to grant admin consent for DeviceManagementConfiguration.Read.All in Entra ID." -Type Warning
                    return $false
                }
            }
        }
        return $false
    }
}

function ConvertTo-ComparableValue {
    param([object]$Value)

    if ($null -eq $Value) { return $null }
    if ($Value -is [bool]) { return [bool]$Value }

    if ($Value -is [System.Collections.IList] -or ($Value -is [System.Collections.IEnumerable] -and -not ($Value -is [string]) -and -not ($Value -is [System.Collections.IDictionary]))) {
        $arr = @($Value)
        if ($arr.Count -eq 0) { return "[]" }
        return (ConvertTo-Json -InputObject $arr -Compress -Depth 10)
    }

    $s = $Value.ToString().Trim()
    if ($s -match '^(?i:true|false)$') { return [System.Convert]::ToBoolean($s) }
    return $s
}

function Format-DisplayValue {
    param([object]$Value)

    if ($null -eq $Value) { return "Not set" }
    if ($Value -is [System.Collections.IList] -or ($Value -is [System.Collections.IEnumerable] -and -not ($Value -is [string]) -and -not ($Value -is [System.Collections.IDictionary]))) {
        $arr = @($Value)
        if ($arr.Count -eq 0) { return "[]" }
        return (ConvertTo-Json -InputObject $arr -Compress -Depth 10)
    }
    return $Value.ToString()
}

function Compare-PolicyValue {
    param(
        [object]$Current,
        [object]$Required
    )

    $c = ConvertTo-ComparableValue -Value $Current
    $r = ConvertTo-ComparableValue -Value $Required

    if ($null -eq $r) { return $true }
    if ($null -eq $c) { return $false }

    if ($r -is [string] -and $r.StartsWith('[') -and $r.EndsWith(']')) {
        if ($c -is [string] -and $c.StartsWith('[') -and $c.EndsWith(']')) {
            return ($c -eq $r)
        }
        return $false
    }

    if ($c -is [bool] -and $r -is [bool]) { return ($c -eq $r) }
    return ("$c" -ieq "$r")
}

function Test-Setting {
    param(
        [string]$PolicyName,
        [string]$SettingName,
        [object]$CurrentValue,
        [object]$RequiredValue
    )

    $cur = Format-DisplayValue -Value $CurrentValue
    $req = Format-DisplayValue -Value $RequiredValue
    $ok = Compare-PolicyValue -Current $CurrentValue -Required $RequiredValue
    $status = if ($ok) { 'PASS' } else { 'FAIL' }
    Write-ScriptLog "Check [$PolicyName] $SettingName - Current: $cur, Required: $req, Status: $status" -Level $(if ($ok) { 'INFO' } else { 'WARN' })

    [PSCustomObject]@{
        Policy        = $PolicyName
        Setting       = $SettingName
        CurrentValue  = $cur
        RequiredValue = $req
        Compliant     = $ok
        Status        = $status
    }
}

function Export-HTMLReport {
    param(
        [array]$CheckResults,
        [string]$OutputPath
    )

    $total = @($CheckResults).Count
    $passed = @($CheckResults | Where-Object { $_.Compliant }).Count
    $failed = $total - $passed
    $pct = if ($total -gt 0) { [math]::Round(($passed / $total) * 100, 2) } else { 0 }
    $overall = if ($pct -eq 100) { 'COMPLIANT' } else { 'NON-COMPLIANT' }
    $statusColor = if ($pct -eq 100) { '#28a745' } else { '#dc3545' }
    $reportDate = Get-Date -Format "dd MMMM yyyy - HH:mm:ss"

    $domainInfo = if ($script:connectedDomain -and $script:connectedDomain -ne "Unknown") { $script:connectedDomain } else { "Unknown" }
    $encDomain = [System.Net.WebUtility]::HtmlEncode($domainInfo)

    $html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>ASD Windows Compliance Policy Report</title>
<style>
body{font-family:'Segoe UI',Tahoma,Verdana,sans-serif;background:#f0f2f5;padding:20px}
.container{max-width:1200px;margin:0 auto;background:#fff;border-radius:10px;box-shadow:0 10px 30px rgba(0,0,0,.15);overflow:hidden}
.header{background:linear-gradient(135deg,#1e3c72,#2a5298);color:#fff;padding:30px;text-align:center}
.summary{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:20px;padding:20px;background:#f8f9fa}
.card{background:#fff;padding:18px;border-radius:8px;box-shadow:0 2px 8px rgba(0,0,0,.08);text-align:center;transition:transform .3s ease}
.card:hover{transform:translateY(-4px);box-shadow:0 6px 18px rgba(0,0,0,.12)}
.card .value{font-size:2.2em;font-weight:700}
.card.total .value{color:#007bff}
.card.passed .value{color:#28a745}
.card.failed .value{color:#dc3545}
.card.compliance .value{color:$statusColor}
.results{padding:25px}
table{width:100%;border-collapse:collapse}
thead{background:linear-gradient(135deg,#1e3c72,#2a5298);color:#fff}
th,td{padding:12px 14px;border-bottom:1px solid #e9ecef;text-align:left}
tbody tr:nth-child(even){background:#f8f9fa}
.badge{display:inline-block;padding:4px 10px;border-radius:14px;font-weight:600}
.pass{background:#d4edda;color:#155724;border:1px solid #c3e6cb}
.fail{background:#f8d7da;color:#721c24;border:1px solid #f5c6cb}
.overall{background:$statusColor;color:#fff;text-align:center;padding:24px}
.footer{padding:20px;text-align:center;background:#f8f9fa;color:#6c757d;font-size:.9em;border-top:1px solid #e9ecef}
.footer a{color:#2a5298;text-decoration:none;font-weight:700}
.footer a:hover{text-decoration:underline}
</style>
</head>
<body>
  <div class="container">
    <div class="header">
      <h1>ASD Windows Compliance Policy Report</h1>
      <p>Tenant: $encDomain | Generated: $reportDate</p>
    </div>
    <div class="summary">
      <div class="card total"><div>Total Checks</div><div class="value">$total</div></div>
      <div class="card passed"><div>Passed</div><div class="value">$passed</div></div>
      <div class="card failed"><div>Failed</div><div class="value">$failed</div></div>
      <div class="card compliance"><div>Compliance</div><div class="value">$pct%</div></div>
    </div>
    <div class="results">
      <table>
        <thead><tr><th>Status</th><th>Policy</th><th>Setting</th><th>Current</th><th>Required</th></tr></thead>
        <tbody>
"@

    foreach ($r in $CheckResults) {
        $cls = if ($r.Compliant) { 'pass' } else { 'fail' }
        $txt = if ($r.Compliant) { 'PASS' } else { 'FAIL' }
        $encPolicy = [System.Net.WebUtility]::HtmlEncode([string]$r.Policy)
        $encSetting = [System.Net.WebUtility]::HtmlEncode([string]$r.Setting)
        $encCurrent = [System.Net.WebUtility]::HtmlEncode([string]$r.CurrentValue)
        $encRequired = [System.Net.WebUtility]::HtmlEncode([string]$r.RequiredValue)
        $html += @"
          <tr>
            <td><span class="badge $cls">$txt</span></td>
            <td><strong>$encPolicy</strong></td>
            <td>$encSetting</td>
            <td>$encCurrent</td>
            <td>$encRequired</td>
          </tr>
"@
    }

    $html += @"
        </tbody>
      </table>
    </div>
    <div class="overall"><h2>Overall Status: $overall</h2>
      <p style="font-size:1.1em;margin-top:8px;">$passed of $total checks passed</p>
    </div>
    <div class="footer">
      <p><strong>Reference:</strong> <a href="https://blueprint.asd.gov.au/configuration/intune/devices/compliance-policies/policies/windows-10-11-compliance-policy/" target="_blank">ASD's Blueprint for Secure Cloud - Windows Device Compliance</a></p>
      <p style="margin-top:10px;"><strong>Security Controls:</strong> <a href="https://github.com/directorcia/bp/wiki/Windows-Compliance-Policy-Settings-%E2%80%90-Security-Rationale" target="_blank">Why These Recommendations Matter</a></p>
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

function Get-PolicyPropertyValue {
    param(
        [object]$PolicyDetails,
        [string]$SettingName
    )

    if ($null -eq $PolicyDetails) { return $null }

    if ($PolicyDetails -is [System.Collections.IDictionary]) {
        if ($PolicyDetails.Contains($SettingName)) {
            return $PolicyDetails[$SettingName]
        }
        if ($PolicyDetails.Contains('AdditionalProperties') -and $PolicyDetails['AdditionalProperties'] -is [System.Collections.IDictionary] -and $PolicyDetails['AdditionalProperties'].Contains($SettingName)) {
            return $PolicyDetails['AdditionalProperties'][$SettingName]
        }
        return $null
    }

    $prop = $PolicyDetails.PSObject.Properties[$SettingName]
    if ($null -ne $prop) {
        return $prop.Value
    }

    $addProp = $PolicyDetails.PSObject.Properties['AdditionalProperties']
    if ($null -ne $addProp -and $addProp.Value -is [System.Collections.IDictionary] -and $addProp.Value.Contains($SettingName)) {
        return $addProp.Value[$SettingName]
    }

    return $null
}

function Invoke-CompliancePolicyCheck {
    param(
        [psobject]$Requirements,
        [string]$TargetPolicyName,
        [switch]$ExportToCSV,
        [switch]$NoBrowser
    )

    Write-ColorOutput "`n========================================" -Type Info
    Write-ColorOutput "  $scriptName v$scriptVersion" -Type Info
    Write-ColorOutput "  ASD Blueprint Compliance Check" -Type Info
    Write-ColorOutput "========================================`n" -Type Info

    Write-ColorOutput "Retrieving Windows compliance policies from Intune..." -Type Info
    try {
        $url = "https://graph.microsoft.com/beta/deviceManagement/deviceCompliancePolicies"
        $response = Invoke-MgGraphRequest -Method GET -Uri $url -ErrorAction Stop
        $allPolicies = @($response['value'])

        while ($response -and $response['@odata.nextLink']) {
            $response = Invoke-MgGraphRequest -Method GET -Uri $response['@odata.nextLink'] -ErrorAction Stop
            $allPolicies += @($response['value'])
        }

        $policies = @($allPolicies | Where-Object { $_['@odata.type'] -eq '#microsoft.graph.windows10CompliancePolicy' })

        if ($TargetPolicyName) {
            $matchingPolicies = @($policies | Where-Object { $_.displayName -ieq $TargetPolicyName })
            if ($matchingPolicies.Count -eq 0) {
                $matchingPolicies = @($policies | Where-Object { $_.displayName -like "*$TargetPolicyName*" })
            }
            $policies = $matchingPolicies
            if ($policies.Count -eq 0) {
                Write-ColorOutput "No Windows compliance policy found matching: $TargetPolicyName" -Type Warning
                return @()
            }
        }

        if ($policies.Count -eq 0) {
            Write-ColorOutput "No Windows 10/11 compliance policies found." -Type Warning
            return @()
        }

        Write-ColorOutput "Found $($policies.Count) Windows compliance $(if ($policies.Count -eq 1) { 'policy' } else { 'policies' }) to check." -Type Success
    }
    catch {
        Write-ColorOutput "Failed to retrieve compliance policies: $($_.Exception.Message)" -Type Error
        return @()
    }

    $results = @()

    $baselineSettings = @(
        $Requirements |
            Get-Member -MemberType NoteProperty |
            Where-Object { $_.Name -notin @('@odata.type', 'displayName', 'description', 'version', 'scheduledActionsForRule', 'validOperatingSystemBuildRanges', 'roleScopeTagIds') } |
            Select-Object -ExpandProperty Name
    )

    # passwordComplexity and passwordRequiredType are mutually exclusive in Microsoft Graph
    if (('passwordRequiredType' -in $baselineSettings) -and ('passwordComplexity' -in $baselineSettings)) {
        Write-ColorOutput "`nNote: Both 'passwordRequiredType' and 'passwordComplexity' detected in baseline." -Type Warning
        Write-ColorOutput "Skipping 'passwordComplexity' check (mutually exclusive with 'passwordRequiredType' in Graph API)." -Type Warning
        $baselineSettings = @($baselineSettings | Where-Object { $_ -ne 'passwordComplexity' })
    }

    foreach ($policy in $policies) {
        $currentPolicyName = [string]$policy['displayName']
        $policyId = [string]$policy['id']
        Write-ColorOutput "`nChecking policy: $currentPolicyName" -Type Info

        try {
            $detailUrl = "https://graph.microsoft.com/beta/deviceManagement/deviceCompliancePolicies/$policyId"
            $policyDetails = Invoke-MgGraphRequest -Method GET -Uri $detailUrl -ErrorAction Stop
        }
        catch {
            Write-ColorOutput "Failed to retrieve details for policy: $currentPolicyName" -Type Error
            continue
        }

        foreach ($setting in $baselineSettings) {
            $required = $Requirements.$setting
            $current = Get-PolicyPropertyValue -PolicyDetails $policyDetails -SettingName $setting
            $results += Test-Setting -PolicyName $currentPolicyName -SettingName $setting -CurrentValue $current -RequiredValue $required
        }
    }

    Write-ColorOutput "`n========================================" -Type Info
    Write-ColorOutput "  CHECK RESULTS" -Type Info
    Write-ColorOutput "========================================`n" -Type Info
    foreach ($r in $results) {
        $type = if ($r.Compliant) { 'Success' } else { 'Error' }
        $sym = if ($r.Compliant) { '[OK]' } else { '[X]' }
        Write-ColorOutput "$sym [$($r.Policy)] $($r.Setting)" -Type $type
        Write-ConsoleLine "    Current : $($r.CurrentValue)"
        Write-ConsoleLine "    Required: $($r.RequiredValue)"
        Write-ConsoleLine "    Status  : $($r.Status)"
    }

    $total = @($results).Count
    $passed = @($results | Where-Object { $_.Compliant }).Count
    $failed = $total - $passed
    $pct = if ($total -gt 0) { [math]::Round(($passed / $total) * 100, 2) } else { 0 }
    Write-ColorOutput "========================================" -Type Info
    Write-ColorOutput "  SUMMARY" -Type Info
    Write-ColorOutput "========================================" -Type Info
    Write-ConsoleLine "Total Checks : $total"
    Write-ColorOutput "Passed       : $passed" -Type Success
    if ($failed -gt 0) { Write-ColorOutput "Failed       : $failed" -Type Error } else { Write-ColorOutput "Failed       : $failed" -Type Success }
    Write-ConsoleLine "Compliance   : $pct%"
    if ($pct -eq 100) { Write-ColorOutput "`nStatus       : COMPLIANT [OK]" -Type Success } else { Write-ColorOutput "`nStatus       : NON-COMPLIANT [X]" -Type Error }
    Write-ColorOutput "========================================`n" -Type Info

    if ($ExportToCSV) {
        try {
            $results |
                Select-Object Policy, Setting, CurrentValue, RequiredValue, Status |
                Export-Csv -Path $script:CSVPath -NoTypeInformation -Encoding UTF8
            Write-ColorOutput "Results exported to: $script:CSVPath" -Type Success
        }
        catch {
            Write-ColorOutput "Failed to export CSV: $($_.Exception.Message)" -Type Error
        }
    }

    Write-ColorOutput "Generating HTML report..." -Type Info
    if (Export-HTMLReport -CheckResults $results -OutputPath $script:HTMLPath) {
        Write-ColorOutput "HTML report generated: $script:HTMLPath" -Type Success
        if (-not $NoBrowser) {
            try {
                Start-Process $script:HTMLPath -ErrorAction Stop
            }
            catch {
                Write-ColorOutput "Could not open report in browser: $($_.Exception.Message)" -Type Warning
            }
        }
        else {
            Write-ColorOutput "Browser opening skipped because -NoBrowser was specified." -Type Info
        }
    }

    return $results
}

# Main execution (skipped when dot-sourced for testing)
if ($MyInvocation.InvocationName -ne '.') {
    try {
        if ($script:DetailedLogging) {
            Write-ScriptLog "=== ASD Windows Compliance Policy Check Started ==="
            Write-ScriptLog "Script Version: $scriptVersion"
            Write-ScriptLog "PowerShell Version: $($PSVersionTable.PSVersion)"
            Write-ScriptLog "Log Path: $script:LogPath"
        }

        Write-ColorOutput "`n========================================" -Type Info
        Write-ColorOutput "  ASD Windows Compliance Policy Check" -Type Info
        Write-ColorOutput "========================================" -Type Info
        $isUrl = $script:BaselinePath -match '^https?://'
        if ($isUrl) {
            Write-ColorOutput "Baseline: GitHub (latest)" -Type Info
        }
        elseif (Test-Path -Path $script:BaselinePath) {
            Write-ColorOutput "Baseline: Local File (found)" -Type Success
        }
        else {
            Write-ColorOutput "Baseline: Local File (not found)" -Type Warning
        }
        Write-ColorOutput "Location: $script:BaselinePath" -Type Info
        Write-ColorOutput "Output:   $(Split-Path -Parent $script:HTMLPath)`n" -Type Info

        $baseline = Get-BaselineSetting -Path $BaselinePath
        if (-not $baseline) {
            Write-ColorOutput "Failed to load baseline settings. Cannot proceed." -Type Error
            exit 1
        }

        if (-not (Test-GraphModule -SkipInstall:$SkipModuleInstall)) {
            Write-ColorOutput "`nMicrosoft.Graph.Authentication module is required." -Type Error
            exit 1
        }

        if (-not (Connect-MSGraph)) {
            Write-ColorOutput "`nFailed to connect to Microsoft Graph." -Type Error
            exit 1
        }

        if (-not (Test-GraphPermission)) {
            Write-ColorOutput "`nInsufficient permissions to read compliance policies." -Type Error
            exit 1
        }

        $checkResults = Invoke-CompliancePolicyCheck -Requirements $baseline -TargetPolicyName $PolicyName -ExportToCSV:$ExportToCSV -NoBrowser:$NoBrowser
        Write-ColorOutput "`nScript completed." -Type Success

        if ($PassThru) {
            $checkResults
        }
    }
    catch {
        Write-ScriptLog "SCRIPT EXECUTION FAILED: $($_.Exception.Message)" -Level ERROR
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
        if ($script:DetailedLogging) {
            Write-ConsoleLine ""
            Write-ColorOutput "Detailed error log saved to: $script:LogPath" -Type Info
        }
        exit 1
    }
}
