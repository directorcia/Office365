<#
.SYNOPSIS
    Checks Exchange Online Remote Domain settings against ASD Blueprint for Secure Cloud requirements.

.DESCRIPTION
    asd-remotedomain-get.ps1 audits all Exchange Online Remote Domain configurations (including the
    'Default' domain and any custom remote domains) against the Australian Signals Directorate (ASD)
    Blueprint for Secure Cloud baseline. It compares 10 security settings per remote domain, generates
    a self-contained HTML compliance report, and optionally exports CSV, JSON, and a detailed log.

    The script is strictly read-only. It only calls Exchange Online read cmdlets:
      - Get-ConnectionInformation  (reuses an active session and checks session metadata)
      - Get-OrganizationConfig     (tenant display name and organization details)
      - Get-AcceptedDomain         (verifies the connected tenant against -TenantId)
      - Get-RemoteDomain           (retrieves all remote domain configurations)

    Sign-in options:
      - Default: reuses an existing connected Exchange Online session if one is active; otherwise
        initiates interactive Connect-ExchangeOnline sign-in.
      - -UseDeviceCode (alias -Device): device code sign-in for headless or remote sessions.
      - -ClientId (alias -AppId) with -TenantId (alias -Organization) and either
        -CertificateThumbprint or -CertificateFilePath (plus optional -CertificatePassword):
        app-only certificate sign-in.
      - -SkipConnection: requires an existing connected Exchange Online session and never signs in.
    The script disconnects from Exchange Online in its finally block ONLY when it created the
    connection itself.

    Tenant safety: when -TenantId (a tenant GUID or any accepted domain) is supplied, the script
    verifies the connected session against Get-ConnectionInformation, Get-OrganizationConfig, and
    Get-AcceptedDomain before collecting remote domains or writing any output file. On mismatch,
    it stops with exit code 1 and writes zero files.

    Baseline sources (in order of precedence):
      1. Custom local file or URL specified via -BaselinePath
      2. Default GitHub baseline:
         https://raw.githubusercontent.com/directorcia/bp/main/ASD/Exchange-Online/Mail-flow/remote-domains.json
      3. Built-in ASD Blueprint defaults (fallback if the baseline cannot be loaded; marks the run
         as Degraded)

    Reference: https://blueprint.asd.gov.au/configuration/exchange-online/mail-flow/remote-domains/

.PARAMETER ExportToCSV
    Export compliance check results to a CSV file in addition to the HTML report.

.PARAMETER CSVPath
    Custom path for the CSV export file (used when -ExportToCSV is specified).
    Supports relative paths and ~. Defaults to <OutputPath>/asd-remotedomain-get-<timestamp>.csv.

.PARAMETER BaselinePath
    Path or HTTP(S) URL to a baseline JSON file. Defaults to the official CIAOPS/ASD Blueprint
    GitHub URL for remote-domains.json.

.PARAMETER DetailedLogging
    Write a detailed execution log file once outputs are written.

.PARAMETER LogPath
    Custom path for the log file when -DetailedLogging is enabled. Supports relative paths and ~.
    Defaults to <OutputPath>/asd-remotedomain-get-<timestamp>.log.

.PARAMETER OutputPath
    Output directory for default HTML, CSV, JSON, and log files. Alias: OutputFolder.
    Supports relative paths and ~. Defaults to the parent directory of the script (or current
    working directory if the script path cannot be resolved).

.PARAMETER HTMLPath
    Custom file path for the HTML compliance report. Alias: HtmlReportPath. Supports relative
    paths and ~. Defaults to <OutputPath>/asd-remotedomain-get-<timestamp>.html.

.PARAMETER ExportJson
    Export structured compliance results, tenant metadata, and run status to a JSON file.

.PARAMETER JsonPath
    Custom file path for the JSON export when -ExportJson is specified. Supports relative paths
    and ~. Defaults to <OutputPath>/asd-remotedomain-get-<timestamp>.json.

.PARAMETER NoBrowser
    Do not open the HTML report in the default browser when the script finishes. Browser launch
    is also skipped automatically in non-interactive or headless Linux environments.

.PARAMETER TenantId
    Expected Exchange Online tenant, specified as a tenant GUID or any accepted domain (for
    example contoso.onmicrosoft.com or contoso.com). Aliases: Organization, TenantDomain.
    Verified before collecting data or writing files; required for app-only certificate auth.

.PARAMETER UseDeviceCode
    Sign in with the Exchange Online device code flow. Alias: Device.

.PARAMETER ClientId
    Application (client) ID for app-only certificate sign-in. Alias: AppId. Requires -TenantId
    and either -CertificateThumbprint or -CertificateFilePath.

.PARAMETER CertificateThumbprint
    Thumbprint of a certificate in the current user certificate store for app-only sign-in.

.PARAMETER CertificateFilePath
    Path to a PFX certificate file for app-only sign-in (supports ~ and relative paths).

.PARAMETER CertificatePassword
    Password for the PFX certificate file specified by -CertificateFilePath, as a SecureString.

.PARAMETER SkipConnection
    Reuse an existing connected Exchange Online session and never call Connect-ExchangeOnline.
    Exits with code 1 if no active Exchange Online session is found.

.PARAMETER FailOnNonCompliant
    Exit with code 2 if overall compliance is less than 100%.

.PARAMETER FailOnDegraded
    Exit with code 2 if the run completed in a degraded state (for example, the remote baseline
    could not be loaded and built-in ASD Blueprint defaults were used instead).

.PARAMETER PassThru
    Return a structured summary object containing tenant metadata, compliance totals, degraded
    status, output paths, and per-domain check results to the pipeline.

.EXAMPLE
    .\asd-remotedomain-get.ps1

    Connects to Exchange Online (or reuses an active session), downloads the latest ASD Blueprint
    baseline from GitHub, evaluates all remote domains, and writes an HTML report.

.EXAMPLE
    .\asd-remotedomain-get.ps1 -ExportToCSV -ExportJson -OutputPath "~/reports/exo" -NoBrowser

    Writes HTML, CSV, and JSON reports into ~/reports/exo without launching a browser.

.EXAMPLE
    .\asd-remotedomain-get.ps1 -TenantId "contoso.onmicrosoft.com" -SkipConnection -NoBrowser -FailOnNonCompliant

    Reuses an existing Exchange Online session, verifies it belongs to contoso.onmicrosoft.com,
    writes the HTML report, and exits with code 2 if any remote domain setting is non-compliant.

.EXAMPLE
    .\asd-remotedomain-get.ps1 -ClientId $appId -TenantId "contoso.onmicrosoft.com" -CertificateFilePath "~/exo.pfx" -CertificatePassword $securePass -NoBrowser

    Connects headless with app-only certificate authentication, audits all remote domains, and
    disconnects cleanly on exit.

.EXAMPLE
    .\asd-remotedomain-get.ps1 -BaselinePath ".\custom-remote-domains.json" -ExportToCSV -DetailedLogging

    Evaluates remote domains against a local custom baseline JSON file with CSV and log output.

.OUTPUTS
    None by default. With -PassThru, returns a PSCustomObject containing run metadata, tenant
    details, compliance summary, output file paths, and per-domain check results.

.NOTES
    Author: CIAOPS
    Version: 2.0

    Requirements:
    - Windows PowerShell 5.1 or PowerShell 7+ (Windows, Linux, or macOS)
    - ExchangeOnlineManagement PowerShell module (3.x recommended)
    - Exchange Online read-only role (one of):
      * Exchange Administrator
      * Global Administrator
      * Global Reader
      * View-Only Organization Management
      * Compliance Administrator

    Exit Codes:
      0  Success (completed cleanly; non-compliant or degraded runs also exit 0 unless
         -FailOnNonCompliant or -FailOnDegraded is specified)
      1  Failure (invalid parameters, missing module, connection failure, tenant mismatch,
         insufficient permissions, no remote domains retrieved, or report write failure)
      2  Non-compliant with -FailOnNonCompliant, or degraded with -FailOnDegraded

.LINK
    https://github.com/directorcia/Office365/wiki/ASD-Remote-Domain-Configuration-Check

.LINK
    https://blueprint.asd.gov.au/configuration/exchange-online/mail-flow/remote-domains/

.LINK
    https://github.com/directorcia/bp/wiki/Exchange-Online-Remote-Domain-Security-Controls
#>

[CmdletBinding()]
param(
    [switch]$ExportToCSV,

    [string]$CSVPath,

    [Parameter(HelpMessage = 'Path or URL to baseline JSON file. Defaults to GitHub URL for latest ASD Blueprint settings.')]
    [string]$BaselinePath,

    [Parameter(HelpMessage = 'Enable detailed logging to file.')]
    [switch]$DetailedLogging,

    [Parameter(HelpMessage = 'Path to log file. Defaults to output directory with timestamp.')]
    [string]$LogPath,

    [Alias('OutputFolder')]
    [string]$OutputPath,

    [Alias('HtmlReportPath')]
    [string]$HTMLPath,

    [switch]$ExportJson,

    [string]$JsonPath,

    [switch]$NoBrowser,

    [Alias('Organization', 'TenantDomain')]
    [string]$TenantId,

    [Alias('Device')]
    [switch]$UseDeviceCode,

    [Alias('AppId')]
    [string]$ClientId,

    [string]$CertificateThumbprint,

    [string]$CertificateFilePath,

    [securestring]$CertificatePassword,

    [switch]$SkipConnection,

    [switch]$FailOnNonCompliant,

    [switch]$FailOnDegraded,

    [switch]$PassThru
)

Set-StrictMode -Version Latest

#region Script State
$script:ScriptVersion = '2.0'
$script:ScriptName = 'ASD Remote Domains Check'
$script:DefaultGitHubUrl = 'https://raw.githubusercontent.com/directorcia/bp/main/ASD/Exchange-Online/Mail-flow/remote-domains.json'
$script:BaselineSourcePath = if ([string]::IsNullOrWhiteSpace($BaselinePath)) { $script:DefaultGitHubUrl } else { $BaselinePath }
$script:BaselineLoaded = $false
$script:ConnectedByScript = $false
$script:Degraded = $false
$script:DegradedReasons = [System.Collections.Generic.List[string]]::new()
$script:LogBuffer = [System.Collections.Generic.List[string]]::new()
$script:RunTimestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
#endregion

#region Helper Functions
function Write-LogEntry {
    <#
    .SYNOPSIS
        Buffers a timestamped log entry in memory (flushed only once outputs are written).
    #>
    param(
        [AllowEmptyString()]
        [string]$Message,

        [ValidateSet('INFO', 'WARN', 'ERROR')]
        [string]$Level = 'INFO'
    )

    if ($DetailedLogging) {
        $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        $script:LogBuffer.Add("[$timestamp] [$Level] $Message")
    }
}

function Write-ColorOutput {
    <#
    .SYNOPSIS
        Writes coloured console output (the single place the script calls Write-Host).
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Coloured interactive console output. Write-Host writes to the information stream (6) in PowerShell 5+, so it can still be captured or silenced.')]
    param(
        [AllowEmptyString()]
        [string]$Message = '',

        [ValidateSet('Success', 'Warning', 'Error', 'Info', 'Plain')]
        [string]$Type = 'Info'
    )

    $logLevel = switch ($Type) {
        'Warning' { 'WARN' }
        'Error'   { 'ERROR' }
        default   { 'INFO' }
    }
    Write-LogEntry -Message $Message -Level $logLevel

    switch ($Type) {
        'Success' { Write-Host $Message -ForegroundColor Green }
        'Warning' { Write-Host $Message -ForegroundColor Yellow }
        'Error'   { Write-Host $Message -ForegroundColor Red }
        'Info'    { Write-Host $Message -ForegroundColor Cyan }
        default   { Write-Host $Message }
    }
}

function ConvertTo-HtmlText {
    <#
    .SYNOPSIS
        HTML-encodes dynamic values before inserting them into report markup.
    #>
    param(
        [AllowNull()]
        [object]$Value
    )

    if ($null -eq $Value) {
        return ''
    }

    return [System.Net.WebUtility]::HtmlEncode([string]$Value)
}

function Resolve-ExpandedPath {
    <#
    .SYNOPSIS
        Expands a leading ~ and resolves relative paths against the current working directory.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )

    $expanded = $Path.Trim()
    if ($expanded -eq '~') {
        $expanded = $HOME
    }
    elseif ($expanded -match '^~[\\/]') {
        $expanded = Join-Path -Path $HOME -ChildPath $expanded.Substring(2)
    }

    if ([System.IO.Path]::IsPathRooted($expanded)) {
        return [System.IO.Path]::GetFullPath($expanded)
    }

    return [System.IO.Path]::GetFullPath((Join-Path -Path (Get-Location).ProviderPath -ChildPath $expanded))
}

function Resolve-OutputFilePath {
    <#
    .SYNOPSIS
        Resolves a file path for HTML, CSV, JSON, or log output using an optional override or base folder.
    #>
    param(
        [string]$ExplicitPath,
        [Parameter(Mandatory)]
        [string]$BaseFolder,
        [Parameter(Mandatory)]
        [string]$DefaultFileName
    )

    if ([string]::IsNullOrWhiteSpace($ExplicitPath)) {
        return Join-Path -Path $BaseFolder -ChildPath $DefaultFileName
    }

    $resolved = Resolve-ExpandedPath -Path $ExplicitPath
    if (Test-Path -LiteralPath $resolved -PathType Container) {
        return Join-Path -Path $resolved -ChildPath $DefaultFileName
    }

    return $resolved
}

function Test-IsHeadlessEnvironment {
    <#
    .SYNOPSIS
        Returns $true when launching a desktop browser should be skipped automatically.
    #>
    if (-not [System.Environment]::UserInteractive) {
        return $true
    }

    $isLinuxHost = $false
    if (Test-Path -Path 'Variable:\IsLinux') {
        $isLinuxHost = [bool](Get-Variable -Name 'IsLinux' -ValueOnly)
    }

    if ($isLinuxHost) {
        if ([string]::IsNullOrWhiteSpace($env:DISPLAY) -and [string]::IsNullOrWhiteSpace($env:WAYLAND_DISPLAY)) {
            return $true
        }
    }

    return $false
}

function Get-BaselineSourceDisplay {
    <#
    .SYNOPSIS
        Returns a plain-text display label for the baseline source used in this run.
    #>
    param(
        [string]$SourcePath,
        [bool]$LoadedFromExternalSource
    )

    if (-not $LoadedFromExternalSource) {
        return 'Built-in ASD Blueprint Defaults (Fallback)'
    }

    if ($SourcePath -match '^https?://') {
        try {
            $uri = [System.Uri]$SourcePath
            $fileName = if ($uri.Segments.Count -gt 0) { $uri.Segments[-1] } else { $uri.AbsolutePath }
            if ([string]::IsNullOrWhiteSpace($fileName)) {
                $fileName = $uri.Host
            }
            return "$fileName (Online)"
        }
        catch {
            return "$SourcePath (Online)"
        }
    }

    return "$(Split-Path -Leaf $SourcePath) (Local)"
}

function Get-BuiltInBaselineRecord {
    <#
    .SYNOPSIS
        Returns the built-in ASD Blueprint for Secure Cloud default remote domain baseline.
    #>
    return [pscustomobject]@{
        Identity                          = 'Default'
        DomainName                        = '*'
        AllowedOOFType                    = 'External'
        AutoReplyEnabled                  = $false
        AutoForwardEnabled                = $false
        DeliveryReportEnabled             = $false
        NDRRequired                       = $false
        MeetingForwardNotificationEnabled = $false
        TNEFEnabled                       = $null
        CharacterSet                      = $null
        NonMIMECharacterSet               = $null
    }
}

function Test-BaselineSchema {
    <#
    .SYNOPSIS
        Validates that a parsed baseline JSON object or array contains all required ASD fields.
    #>
    param(
        [AllowNull()]
        [object]$Baseline
    )

    if ($null -eq $Baseline -or $Baseline -is [string] -or $Baseline -is [ValueType]) {
        return $false
    }

    $records = @($Baseline)
    if ($records.Count -lt 1) {
        return $false
    }

    $requiredFields = @(
        @{ Path = 'Identity'; Description = 'Remote domain identity (Default)' }
        @{ Path = 'DomainName'; Description = 'Domain name pattern' }
        @{ Path = 'AllowedOOFType'; Description = 'Out of Office type' }
        @{ Path = 'AutoReplyEnabled'; Description = 'Automatic replies allowed' }
        @{ Path = 'AutoForwardEnabled'; Description = 'Automatic forwarding allowed' }
        @{ Path = 'DeliveryReportEnabled'; Description = 'Delivery reports allowed' }
        @{ Path = 'NDRRequired'; Aliases = @('NDREnabled'); Description = 'Non-delivery reports allowed' }
        @{ Path = 'MeetingForwardNotificationEnabled'; Description = 'Meeting forward notifications' }
        @{ Path = 'TNEFEnabled'; Description = 'TNEF (Rich Text)' }
        @{ Path = 'CharacterSet'; Description = 'MIME character set' }
        @{ Path = 'NonMIMECharacterSet'; Description = 'Non-MIME character set' }
    )

    $firstRecord = $records[0]
    if ($null -eq $firstRecord -or $firstRecord -is [string] -or $firstRecord -is [ValueType]) {
        return $false
    }

    $properties = @($firstRecord.PSObject.Properties.Name)
    $missingFields = [System.Collections.Generic.List[hashtable]]::new()

    foreach ($field in $requiredFields) {
        $found = ($properties -contains $field.Path)
        if (-not $found -and $field.ContainsKey('Aliases')) {
            foreach ($alias in $field.Aliases) {
                if ($properties -contains $alias) {
                    $found = $true
                    break
                }
            }
        }

        if (-not $found) {
            $missingFields.Add(@{
                Path        = $field.Path
                Description = $field.Description
            })
        }
    }

    if ($missingFields.Count -gt 0) {
        Write-ColorOutput "`n===================================================" -Type Error
        Write-ColorOutput 'BASELINE JSON SCHEMA VALIDATION FAILED' -Type Error
        Write-ColorOutput '===================================================' -Type Error
        Write-ColorOutput 'Missing required fields:' -Type Error
        foreach ($missing in $missingFields) {
            Write-ColorOutput "  - $($missing.Path): $($missing.Description)" -Type Plain
        }
        Write-ColorOutput 'The baseline JSON does not match the expected schema; falling back to built-in ASD defaults.' -Type Warning
        return $false
    }

    return $true
}

function ConvertTo-BaselineHashtable {
    <#
    .SYNOPSIS
        Normalizes a baseline record into a standard hashtable.
    #>
    param(
        [Parameter(Mandatory)]
        [object]$Record
    )

    $propNames = @($Record.PSObject.Properties.Name)
    $ndrValue = if ($propNames -contains 'NDRRequired') {
        $Record.NDRRequired
    }
    elseif ($propNames -contains 'NDREnabled') {
        $Record.NDREnabled
    }
    else {
        $false
    }

    return @{
        Name                              = $Record.Identity
        DomainName                        = $Record.DomainName
        AllowedOOFType                    = $Record.AllowedOOFType
        AutoReplyEnabled                  = $Record.AutoReplyEnabled
        AutoForwardEnabled                = $Record.AutoForwardEnabled
        DeliveryReportEnabled             = $Record.DeliveryReportEnabled
        NDRRequired                       = $ndrValue
        MeetingForwardNotificationEnabled = $Record.MeetingForwardNotificationEnabled
        TNEFEnabled                       = $Record.TNEFEnabled
        CharacterSet                      = $Record.CharacterSet
        NonMIMECharacterSet               = $Record.NonMIMECharacterSet
    }
}

function Get-BaselineSetting {
    <#
    .SYNOPSIS
        Loads the ASD remote domain baseline from a URL or local JSON file, falling back to built-in defaults.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )

    Write-LogEntry -Message "Starting baseline settings load from: $Path" -Level 'INFO'
    $script:BaselineLoaded = $false
    $isUrl = $Path -match '^https?://'
    $records = @()

    try {
        $raw = if ($isUrl) {
            Write-Progress -Activity 'Loading Baseline' -Status 'Downloading baseline JSON...' -PercentComplete 20
            $requestParams = @{
                Uri         = $Path
                ErrorAction = 'Stop'
            }
            if ($PSVersionTable.PSVersion.Major -lt 6) {
                $requestParams['UseBasicParsing'] = $true
            }
            (Invoke-WebRequest @requestParams).Content
        }
        else {
            Write-Progress -Activity 'Loading Baseline' -Status 'Reading local baseline file...' -PercentComplete 20
            $resolvedBaseline = Resolve-ExpandedPath -Path $Path
            Get-Content -LiteralPath $resolvedBaseline -Raw -ErrorAction Stop
        }

        Write-Progress -Activity 'Loading Baseline' -Status 'Parsing JSON...' -PercentComplete 50
        $parsed = @($raw | ConvertFrom-Json -ErrorAction Stop)
        if (-not (Test-BaselineSchema -Baseline $parsed)) {
            throw 'Baseline JSON schema invalid.'
        }

        $defaultRecord = $parsed | Where-Object { $_.Identity -eq 'Default' } | Select-Object -First 1
        if ($null -eq $defaultRecord) {
            throw "No 'Default' identity record found in baseline."
        }

        $records = $parsed
        $script:BaselineLoaded = $true
        Write-Progress -Activity 'Loading Baseline' -Completed
        Write-ColorOutput 'Baseline loaded successfully.' -Type Success
    }
    catch {
        Write-Progress -Activity 'Loading Baseline' -Completed
        $reason = "Failed to load baseline from '$Path': $($_.Exception.Message). Using built-in ASD Blueprint defaults."
        $script:Degraded = $true
        $script:DegradedReasons.Add($reason)
        Write-ColorOutput $reason -Type Warning
        $records = @(Get-BuiltInBaselineRecord)
        $script:BaselineLoaded = $false
    }

    $byIdentity = @{}
    foreach ($rec in $records) {
        if (-not [string]::IsNullOrWhiteSpace([string]$rec.Identity)) {
            $byIdentity[[string]$rec.Identity] = ConvertTo-BaselineHashtable -Record $rec
        }
    }

    return @{
        Default    = $byIdentity['Default']
        ByIdentity = $byIdentity
    }
}

function Test-ParameterCombination {
    <#
    .SYNOPSIS
        Validates authentication parameter combinations before connecting or writing any files.
    #>
    param(
        [switch]$SkipConnection,
        [switch]$UseDeviceCode,
        [string]$ClientId,
        [string]$TenantId,
        [string]$CertificateThumbprint,
        [string]$CertificateFilePath,
        [securestring]$CertificatePassword
    )

    $hasCertParam = (
        -not [string]::IsNullOrWhiteSpace($ClientId) -or
        -not [string]::IsNullOrWhiteSpace($CertificateThumbprint) -or
        -not [string]::IsNullOrWhiteSpace($CertificateFilePath) -or
        $null -ne $CertificatePassword
    )

    if ($SkipConnection -and ($UseDeviceCode -or $hasCertParam)) {
        Write-ColorOutput 'Invalid parameters: -SkipConnection cannot be combined with -UseDeviceCode or certificate authentication parameters.' -Type Error
        return $false
    }

    if ($UseDeviceCode -and $hasCertParam) {
        Write-ColorOutput 'Invalid parameters: -UseDeviceCode cannot be combined with certificate authentication parameters.' -Type Error
        return $false
    }

    if ($hasCertParam) {
        if ([string]::IsNullOrWhiteSpace($ClientId)) {
            Write-ColorOutput 'Invalid parameters: -ClientId (or -AppId) is required for certificate authentication.' -Type Error
            return $false
        }
        if ([string]::IsNullOrWhiteSpace($TenantId)) {
            Write-ColorOutput 'Invalid parameters: -TenantId (or -Organization) is required for certificate authentication.' -Type Error
            return $false
        }
        $hasThumb = -not [string]::IsNullOrWhiteSpace($CertificateThumbprint)
        $hasFile = -not [string]::IsNullOrWhiteSpace($CertificateFilePath)
        if ($hasThumb -and $hasFile) {
            Write-ColorOutput 'Invalid parameters: specify either -CertificateThumbprint or -CertificateFilePath, not both.' -Type Error
            return $false
        }
        if (-not $hasThumb -and -not $hasFile) {
            Write-ColorOutput 'Invalid parameters: certificate authentication requires either -CertificateThumbprint or -CertificateFilePath.' -Type Error
            return $false
        }
        if ($hasFile) {
            $resolvedCertPath = Resolve-ExpandedPath -Path $CertificateFilePath
            if (-not (Test-Path -LiteralPath $resolvedCertPath -PathType Leaf)) {
                Write-ColorOutput "Certificate file not found: $resolvedCertPath" -Type Error
                return $false
            }
        }
    }

    return $true
}

function Test-ExchangeModule {
    <#
    .SYNOPSIS
        Ensures the ExchangeOnlineManagement module is installed and imported.
    #>
    Write-ColorOutput 'Checking for ExchangeOnlineManagement module...' -Type Info

    if (Get-Module -Name ExchangeOnlineManagement) {
        Write-ColorOutput 'ExchangeOnlineManagement module already loaded.' -Type Success
        return $true
    }

    if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
        Write-ColorOutput 'ExchangeOnlineManagement module not found.' -Type Error
        Write-ColorOutput 'Install it with: Install-Module -Name ExchangeOnlineManagement -Scope CurrentUser' -Type Warning
        return $false
    }

    Write-ColorOutput 'Loading ExchangeOnlineManagement module...' -Type Info
    try {
        Import-Module -Name ExchangeOnlineManagement -ErrorAction Stop
        Write-ColorOutput 'ExchangeOnlineManagement module loaded successfully.' -Type Success
        return $true
    }
    catch {
        Write-ColorOutput "Failed to load ExchangeOnlineManagement module: $($_.Exception.Message)" -Type Error
        return $false
    }
}

function Get-ActiveExoConnection {
    <#
    .SYNOPSIS
        Returns the most recent connected Exchange Online (non-EOP) session, or $null if none exists.
    #>
    try {
        $connections = @(
            Get-ConnectionInformation -ErrorAction Stop |
                Where-Object {
                    $null -ne $_ -and
                    [string]$_.State -eq 'Connected' -and
                    -not [bool]$_.IsEopSession
                }
        )
        if ($connections.Count -gt 0) {
            return $connections[$connections.Count - 1]
        }
    }
    catch {
        Write-LogEntry -Message "Get-ConnectionInformation check failed: $($_.Exception.Message)" -Level 'WARN'
    }

    return $null
}

function Connect-ExoSession {
    <#
    .SYNOPSIS
        Reuses an active Exchange Online session or connects using the requested authentication flow.
    #>
    param(
        [switch]$SkipConnection,
        [switch]$UseDeviceCode,
        [string]$ClientId,
        [string]$TenantId,
        [string]$CertificateThumbprint,
        [string]$CertificateFilePath,
        [securestring]$CertificatePassword
    )

    Write-ColorOutput "`nChecking Exchange Online connection..." -Type Info

    $existing = Get-ActiveExoConnection
    if ($null -ne $existing) {
        Write-ColorOutput 'Reusing existing Exchange Online session.' -Type Success
        $script:ConnectedByScript = $false
        return $true
    }

    if ($SkipConnection) {
        Write-ColorOutput 'No active Exchange Online session found and -SkipConnection was specified.' -Type Error
        return $false
    }

    $connectParams = @{
        ShowBanner  = $false
        ErrorAction = 'Stop'
    }

    if (-not [string]::IsNullOrWhiteSpace($ClientId)) {
        $connectParams['AppId'] = $ClientId
        $connectParams['Organization'] = $TenantId
        if (-not [string]::IsNullOrWhiteSpace($CertificateThumbprint)) {
            $connectParams['CertificateThumbprint'] = $CertificateThumbprint
        }
        else {
            $connectParams['CertificateFilePath'] = Resolve-ExpandedPath -Path $CertificateFilePath
            if ($null -ne $CertificatePassword) {
                $connectParams['CertificatePassword'] = $CertificatePassword
            }
        }
        Write-ColorOutput "Connecting to Exchange Online using app-only certificate authentication ($TenantId)..." -Type Info
    }
    elseif ($UseDeviceCode) {
        $connectParams['Device'] = $true
        if (-not [string]::IsNullOrWhiteSpace($TenantId)) {
            $connectParams['Organization'] = $TenantId
        }
        Write-ColorOutput 'Connecting to Exchange Online using device code authentication...' -Type Info
    }
    else {
        if (-not [string]::IsNullOrWhiteSpace($TenantId)) {
            $connectParams['Organization'] = $TenantId
        }
        Write-ColorOutput 'Not connected. Connecting to Exchange Online...' -Type Info
    }

    try {
        Connect-ExchangeOnline @connectParams
        $script:ConnectedByScript = $true
        Write-ColorOutput 'Successfully connected to Exchange Online.' -Type Success
        return $true
    }
    catch {
        Write-ColorOutput "Failed to connect to Exchange Online: $($_.Exception.Message)" -Type Error
        return $false
    }
}

function Disconnect-ExoIfOwned {
    <#
    .SYNOPSIS
        Disconnects from Exchange Online only if this script opened the session.
    #>
    if ($script:ConnectedByScript) {
        try {
            Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop | Out-Null
            Write-ColorOutput 'Disconnected from Exchange Online.' -Type Info
        }
        catch {
            Write-LogEntry -Message "Disconnect-ExchangeOnline failed: $($_.Exception.Message)" -Level 'WARN'
        }
        $script:ConnectedByScript = $false
    }
}

function Exit-Script {
    <#
    .SYNOPSIS
        Disconnects (if owned) and exits with the specified exit code.
    #>
    param(
        [int]$Code = 0
    )

    Disconnect-ExoIfOwned
    exit $Code
}

function Test-ExoTenantMatch {
    <#
    .SYNOPSIS
        Verifies the connected Exchange Online session belongs to -TenantId (if specified) and returns tenant info.
    #>
    param(
        [string]$ExpectedTenant
    )

    $conn = Get-ActiveExoConnection
    $tenantGuid = if ($null -ne $conn -and $conn.PSObject.Properties.Name -contains 'TenantID') { [string]$conn.TenantID } else { '' }
    $connOrg = if ($null -ne $conn -and $conn.PSObject.Properties.Name -contains 'Organization') { [string]$conn.Organization } else { '' }
    $connectedAccount = if ($null -ne $conn -and $conn.PSObject.Properties.Name -contains 'UserPrincipalName') { [string]$conn.UserPrincipalName } else { '' }

    $orgConfig = $null
    $orgDisplayName = ''
    $orgDomain = ''
    try {
        $orgConfig = Get-OrganizationConfig -ErrorAction Stop
        if ($null -ne $orgConfig) {
            if ($orgConfig.PSObject.Properties.Name -contains 'DisplayName' -and -not [string]::IsNullOrWhiteSpace([string]$orgConfig.DisplayName)) {
                $orgDisplayName = [string]$orgConfig.DisplayName
            }
            if ($orgConfig.PSObject.Properties.Name -contains 'OrganizationalUnitRoot' -and -not [string]::IsNullOrWhiteSpace([string]$orgConfig.OrganizationalUnitRoot)) {
                $orgDomain = [string]$orgConfig.OrganizationalUnitRoot
            }
            elseif ($orgConfig.PSObject.Properties.Name -contains 'Name' -and -not [string]::IsNullOrWhiteSpace([string]$orgConfig.Name)) {
                $orgDomain = [string]$orgConfig.Name
            }
            elseif ($orgConfig.PSObject.Properties.Name -contains 'OrganizationId' -and -not [string]::IsNullOrWhiteSpace([string]$orgConfig.OrganizationId)) {
                $parts = [string]$orgConfig.OrganizationId -split '/'
                if ($parts.Count -gt 1) {
                    $orgDomain = $parts[1]
                }
            }
        }
    }
    catch {
        Write-LogEntry -Message "Get-OrganizationConfig lookup failed: $($_.Exception.Message)" -Level 'WARN'
        if ([string]::IsNullOrWhiteSpace($ExpectedTenant)) {
            $script:Degraded = $true
            $script:DegradedReasons.Add("Organization metadata lookup failed: $($_.Exception.Message)")
        }
    }

    if ([string]::IsNullOrWhiteSpace($orgDomain) -and -not [string]::IsNullOrWhiteSpace($connOrg)) {
        $orgDomain = $connOrg
    }

    $acceptedDomains = [System.Collections.Generic.List[string]]::new()
    if (-not [string]::IsNullOrWhiteSpace($ExpectedTenant)) {
        $expected = $ExpectedTenant.Trim().ToLowerInvariant()
        $candidates = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

        if (-not [string]::IsNullOrWhiteSpace($tenantGuid)) { [void]$candidates.Add($tenantGuid.Trim()) }
        if (-not [string]::IsNullOrWhiteSpace($connOrg)) { [void]$candidates.Add($connOrg.Trim()) }
        if (-not [string]::IsNullOrWhiteSpace($orgDomain)) { [void]$candidates.Add($orgDomain.Trim()) }

        try {
            $domains = @(Get-AcceptedDomain -ErrorAction Stop)
            foreach ($d in $domains) {
                if ($null -ne $d -and -not [string]::IsNullOrWhiteSpace([string]$d.DomainName)) {
                    $domainText = ([string]$d.DomainName).Trim()
                    $acceptedDomains.Add($domainText)
                    [void]$candidates.Add($domainText)
                }
            }
        }
        catch {
            Write-LogEntry -Message "Get-AcceptedDomain failed during tenant verification: $($_.Exception.Message)" -Level 'WARN'
        }

        if ($candidates.Count -eq 0) {
            Write-ColorOutput "Tenant verification failed: could not determine the connected tenant to match '$ExpectedTenant'." -Type Error
            return [pscustomobject]@{
                Matched          = $false
                TenantId         = $tenantGuid
                DisplayName      = $orgDisplayName
                Domain           = $orgDomain
                ConnectedAccount = $connectedAccount
                AcceptedDomains  = @($acceptedDomains)
            }
        }

        if (-not $candidates.Contains($expected)) {
            $actualSummary = if (-not [string]::IsNullOrWhiteSpace($orgDomain)) { $orgDomain } elseif (-not [string]::IsNullOrWhiteSpace($tenantGuid)) { $tenantGuid } else { 'unknown' }
            Write-ColorOutput "Tenant mismatch: expected '$ExpectedTenant', but connected session belongs to '$actualSummary' (TenantId: $tenantGuid)." -Type Error
            return [pscustomobject]@{
                Matched          = $false
                TenantId         = $tenantGuid
                DisplayName      = $orgDisplayName
                Domain           = $orgDomain
                ConnectedAccount = $connectedAccount
                AcceptedDomains  = @($acceptedDomains)
            }
        }

        Write-ColorOutput "Tenant verified: $ExpectedTenant" -Type Success
    }

    return [pscustomobject]@{
        Matched          = $true
        TenantId         = $tenantGuid
        DisplayName      = $orgDisplayName
        Domain           = $orgDomain
        ConnectedAccount = $connectedAccount
        AcceptedDomains  = @($acceptedDomains)
    }
}

function Test-ExchangePermission {
    <#
    .SYNOPSIS
        Verifies that the connected session can read Exchange Online remote domains.
    #>
    Write-ColorOutput "`nValidating Exchange Online permissions..." -Type Info

    try {
        $domains = @(Get-RemoteDomain -ErrorAction Stop)
        if ($domains.Count -eq 0) {
            Write-ColorOutput 'No remote domains were returned by Get-RemoteDomain.' -Type Error
            return [pscustomobject]@{
                Authorized    = $false
                RemoteDomains = @()
            }
        }

        Write-ColorOutput 'Permission validation passed.' -Type Success
        return [pscustomobject]@{
            Authorized    = $true
            RemoteDomains = $domains
        }
    }
    catch {
        $errorMessage = $_.Exception.Message
        if ($errorMessage -match 'Access.*Denied|not have permission|Insufficient|Unauthorized|Authorization|forbidden') {
            Write-ColorOutput "`n===================================================" -Type Error
            Write-ColorOutput 'INSUFFICIENT PERMISSIONS' -Type Error
            Write-ColorOutput '===================================================' -Type Error
            Write-ColorOutput 'This script requires Exchange Online read permissions (one of):' -Type Warning
            Write-ColorOutput '  - Exchange Administrator' -Type Plain
            Write-ColorOutput '  - Global Administrator' -Type Plain
            Write-ColorOutput '  - Global Reader' -Type Plain
            Write-ColorOutput '  - View-Only Organization Management' -Type Plain
            Write-ColorOutput '  - Compliance Administrator' -Type Plain
            Write-ColorOutput "Error Details: $errorMessage" -Type Warning
        }
        else {
            Write-ColorOutput "Permission check failed: $errorMessage" -Type Error
            Write-ColorOutput 'Please verify your Exchange Online connection and try again.' -Type Warning
        }

        return [pscustomobject]@{
            Authorized    = $false
            RemoteDomains = @()
        }
    }
}

function Test-RemoteDomainSetting {
    <#
    .SYNOPSIS
        Evaluates a single remote domain property against its ASD Blueprint requirement.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$DomainIdentity,

        [AllowNull()]
        [string]$DomainPattern,

        [Parameter(Mandatory)]
        [string]$SettingName,

        [AllowNull()]
        [object]$CurrentValue,

        [AllowNull()]
        [object]$RequiredValue,

        [Parameter(Mandatory)]
        [string]$Description
    )

    $isCompliant = $false

    if ($null -eq $RequiredValue) {
        # Null requirement in ASD baseline means "Not enforced / Follow defaults"
        $isCompliant = $true
    }
    elseif ($null -eq $CurrentValue) {
        $isCompliant = $false
    }
    elseif ($RequiredValue -is [bool] -and $CurrentValue -is [bool]) {
        $isCompliant = ($CurrentValue -eq $RequiredValue)
    }
    else {
        $currentStr = ([string]$CurrentValue).Trim()
        $requiredStr = ([string]$RequiredValue).Trim()
        $isCompliant = $currentStr.Equals($requiredStr, [System.StringComparison]::OrdinalIgnoreCase)
    }

    $currentDisplay = if ($null -eq $CurrentValue -or [string]::IsNullOrWhiteSpace([string]$CurrentValue)) {
        'Not set (null)'
    }
    else {
        [string]$CurrentValue
    }

    $requiredDisplay = if ($null -eq $RequiredValue) {
        'Not set (null)'
    }
    else {
        [string]$RequiredValue
    }

    $status = if ($isCompliant) { 'PASS' } else { 'FAIL' }
    Write-LogEntry -Message "[$DomainIdentity] Check: $SettingName - Current: $currentDisplay, Required: $requiredDisplay, Status: $status" -Level $(if ($isCompliant) { 'INFO' } else { 'WARN' })

    return [pscustomobject]@{
        Domain        = $DomainIdentity
        DomainName    = $DomainPattern
        Setting       = $SettingName
        Description   = $Description
        CurrentValue  = $currentDisplay
        RequiredValue = $requiredDisplay
        Compliant     = $isCompliant
        Status        = $status
    }
}

function Export-HtmlReport {
    <#
    .SYNOPSIS
        Generates and writes the self-contained HTML compliance report.
    #>
    param(
        [Parameter(Mandatory)]
        [array]$AllDomainResults,

        [Parameter(Mandatory)]
        [string]$ReportPath,

        [Parameter(Mandatory)]
        [pscustomobject]$TenantInfo
    )

    $totalAllChecks = 0
    $totalAllPassed = 0
    foreach ($dr in $AllDomainResults) {
        $totalAllChecks += [int]$dr.TotalChecks
        $totalAllPassed += [int]$dr.PassedChecks
    }
    $totalAllFailed = $totalAllChecks - $totalAllPassed
    $overallCompliance = if ($totalAllChecks -gt 0) { [math]::Round(($totalAllPassed / $totalAllChecks) * 100, 2) } else { 0 }
    $overallStatus = if ($overallCompliance -eq 100) { 'COMPLIANT' } else { 'NON-COMPLIANT' }
    $statusColor = if ($overallCompliance -eq 100) { '#28a745' } else { '#dc3545' }

    $tenantHeaderParts = [System.Collections.Generic.List[string]]::new()
    if (-not [string]::IsNullOrWhiteSpace($TenantInfo.DisplayName)) {
        $tenantHeaderParts.Add($TenantInfo.DisplayName)
    }
    if (-not [string]::IsNullOrWhiteSpace($TenantInfo.Domain) -and $TenantInfo.Domain -ne $TenantInfo.DisplayName) {
        $tenantHeaderParts.Add($TenantInfo.Domain)
    }
    $tenantLabel = $tenantHeaderParts -join ' - '
    $domainHtml = if (-not [string]::IsNullOrWhiteSpace($tenantLabel)) {
        $encodedTenantLabel = ConvertTo-HtmlText $tenantLabel
        "<p style='margin-top:6px;font-size:1.05em;font-weight:600'>$encodedTenantLabel</p>"
    }
    else {
        ''
    }

    $reportDate = ConvertTo-HtmlText (Get-Date -Format 'dd MMMM yyyy - HH:mm:ss')
    $domainNames = @($AllDomainResults | ForEach-Object { [string]$_.Domain.Identity })
    $domainsCheckedDisplay = ConvertTo-HtmlText ($domainNames -join ', ')
    $baselineSourceDisplay = ConvertTo-HtmlText (Get-BaselineSourceDisplay -SourcePath $script:BaselineSourcePath -LoadedFromExternalSource $script:BaselineLoaded)
    $tenantIdDisplay = if (-not [string]::IsNullOrWhiteSpace($TenantInfo.TenantId)) { ConvertTo-HtmlText $TenantInfo.TenantId } else { 'Unavailable' }

    $degradedBanner = ''
    if ($script:Degraded) {
        $reasonsHtml = ($script:DegradedReasons | ForEach-Object { "<li>$(ConvertTo-HtmlText $_)</li>" }) -join ''
        $degradedBanner = @"
        <div class="degraded-banner">
            <strong>Degraded Run Notice:</strong>
            <ul>$reasonsHtml</ul>
        </div>
"@
    }

    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine(@"
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>ASD Remote Domains Compliance Report</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            padding: 20px;
            line-height: 1.6;
            color: #212529;
        }
        .container {
            max-width: 1200px;
            margin: 0 auto;
            background: white;
            border-radius: 10px;
            box-shadow: 0 10px 40px rgba(0,0,0,0.2);
            overflow: hidden;
        }
        .header {
            background: linear-gradient(135deg, #1e3c72 0%, #2a5298 100%);
            color: white;
            padding: 30px;
            text-align: center;
        }
        .header h1 { font-size: 2.2em; margin-bottom: 8px; }
        .timestamp { opacity: 0.9; font-size: 0.95em; margin-top: 6px; }
        .degraded-banner {
            background: #fff3cd;
            color: #664d03;
            border-left: 5px solid #ffc107;
            padding: 15px 25px;
            margin: 20px 30px 0 30px;
            border-radius: 5px;
        }
        .degraded-banner ul { margin: 8px 0 0 20px; }
        .summary {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
            gap: 20px;
            padding: 30px;
            background: #f8f9fa;
        }
        .summary-card {
            background: white;
            padding: 20px;
            border-radius: 8px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.08);
            text-align: center;
        }
        .summary-card h3 {
            color: #6c757d;
            font-size: 0.85em;
            text-transform: uppercase;
            margin-bottom: 10px;
            letter-spacing: 1px;
        }
        .summary-card .value { font-size: 2.2em; font-weight: bold; }
        .summary-card.total .value { color: #2a5298; }
        .summary-card.passed .value { color: #28a745; }
        .summary-card.failed .value { color: #dc3545; }
        .summary-card.compliance .value { color: $statusColor; }
        .info-section {
            padding: 25px 30px;
            border-bottom: 1px solid #e9ecef;
        }
        .info-section h2 { color: #1e3c72; margin-bottom: 15px; font-size: 1.3em; }
        .info-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(240px, 1fr));
            gap: 12px;
        }
        .info-item {
            background: #f8f9fa;
            padding: 12px 15px;
            border-radius: 6px;
            border-left: 4px solid #2a5298;
        }
        .results-section { padding: 25px 30px; }
        .domain-banner {
            color: white;
            padding: 15px 20px;
            margin-bottom: 15px;
            border-radius: 6px;
        }
        .domain-banner h2 { margin: 0; font-size: 1.3em; }
        .domain-banner p { margin: 5px 0 0 0; font-size: 0.9em; opacity: 0.95; }
        .result-table {
            width: 100%;
            border-collapse: collapse;
            box-shadow: 0 2px 8px rgba(0,0,0,0.06);
        }
        .result-table th {
            background: #2a5298;
            color: white;
            padding: 12px 14px;
            text-align: left;
            font-weight: 600;
        }
        .result-table td {
            padding: 12px 14px;
            border-bottom: 1px solid #e9ecef;
            vertical-align: top;
        }
        .result-table tr:nth-child(even) { background: #f8f9fa; }
        .status-badge {
            display: inline-block;
            padding: 4px 10px;
            border-radius: 12px;
            font-weight: 600;
            font-size: 0.85em;
            white-space: nowrap;
        }
        .status-pass { background: #d4edda; color: #155724; }
        .status-fail { background: #f8d7da; color: #721c24; }
        .overall-status {
            background: $statusColor;
            color: white;
            padding: 25px 30px;
            text-align: center;
        }
        .overall-status h2 { font-size: 1.8em; }
        .overall-status p { font-size: 1.1em; margin-top: 8px; }
        .footer {
            background: #f8f9fa;
            padding: 20px 30px;
            text-align: center;
            color: #6c757d;
            font-size: 0.9em;
        }
        .footer a { color: #2a5298; text-decoration: none; }
        .footer a:hover { text-decoration: underline; }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>🛡️ ASD Remote Domains Compliance Report</h1>
            $domainHtml
            <p class="timestamp">Generated: $reportDate</p>
        </div>
        $degradedBanner
        <div class="summary">
            <div class="summary-card total">
                <h3>Total Domains</h3>
                <div class="value">$($AllDomainResults.Count)</div>
            </div>
            <div class="summary-card total">
                <h3>Total Checks</h3>
                <div class="value">$totalAllChecks</div>
            </div>
            <div class="summary-card passed">
                <h3>Passed</h3>
                <div class="value">$totalAllPassed</div>
            </div>
            <div class="summary-card failed">
                <h3>Failed</h3>
                <div class="value">$totalAllFailed</div>
            </div>
            <div class="summary-card compliance">
                <h3>Compliance</h3>
                <div class="value">$overallCompliance%</div>
            </div>
        </div>
        <div class="info-section">
            <h2>📋 Report Information</h2>
            <div class="info-grid">
                <div class="info-item"><strong>Total Domains:</strong> $($AllDomainResults.Count)</div>
                <div class="info-item"><strong>Domains Checked:</strong> $domainsCheckedDisplay</div>
                <div class="info-item"><strong>Tenant ID:</strong> $tenantIdDisplay</div>
                <div class="info-item"><strong>Baseline Source:</strong> $baselineSourceDisplay</div>
            </div>
        </div>
"@)

    foreach ($domainResult in $AllDomainResults) {
        $domain = $domainResult.Domain
        $domainCompliance = $domainResult.CompliancePercentage
        $domainStatusColor = if ($domainCompliance -eq 100) { '#28a745' } else { '#dc3545' }
        $domainIdentityEncoded = ConvertTo-HtmlText $domain.Identity
        $domainNameEncoded = ConvertTo-HtmlText $domain.DomainName

        [void]$sb.AppendLine(@"
        <div class="results-section">
            <div class="domain-banner" style="background: $domainStatusColor;">
                <h2>🌐 Domain: $domainIdentityEncoded</h2>
                <p>Domain Name: $domainNameEncoded | Compliance: $domainCompliance% ($($domainResult.PassedChecks)/$($domainResult.TotalChecks) passed)</p>
            </div>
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
"@)

        foreach ($result in $domainResult.CheckResults) {
            $statusClass = if ($result.Compliant) { 'status-pass' } else { 'status-fail' }
            $statusIcon = if ($result.Compliant) { '✓' } else { '✗' }
            $statusText = ConvertTo-HtmlText $result.Status
            $settingEncoded = ConvertTo-HtmlText $result.Setting
            $descriptionEncoded = ConvertTo-HtmlText $result.Description
            $currentValueEncoded = ConvertTo-HtmlText $result.CurrentValue
            $requiredValueEncoded = ConvertTo-HtmlText $result.RequiredValue

            [void]$sb.AppendLine(@"
                    <tr>
                        <td><span class="status-badge $statusClass">$statusIcon $statusText</span></td>
                        <td><strong>$settingEncoded</strong></td>
                        <td>$descriptionEncoded</td>
                        <td>$currentValueEncoded</td>
                        <td>$requiredValueEncoded</td>
                    </tr>
"@)
        }

        [void]$sb.AppendLine(@"
                </tbody>
            </table>
        </div>
"@)
    }

    [void]$sb.AppendLine(@"
        <div class="overall-status">
            <h2>Overall Status: $overallStatus</h2>
            <p>$totalAllPassed out of $totalAllChecks checks passed across $($AllDomainResults.Count) domain(s)</p>
        </div>
        <div class="footer">
            <p><strong>Reference:</strong> <a href="https://blueprint.asd.gov.au/configuration/exchange-online/mail-flow/remote-domains/" target="_blank" rel="noopener noreferrer">ASD's Blueprint for Secure Cloud - Remote Domains</a></p>
            <p style="margin-top: 8px;"><strong>Documentation:</strong> <a href="https://github.com/directorcia/Office365/wiki/ASD-Remote-Domain-Configuration-Check" target="_blank" rel="noopener noreferrer">ASD Remote Domain Configuration Check Wiki</a> | <a href="https://github.com/directorcia/bp/wiki/Exchange-Online-Remote-Domain-Security-Controls" target="_blank" rel="noopener noreferrer">Security Controls Explanation</a></p>
        </div>
    </div>
</body>
</html>
"@)

    try {
        $parentDir = Split-Path -Parent $ReportPath
        if (-not [string]::IsNullOrWhiteSpace($parentDir) -and -not (Test-Path -LiteralPath $parentDir)) {
            $null = New-Item -Path $parentDir -ItemType Directory -Force -ErrorAction Stop
        }
        $utf8Bom = [System.Text.UTF8Encoding]::new($true)
        [System.IO.File]::WriteAllText($ReportPath, $sb.ToString(), $utf8Bom)
        return $true
    }
    catch {
        Write-ColorOutput "Failed to generate HTML report: $($_.Exception.Message)" -Type Error
        return $false
    }
}

function Invoke-RemoteDomainCheck {
    <#
    .SYNOPSIS
        Evaluates all retrieved remote domains against the ASD Blueprint baseline and writes reports.
    #>
    param(
        [Parameter(Mandatory)]
        [hashtable]$Baseline,

        [Parameter(Mandatory)]
        [array]$RemoteDomains,

        [Parameter(Mandatory)]
        [pscustomobject]$TenantInfo,

        [Parameter(Mandatory)]
        [hashtable]$OutputPaths,

        [switch]$ExportToCSV,

        [switch]$ExportJson,

        [switch]$NoBrowser
    )

    Write-ColorOutput "`n========================================" -Type Info
    Write-ColorOutput "  $script:ScriptName v$script:ScriptVersion" -Type Info
    Write-ColorOutput '  ASD Blueprint Compliance Check' -Type Info
    Write-ColorOutput "========================================`n" -Type Info

    $domainIdentities = @($RemoteDomains | ForEach-Object { [string]$_.Identity })
    Write-ColorOutput "Found $($RemoteDomains.Count) remote domain(s): $($domainIdentities -join ', ')`n" -Type Success

    $allDomainResults = [System.Collections.Generic.List[pscustomobject]]::new()
    $domainIndex = 0

    foreach ($remoteDomain in $RemoteDomains) {
        $domainIndex++
        $identity = [string]$remoteDomain.Identity
        $domainPattern = [string]$remoteDomain.DomainName

        Write-ColorOutput "`n========================================" -Type Info
        Write-ColorOutput "Checking Domain $domainIndex of $($RemoteDomains.Count): $identity" -Type Info
        Write-ColorOutput "Domain Name Pattern: $domainPattern" -Type Info
        Write-ColorOutput "========================================`n" -Type Info

        $percent = [int](10 + (($domainIndex / [Math]::Max(1, $RemoteDomains.Count)) * 50))
        Write-Progress -Activity 'ASD Remote Domain Check' -Status "Checking domain $domainIndex of $($RemoteDomains.Count): $identity" -PercentComplete $percent

        # Use domain-specific baseline entry if present, otherwise fall back to Default baseline
        $requirements = $Baseline.Default
        $hasDomainSpecificBaseline = $false
        foreach ($key in $Baseline.ByIdentity.Keys) {
            if ($key.Equals($identity, [System.StringComparison]::OrdinalIgnoreCase)) {
                $requirements = $Baseline.ByIdentity[$key]
                $hasDomainSpecificBaseline = -not $identity.Equals('Default', [System.StringComparison]::OrdinalIgnoreCase)
                break
            }
        }

        $checkResults = [System.Collections.Generic.List[pscustomobject]]::new()

        # 1. DomainName (Default must match baseline '*'; custom domains are informational PASS unless explicitly defined in baseline)
        if ($identity.Equals('Default', [System.StringComparison]::OrdinalIgnoreCase) -or $hasDomainSpecificBaseline) {
            $checkResults.Add((Test-RemoteDomainSetting -DomainIdentity $identity -DomainPattern $domainPattern `
                -SettingName 'DomainName' `
                -CurrentValue $remoteDomain.DomainName `
                -RequiredValue $requirements.DomainName `
                -Description 'Remote domain name pattern (Default should be *)'))
        }
        else {
            $domainDisplay = if ([string]::IsNullOrWhiteSpace($domainPattern)) { 'Not set (null)' } else { $domainPattern }
            $checkResults.Add([pscustomobject]@{
                Domain        = $identity
                DomainName    = $domainPattern
                Setting       = 'DomainName'
                Description   = 'Custom remote domain name (not required to be *)'
                CurrentValue  = $domainDisplay
                RequiredValue = 'Not enforced'
                Compliant     = $true
                Status        = 'PASS'
            })
        }

        # 2. AllowedOOFType (normalize ExternalOnly -> External)
        $requiredOof = $requirements.AllowedOOFType
        if ($null -ne $requiredOof -and ([string]$requiredOof).Equals('ExternalOnly', [System.StringComparison]::OrdinalIgnoreCase)) {
            $requiredOof = 'External'
        }
        $checkResults.Add((Test-RemoteDomainSetting -DomainIdentity $identity -DomainPattern $domainPattern `
            -SettingName 'AllowedOOFType' `
            -CurrentValue $remoteDomain.AllowedOOFType `
            -RequiredValue $requiredOof `
            -Description 'Out of Office automatic reply types'))

        # 3. AutoReplyEnabled
        $checkResults.Add((Test-RemoteDomainSetting -DomainIdentity $identity -DomainPattern $domainPattern `
            -SettingName 'AutoReplyEnabled' `
            -CurrentValue $remoteDomain.AutoReplyEnabled `
            -RequiredValue $requirements.AutoReplyEnabled `
            -Description 'Allow automatic replies'))

        # 4. AutoForwardEnabled
        $checkResults.Add((Test-RemoteDomainSetting -DomainIdentity $identity -DomainPattern $domainPattern `
            -SettingName 'AutoForwardEnabled' `
            -CurrentValue $remoteDomain.AutoForwardEnabled `
            -RequiredValue $requirements.AutoForwardEnabled `
            -Description 'Allow automatic forwarding'))

        # 5. DeliveryReportEnabled
        $checkResults.Add((Test-RemoteDomainSetting -DomainIdentity $identity -DomainPattern $domainPattern `
            -SettingName 'DeliveryReportEnabled' `
            -CurrentValue $remoteDomain.DeliveryReportEnabled `
            -RequiredValue $requirements.DeliveryReportEnabled `
            -Description 'Allow delivery reports'))

        # 6. NDREnabled (baseline uses NDRRequired)
        $checkResults.Add((Test-RemoteDomainSetting -DomainIdentity $identity -DomainPattern $domainPattern `
            -SettingName 'NDREnabled' `
            -CurrentValue $remoteDomain.NDREnabled `
            -RequiredValue $requirements.NDRRequired `
            -Description 'Send non-delivery reports'))

        # 7. MeetingForwardNotificationEnabled
        $checkResults.Add((Test-RemoteDomainSetting -DomainIdentity $identity -DomainPattern $domainPattern `
            -SettingName 'MeetingForwardNotificationEnabled' `
            -CurrentValue $remoteDomain.MeetingForwardNotificationEnabled `
            -RequiredValue $requirements.MeetingForwardNotificationEnabled `
            -Description 'Allow meeting forward notifications'))

        # 8. TNEFEnabled
        $checkResults.Add((Test-RemoteDomainSetting -DomainIdentity $identity -DomainPattern $domainPattern `
            -SettingName 'TNEFEnabled' `
            -CurrentValue $remoteDomain.TNEFEnabled `
            -RequiredValue $requirements.TNEFEnabled `
            -Description 'Use rich-text format (null = Follow user settings)'))

        # 9. CharacterSet
        $checkResults.Add((Test-RemoteDomainSetting -DomainIdentity $identity -DomainPattern $domainPattern `
            -SettingName 'CharacterSet' `
            -CurrentValue $remoteDomain.CharacterSet `
            -RequiredValue $requirements.CharacterSet `
            -Description 'MIME character set'))

        # 10. NonMIMECharacterSet
        $checkResults.Add((Test-RemoteDomainSetting -DomainIdentity $identity -DomainPattern $domainPattern `
            -SettingName 'NonMIMECharacterSet' `
            -CurrentValue $remoteDomain.NonMIMECharacterSet `
            -RequiredValue $requirements.NonMIMECharacterSet `
            -Description 'Non-MIME character set'))

        Write-ColorOutput "`n  CHECK RESULTS - $identity" -Type Info
        Write-ColorOutput "  ========================================`n" -Type Info

        foreach ($result in $checkResults) {
            $statusColor = if ($result.Compliant) { 'Success' } else { 'Error' }
            $statusSymbol = if ($result.Compliant) { '[✓]' } else { '[✗]' }
            Write-ColorOutput "  $statusSymbol $($result.Setting)" -Type $statusColor
            Write-ColorOutput "      Description : $($result.Description)" -Type Plain
            Write-ColorOutput "      Current     : $($result.CurrentValue)" -Type Plain
            Write-ColorOutput "      Required    : $($result.RequiredValue)" -Type Plain
            Write-ColorOutput "      Status      : $($result.Status)" -Type Plain
        }

        $totalChecks = $checkResults.Count
        $passedChecks = @($checkResults | Where-Object { $_.Compliant }).Count
        $failedChecks = $totalChecks - $passedChecks
        $compliancePercentage = if ($totalChecks -gt 0) { [math]::Round(($passedChecks / $totalChecks) * 100, 2) } else { 0 }

        Write-ColorOutput "`n  ========================================" -Type Info
        Write-ColorOutput "  SUMMARY - $identity" -Type Info
        Write-ColorOutput '  ========================================' -Type Info
        Write-ColorOutput "  Total Checks    : $totalChecks" -Type Plain
        Write-ColorOutput "  Passed          : $passedChecks" -Type Success
        Write-ColorOutput "  Failed          : $failedChecks" -Type $(if ($failedChecks -gt 0) { 'Error' } else { 'Success' })
        Write-ColorOutput "  Compliance      : $compliancePercentage%" -Type Plain
        Write-ColorOutput ("  Status          : " + $(if ($compliancePercentage -eq 100) { 'COMPLIANT ✓' } else { 'NON-COMPLIANT ✗' })) -Type $(if ($compliancePercentage -eq 100) { 'Success' } else { 'Error' })

        $allDomainResults.Add([pscustomobject]@{
            Domain               = $remoteDomain
            Identity             = $identity
            DomainName           = $domainPattern
            CheckResults         = @($checkResults)
            TotalChecks          = $totalChecks
            PassedChecks         = $passedChecks
            FailedChecks         = $failedChecks
            CompliancePercentage = $compliancePercentage
            Compliant            = ($compliancePercentage -eq 100)
        })
    }

    $totalAllChecks = 0
    $totalAllPassed = 0
    foreach ($dr in $allDomainResults) {
        $totalAllChecks += [int]$dr.TotalChecks
        $totalAllPassed += [int]$dr.PassedChecks
    }
    $totalAllFailed = $totalAllChecks - $totalAllPassed
    $overallCompliance = if ($totalAllChecks -gt 0) { [math]::Round(($totalAllPassed / $totalAllChecks) * 100, 2) } else { 0 }
    $overallCompliant = ($overallCompliance -eq 100)

    Write-Progress -Activity 'ASD Remote Domain Check' -Status 'Generating overall summary...' -PercentComplete 65
    Write-ColorOutput "`n========================================" -Type Info
    Write-ColorOutput '  OVERALL SUMMARY (ALL DOMAINS)' -Type Info
    Write-ColorOutput '========================================' -Type Info
    Write-ColorOutput "Total Domains   : $($RemoteDomains.Count)" -Type Plain
    Write-ColorOutput "Total Checks    : $totalAllChecks" -Type Plain
    Write-ColorOutput "Passed          : $totalAllPassed" -Type Success
    Write-ColorOutput "Failed          : $totalAllFailed" -Type $(if ($totalAllFailed -gt 0) { 'Error' } else { 'Success' })
    Write-ColorOutput "Compliance      : $overallCompliance%" -Type Plain
    Write-ColorOutput ("Overall Status  : " + $(if ($overallCompliant) { 'COMPLIANT ✓' } else { 'NON-COMPLIANT ✗' })) -Type $(if ($overallCompliant) { 'Success' } else { 'Error' })
    Write-ColorOutput "========================================`n" -Type Info

    $writtenCsv = $null
    if ($ExportToCSV) {
        Write-Progress -Activity 'ASD Remote Domain Check' -Status 'Exporting results to CSV...' -PercentComplete 72
        $csvDir = Split-Path -Parent $OutputPaths.Csv
        if (-not [string]::IsNullOrWhiteSpace($csvDir) -and -not (Test-Path -LiteralPath $csvDir)) {
            $null = New-Item -Path $csvDir -ItemType Directory -Force -ErrorAction Stop
        }
        $csvRows = [System.Collections.Generic.List[pscustomobject]]::new()
        foreach ($domainResult in $allDomainResults) {
            foreach ($check in $domainResult.CheckResults) {
                $csvRows.Add([pscustomobject]@{
                    Domain        = $domainResult.Identity
                    DomainName    = $domainResult.DomainName
                    Setting       = $check.Setting
                    Description   = $check.Description
                    CurrentValue  = $check.CurrentValue
                    RequiredValue = $check.RequiredValue
                    Status        = $check.Status
                })
            }
        }
        $csvRows | Export-Csv -LiteralPath $OutputPaths.Csv -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
        $writtenCsv = $OutputPaths.Csv
        Write-ColorOutput "Results exported to: $writtenCsv" -Type Success
    }

    Write-Progress -Activity 'ASD Remote Domain Check' -Status 'Generating HTML report...' -PercentComplete 80
    Write-ColorOutput 'Generating HTML report...' -Type Info
    $htmlOk = Export-HtmlReport -AllDomainResults @($allDomainResults) -ReportPath $OutputPaths.Html -TenantInfo $TenantInfo
    if (-not $htmlOk) {
        Write-Progress -Activity 'ASD Remote Domain Check' -Completed
        throw "Failed to write HTML report to '$($OutputPaths.Html)'."
    }
    Write-ColorOutput "HTML report generated: $($OutputPaths.Html)" -Type Success

    $writtenJson = $null
    if ($ExportJson) {
        Write-Progress -Activity 'ASD Remote Domain Check' -Status 'Exporting JSON report...' -PercentComplete 88
        $jsonDir = Split-Path -Parent $OutputPaths.Json
        if (-not [string]::IsNullOrWhiteSpace($jsonDir) -and -not (Test-Path -LiteralPath $jsonDir)) {
            $null = New-Item -Path $jsonDir -ItemType Directory -Force -ErrorAction Stop
        }
        $jsonPayload = [ordered]@{
            Metadata = [ordered]@{
                ScriptName      = $script:ScriptName
                ScriptVersion   = $script:ScriptVersion
                GeneratedUtc    = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
                BaselineSource  = Get-BaselineSourceDisplay -SourcePath $script:BaselineSourcePath -LoadedFromExternalSource $script:BaselineLoaded
                BaselinePath    = $script:BaselineSourcePath
                Degraded        = $script:Degraded
                DegradedReasons = @($script:DegradedReasons)
            }
            Tenant = [ordered]@{
                DisplayName      = $TenantInfo.DisplayName
                Domain           = $TenantInfo.Domain
                TenantId         = $TenantInfo.TenantId
                ConnectedAccount = $TenantInfo.ConnectedAccount
            }
            Summary = [ordered]@{
                TotalDomains         = $allDomainResults.Count
                TotalChecks          = $totalAllChecks
                PassedChecks         = $totalAllPassed
                FailedChecks         = $totalAllFailed
                CompliancePercentage = $overallCompliance
                Status               = if ($overallCompliant) { 'COMPLIANT' } else { 'NON-COMPLIANT' }
            }
            Domains = @(
                foreach ($dr in $allDomainResults) {
                    [ordered]@{
                        Identity             = $dr.Identity
                        DomainName           = $dr.DomainName
                        TotalChecks          = $dr.TotalChecks
                        PassedChecks         = $dr.PassedChecks
                        FailedChecks         = $dr.FailedChecks
                        CompliancePercentage = $dr.CompliancePercentage
                        Compliant            = $dr.Compliant
                        Checks               = @($dr.CheckResults)
                    }
                }
            )
        }
        $utf8Bom = [System.Text.UTF8Encoding]::new($true)
        [System.IO.File]::WriteAllText($OutputPaths.Json, ($jsonPayload | ConvertTo-Json -Depth 10), $utf8Bom)
        $writtenJson = $OutputPaths.Json
        Write-ColorOutput "JSON report exported to: $writtenJson" -Type Success
    }

    if (-not $NoBrowser -and -not (Test-IsHeadlessEnvironment)) {
        Write-Progress -Activity 'ASD Remote Domain Check' -Status 'Opening report in browser...' -PercentComplete 95
        Write-ColorOutput 'Opening report in default browser...' -Type Info
        try {
            Start-Process -FilePath $OutputPaths.Html -ErrorAction Stop
        }
        catch {
            Write-ColorOutput "Could not automatically open browser: $($_.Exception.Message)" -Type Warning
            Write-ColorOutput "Please open the report manually: $($OutputPaths.Html)" -Type Warning
        }
    }

    Write-Progress -Activity 'ASD Remote Domain Check' -Completed

    return [pscustomobject]@{
        ScriptVersion        = $script:ScriptVersion
        Tenant               = $TenantInfo
        BaselineSource       = Get-BaselineSourceDisplay -SourcePath $script:BaselineSourcePath -LoadedFromExternalSource $script:BaselineLoaded
        Degraded             = $script:Degraded
        DegradedReasons      = @($script:DegradedReasons)
        TotalDomains         = $allDomainResults.Count
        TotalChecks          = $totalAllChecks
        PassedChecks         = $totalAllPassed
        FailedChecks         = $totalAllFailed
        CompliancePercentage = $overallCompliance
        Compliant            = $overallCompliant
        HtmlReportPath       = $OutputPaths.Html
        CsvReportPath        = $writtenCsv
        JsonReportPath       = $writtenJson
        LogPath              = if ($DetailedLogging) { $OutputPaths.Log } else { $null }
        DomainResults        = @($allDomainResults)
    }
}
#endregion

#region Main Execution
$exitCode = 0
$summaryResult = $null

try {
    $authParams = @{
        SkipConnection        = $SkipConnection.IsPresent
        UseDeviceCode         = $UseDeviceCode.IsPresent
        ClientId              = $ClientId
        TenantId              = $TenantId
        CertificateThumbprint = $CertificateThumbprint
        CertificateFilePath   = $CertificateFilePath
        CertificatePassword   = $CertificatePassword
    }

    if (-not (Test-ParameterCombination @authParams)) {
        Exit-Script -Code 1
    }

    # Resolve base output folder (nothing is created on disk until reports are written)
    if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
        $baseOutputDir = Resolve-ExpandedPath -Path $OutputPath
    }
    elseif (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) {
        $parentDir = Split-Path -Parent $PSScriptRoot
        $baseOutputDir = if (-not [string]::IsNullOrWhiteSpace($parentDir)) { $parentDir } else { $PSScriptRoot }
    }
    else {
        $baseOutputDir = (Get-Location).ProviderPath
    }

    $outputPaths = @{
        Html = Resolve-OutputFilePath -ExplicitPath $HTMLPath -BaseFolder $baseOutputDir -DefaultFileName "asd-remotedomain-get-$script:RunTimestamp.html"
        Csv  = Resolve-OutputFilePath -ExplicitPath $CSVPath -BaseFolder $baseOutputDir -DefaultFileName "asd-remotedomain-get-$script:RunTimestamp.csv"
        Json = Resolve-OutputFilePath -ExplicitPath $JsonPath -BaseFolder $baseOutputDir -DefaultFileName "asd-remotedomain-get-$script:RunTimestamp.json"
        Log  = Resolve-OutputFilePath -ExplicitPath $LogPath -BaseFolder $baseOutputDir -DefaultFileName "asd-remotedomain-get-$script:RunTimestamp.log"
    }

    Write-LogEntry -Message '=== ASD Remote Domain Configuration Check Started ===' -Level 'INFO'
    Write-LogEntry -Message "Script Version: $script:ScriptVersion | PowerShell: $($PSVersionTable.PSVersion)" -Level 'INFO'

    Write-ColorOutput "`n========================================" -Type Info
    Write-ColorOutput '  ASD Remote Domain Configuration Check' -Type Info
    Write-ColorOutput '========================================' -Type Info
    Write-ColorOutput "Baseline: $script:BaselineSourcePath" -Type Info
    Write-ColorOutput "Output:   $baseOutputDir`n" -Type Info

    # 1. Check module
    if (-not (Test-ExchangeModule)) {
        Write-ColorOutput "`nExchangeOnlineManagement module is required. Please install it first." -Type Error
        Exit-Script -Code 1
    }

    # 2. Connect or reuse session
    if (-not (Connect-ExoSession @authParams)) {
        Write-ColorOutput "`nFailed to connect to Exchange Online. Cannot proceed." -Type Error
        Exit-Script -Code 1
    }

    # 3. Verify tenant before reading remote domains or writing any files
    $tenantInfo = Test-ExoTenantMatch -ExpectedTenant $TenantId
    if (-not $tenantInfo.Matched) {
        Write-ColorOutput "`nTenant verification failed. No files were written." -Type Error
        Exit-Script -Code 1
    }

    # 4. Validate permissions and retrieve remote domains (before writing any files)
    $permResult = Test-ExchangePermission
    if (-not $permResult.Authorized) {
        Write-ColorOutput "`nScript cannot continue without Exchange Online remote domain read access." -Type Error
        Exit-Script -Code 1
    }

    # 5. Load baseline settings
    $baseline = Get-BaselineSetting -Path $script:BaselineSourcePath

    # 6. Run compliance checks and write reports
    $summaryResult = Invoke-RemoteDomainCheck -Baseline $baseline -RemoteDomains $permResult.RemoteDomains -TenantInfo $tenantInfo -OutputPaths $outputPaths -ExportToCSV:$ExportToCSV -ExportJson:$ExportJson -NoBrowser:$NoBrowser

    # 7. Flush buffered log entries only after successful run
    if ($DetailedLogging) {
        Write-LogEntry -Message '=== ASD Remote Domain Configuration Check Completed ===' -Level 'INFO'
        $logDir = Split-Path -Parent $outputPaths.Log
        if (-not [string]::IsNullOrWhiteSpace($logDir) -and -not (Test-Path -LiteralPath $logDir)) {
            $null = New-Item -Path $logDir -ItemType Directory -Force -ErrorAction Stop
        }
        $utf8Bom = [System.Text.UTF8Encoding]::new($true)
        [System.IO.File]::WriteAllLines($outputPaths.Log, $script:LogBuffer, $utf8Bom)
        Write-ColorOutput "Detailed log saved to: $($outputPaths.Log)" -Type Info
    }

    Write-ColorOutput "`nScript completed successfully." -Type Success

    if ($FailOnNonCompliant -and -not $summaryResult.Compliant) {
        $exitCode = 2
    }
    elseif ($FailOnDegraded -and $script:Degraded) {
        $exitCode = 2
    }
    else {
        $exitCode = 0
    }
}
catch {
    Write-ColorOutput "`n===================================================" -Type Error
    Write-ColorOutput 'SCRIPT EXECUTION FAILED' -Type Error
    Write-ColorOutput '===================================================' -Type Error
    Write-ColorOutput "Error Message: $($_.Exception.Message)" -Type Error
    if ($_.InvocationInfo) {
        Write-ColorOutput "Error Location: Line $($_.InvocationInfo.ScriptLineNumber)" -Type Warning
    }
    $exitCode = 1
}
finally {
    Disconnect-ExoIfOwned
}

if ($PassThru -and $null -ne $summaryResult) {
    $summaryResult
}

exit $exitCode
#endregion
