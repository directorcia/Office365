<#
.SYNOPSIS
    Checks Exchange Online OWA Mailbox Policy settings against ASD Blueprint for Secure Cloud requirements.

.DESCRIPTION
    asd-owamail-get.ps1 audits Exchange Online Outlook on the web (OWA) mailbox policies against the
    Australian Signals Directorate (ASD) Blueprint for Secure Cloud baseline defined in JSON (default
    sourced from GitHub). It compares each policy's settings, reports PASS, FAIL, IGNORED, or N/A per
    setting, generates a self-contained HTML compliance report, and optionally exports CSV, JSON, and
    a detailed log.

    The script is strictly read-only. It only calls Exchange Online read cmdlets:
      - Get-ConnectionInformation  (reuses an active session and checks session metadata)
      - Get-OrganizationConfig     (tenant display name and organization details)
      - Get-AcceptedDomain         (verifies the connected tenant against -TenantId)
      - Get-OwaMailboxPolicy       (retrieves OWA mailbox policy configurations)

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
    Get-AcceptedDomain before collecting OWA policies or writing any output file. On mismatch, it
    stops with exit code 1 and writes zero files.

    Baseline sources (in order of precedence):
      1. Custom local file or URL specified via -BaselinePath
      2. Default GitHub baseline:
         https://raw.githubusercontent.com/directorcia/bp/main/ASD/Exchange-Online/Roles/owamail.json
      3. Built-in ASD Blueprint defaults (fallback if the baseline cannot be loaded; marks the run
         as Degraded)

    Reference: https://blueprint.asd.gov.au/configuration/exchange-online/roles/outlook-web-app-policies/

.PARAMETER ExportToCSV
    Export compliance check results to a CSV file in addition to the HTML report.

.PARAMETER CSVPath
    Custom path for the CSV export file (used when -ExportToCSV is specified).
    Supports relative paths and ~. Defaults to <OutputPath>/asd-owamail-get-<timestamp>.csv.

.PARAMETER BaselinePath
    Path or HTTP(S) URL to a baseline JSON file. Defaults to the official CIAOPS/ASD Blueprint
    GitHub URL for owamail.json.

.PARAMETER DetailedLogging
    Write a detailed execution log file once outputs are written.

.PARAMETER LogPath
    Custom path for the log file when -DetailedLogging is enabled. Supports relative paths and ~.
    Defaults to <OutputPath>/asd-owamail-get-<timestamp>.log.

.PARAMETER HTMLPath
    Custom file path for the HTML compliance report. Alias: HtmlReportPath. Supports relative
    paths and ~. Defaults to <OutputPath>/asd-owamail-get-<timestamp>.html.

.PARAMETER IgnoreSettings
    List of baseline setting names (array or comma-separated string) to ignore and treat as
    informational (IGNORED). Defaults to @('ChangePasswordEnabled').

.PARAMETER OutputPath
    Output directory for default HTML, CSV, JSON, and log files. Alias: OutputFolder.
    Supports relative paths and ~. Defaults to the parent directory of the script (or current
    working directory if the script path cannot be resolved).

.PARAMETER ExportJson
    Export structured compliance results, tenant metadata, and run status to a JSON file.

.PARAMETER JsonPath
    Custom file path for the JSON export when -ExportJson is specified. Supports relative paths
    and ~. Defaults to <OutputPath>/asd-owamail-get-<timestamp>.json.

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

.PARAMETER IncludeAllPolicies
    Also evaluate any additional custom OWA mailbox policies present in the tenant (not explicitly
    named in the baseline) against the OwaMailboxPolicy-Default baseline settings.

.PARAMETER FailOnNonCompliant
    Exit with code 2 if overall compliance is less than 100%.

.PARAMETER FailOnDegraded
    Exit with code 2 if the run completed in a degraded state (for example, the remote baseline
    could not be loaded and built-in ASD Blueprint defaults were used instead).

.PARAMETER PassThru
    Return a structured summary object containing tenant metadata, compliance totals, degraded
    status, output paths, and check results to the pipeline.

.EXAMPLE
    .\asd-owamail-get.ps1

    Connects to Exchange Online (or reuses an active session), downloads the latest ASD OWA
    baseline from GitHub, evaluates OWA mailbox policies, and writes an HTML report.

.EXAMPLE
    .\asd-owamail-get.ps1 -ExportToCSV -ExportJson -OutputPath "~/reports/exo" -NoBrowser

    Writes HTML, CSV, and JSON reports into ~/reports/exo without launching a browser.

.EXAMPLE
    .\asd-owamail-get.ps1 -TenantId "contoso.onmicrosoft.com" -SkipConnection -NoBrowser -FailOnNonCompliant

    Reuses an existing Exchange Online session, verifies it belongs to contoso.onmicrosoft.com,
    writes the HTML report, and exits with code 2 if any setting is non-compliant.

.EXAMPLE
    .\asd-owamail-get.ps1 -ClientId $appId -TenantId "contoso.onmicrosoft.com" -CertificateFilePath "~/exo.pfx" -CertificatePassword $securePass -NoBrowser

    Connects headless with app-only certificate authentication, audits OWA mailbox policies, and
    disconnects cleanly on exit.

.EXAMPLE
    .\asd-owamail-get.ps1 -BaselinePath ".\custom-owamail.json" -IgnoreSettings @() -IncludeAllPolicies -ExportToCSV

    Evaluates all tenant OWA policies against a local baseline without ignoring any settings.

.OUTPUTS
    None by default. With -PassThru, returns a PSCustomObject containing run metadata, tenant
    details, compliance summary, output file paths, and per-setting check results.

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
         insufficient permissions, no OWA policies retrieved, or report write failure)
      2  Non-compliant with -FailOnNonCompliant, or degraded with -FailOnDegraded

.LINK
    https://github.com/directorcia/Office365/wiki/ASD-OWA-Mailbox-Configuration-Check

.LINK
    https://blueprint.asd.gov.au/configuration/exchange-online/roles/outlook-web-app-policies/

.LINK
    https://github.com/directorcia/bp/wiki/Exchange-Online-OWA-Mailbox-Security-Controls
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

    [Alias('HtmlReportPath')]
    [Parameter(HelpMessage = 'Custom output path for HTML compliance report. Defaults to timestamped file in output directory.')]
    [string]$HTMLPath,

    [Parameter(HelpMessage = 'Baseline setting names (array or comma-separated) to ignore and treat as informational.')]
    [string[]]$IgnoreSettings = @('ChangePasswordEnabled'),

    [Alias('OutputFolder')]
    [string]$OutputPath,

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

    [switch]$IncludeAllPolicies,

    [switch]$FailOnNonCompliant,

    [switch]$FailOnDegraded,

    [switch]$PassThru
)

Set-StrictMode -Version Latest

#region Script State
$script:ScriptVersion = '2.0'
$script:ScriptName = 'ASD OWA Mailbox Policy Settings Check'
$script:DefaultGitHubUrl = 'https://raw.githubusercontent.com/directorcia/bp/main/ASD/Exchange-Online/Roles/owamail.json'
$script:BaselineSourcePath = if ([string]::IsNullOrWhiteSpace($BaselinePath)) { $script:DefaultGitHubUrl } else { $BaselinePath }
$script:BaselineLoaded = $false
$script:ConnectedByScript = $false
$script:Degraded = $false
$script:DegradedReasons = [System.Collections.Generic.List[string]]::new()
$script:LogBuffer = [System.Collections.Generic.List[string]]::new()
$script:RunTimestamp = Get-Date -Format 'yyyyMMdd-HHmmss'

# Map baseline property aliases to actual Exchange Online OwaMailboxPolicy property names
$script:PropertyAliases = [ordered]@{
    JournalingEnabled        = 'JournalEnabled'
    EmailSignatureEnabled    = 'SignaturesEnabled'
    ThemesEnabled            = 'ThemeSelectionEnabled'
    OfflineAccessEnabled     = 'OfflineEnabledWeb'
    PublicFileAccessEnabled  = 'DirectFileAccessOnPublicComputersEnabled'
    PrivateFileAccessEnabled = 'DirectFileAccessOnPrivateComputersEnabled'
}

# Value synonym mapping (on-prem AllowOfflineOn / simplified strings vs EXO booleans)
$script:ValueSynonyms = @{
    'Always'       = 'AllComputers'
    'Never'        = 'NoComputers'
    'PublicOnly'   = 'PublicComputersOnly'
    'PrivateOnly'  = 'PrivateComputersOnly'
    'AllComputers' = 'True'
    'NoComputers'  = 'False'
}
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

function Get-BuiltInBaseline {
    <#
    .SYNOPSIS
        Returns the built-in ASD Blueprint for Secure Cloud default OWA mailbox policy baseline.
    #>
    return [pscustomobject]@{
        'OwaMailboxPolicy-Default' = [pscustomobject]@{
            InstantMessagingEnabled                   = $true
            TextMessagingEnabled                      = $true
            ActiveSyncIntegrationEnabled              = $false
            ContactsEnabled                           = $true
            LinkedInEnabled                           = $false
            AllAddressListsEnabled                    = $true
            JournalEnabled                            = $false
            NotesEnabled                              = $true
            RulesEnabled                              = $true
            RecoverDeletedItemsEnabled                = $true
            ChangePasswordEnabled                     = $true
            ThemeSelectionEnabled                     = $true
            PremiumClientEnabled                      = $true
            SignaturesEnabled                         = $true
            WeatherEnabled                            = $true
            PlacesEnabled                             = $false
            LocalEventsEnabled                        = $false
            InterestingCalendarsEnabled               = $false
            CalendarEnabled                           = $true
            TasksEnabled                              = $true
            RemindersAndNotificationsEnabled          = $true
            DirectFileAccessOnPublicComputersEnabled  = $false
            DirectFileAccessOnPrivateComputersEnabled = $true
            OfflineEnabledWeb                         = $true
        }
    }
}

function Test-BaselineSchema {
    <#
    .SYNOPSIS
        Validates that the parsed baseline JSON is an object mapping policy names to setting objects.
    #>
    param(
        [AllowNull()]
        [object]$Baseline
    )

    if ($null -eq $Baseline -or $Baseline -is [string] -or $Baseline -is [ValueType]) {
        return $false
    }

    $props = @($Baseline.PSObject.Properties | Where-Object { $_.MemberType -eq 'NoteProperty' })
    if ($props.Count -lt 1) {
        return $false
    }

    foreach ($p in $props) {
        $val = $p.Value
        if ($null -eq $val -or $val -is [string] -or $val -is [ValueType] -or $val -is [System.Array]) {
            return $false
        }
        $childProps = @($val.PSObject.Properties | Where-Object { $_.MemberType -eq 'NoteProperty' })
        if ($childProps.Count -lt 1) {
            return $false
        }
    }

    return $true
}

function Get-BaselineSetting {
    <#
    .SYNOPSIS
        Loads the ASD OWA mailbox policy baseline from a URL or local JSON file, falling back to built-in defaults.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )

    Write-LogEntry -Message "Starting baseline settings load from: $Path" -Level 'INFO'
    $script:BaselineLoaded = $false
    $isUrl = $Path -match '^https?://'

    try {
        $raw = if ($isUrl) {
            Write-Progress -Activity 'Loading Baseline' -Status 'Downloading baseline JSON...' -PercentComplete 25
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
            Write-Progress -Activity 'Loading Baseline' -Status 'Reading local baseline file...' -PercentComplete 25
            $resolvedBaseline = Resolve-ExpandedPath -Path $Path
            Get-Content -LiteralPath $resolvedBaseline -Raw -ErrorAction Stop
        }

        Write-Progress -Activity 'Loading Baseline' -Status 'Parsing JSON...' -PercentComplete 55
        $parsed = $raw | ConvertFrom-Json -ErrorAction Stop

        # Support single-element array wrapper if supplied in a custom baseline
        if ($parsed -is [System.Array] -and $parsed.Count -eq 1) {
            $parsed = $parsed[0]
        }

        if (-not (Test-BaselineSchema -Baseline $parsed)) {
            throw "Baseline JSON schema invalid. Expecting { 'PolicyName': { 'Setting': value, ... } }."
        }

        $script:BaselineLoaded = $true
        Write-Progress -Activity 'Loading Baseline' -Completed
        Write-ColorOutput 'Baseline loaded successfully.' -Type Success
        return $parsed
    }
    catch {
        Write-Progress -Activity 'Loading Baseline' -Completed
        $reason = "Failed to load baseline from '$Path': $($_.Exception.Message). Using built-in ASD Blueprint defaults."
        $script:Degraded = $true
        $script:DegradedReasons.Add($reason)
        Write-ColorOutput $reason -Type Warning
        $script:BaselineLoaded = $false
        return (Get-BuiltInBaseline)
    }
}

function Test-ExchangePermission {
    <#
    .SYNOPSIS
        Verifies that the connected session can read Exchange Online OWA mailbox policies.
    #>
    Write-ColorOutput "`nValidating Exchange Online permissions..." -Type Info

    try {
        $policies = @(Get-OwaMailboxPolicy -ErrorAction Stop)
        if ($policies.Count -eq 0) {
            Write-ColorOutput 'No OWA mailbox policies were returned by Get-OwaMailboxPolicy.' -Type Error
            return [pscustomobject]@{
                Authorized = $false
                Policies   = @()
            }
        }

        Write-ColorOutput 'Permission validation passed.' -Type Success
        return [pscustomobject]@{
            Authorized = $true
            Policies   = $policies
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
            Authorized = $false
            Policies   = @()
        }
    }
}

function ConvertTo-NormalizedValue {
    <#
    .SYNOPSIS
        Normalizes booleans and string representations for consistent OWA policy comparison.
    #>
    param(
        [AllowNull()]
        [object]$Value
    )

    if ($null -eq $Value) { return $null }
    if ($Value -is [bool]) { return [bool]$Value }
    $text = ([string]$Value).Trim()
    if ($text -match '^(?i:true|false)$') {
        return [System.Convert]::ToBoolean($text)
    }
    return $text
}

function Compare-OwaSettingValue {
    <#
    .SYNOPSIS
        Compares a tenant OWA policy property value against a baseline requirement, handling nulls and synonyms.
    #>
    param(
        [AllowNull()]
        [object]$Current,

        [AllowNull()]
        [object]$Required
    )

    $c = ConvertTo-NormalizedValue -Value $Current
    $r = ConvertTo-NormalizedValue -Value $Required

    if ($null -eq $r) { return $true }
    if ($null -eq $c) { return $false }

    if ($r -is [string] -and $script:ValueSynonyms.ContainsKey($r)) {
        $syn = $script:ValueSynonyms[$r]
        if ($c -is [string] -and $syn.Equals($c, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
        if ($c -is [bool]) {
            $cStr = $c.ToString()
            if ($syn.Equals($cStr, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
            if ($script:ValueSynonyms.ContainsKey($syn) -and $script:ValueSynonyms[$syn].Equals($cStr, [System.StringComparison]::OrdinalIgnoreCase)) {
                return $true
            }
        }
    }

    if ($c -is [string] -and $script:ValueSynonyms.ContainsKey($c)) {
        $syn = $script:ValueSynonyms[$c]
        if ($r -is [string] -and $syn.Equals($r, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
        if ($r -is [bool] -and $syn.Equals($r.ToString(), [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    }

    if ($c -is [bool] -and $r -is [bool]) {
        return ($c -eq $r)
    }

    return ([string]$c).Equals([string]$r, [System.StringComparison]::OrdinalIgnoreCase)
}

function Test-OwaSetting {
    <#
    .SYNOPSIS
        Evaluates a single OWA mailbox policy setting and returns a standardized result object.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$PolicyName,

        [Parameter(Mandatory)]
        [string]$SettingName,

        [AllowNull()]
        [object]$CurrentValue,

        [AllowNull()]
        [object]$RequiredValue,

        [switch]$Ignored,

        [switch]$NotApplicable
    )

    $cur = if ($null -eq $CurrentValue -or [string]::IsNullOrWhiteSpace([string]$CurrentValue)) { 'Not set' } else { [string]$CurrentValue }
    $req = if ($null -eq $RequiredValue) { 'Not set' } else { [string]$RequiredValue }

    if ($Ignored) {
        Write-LogEntry -Message "Check [$PolicyName] $SettingName - Ignored per user preference" -Level 'INFO'
        return [pscustomobject]@{
            Policy        = $PolicyName
            Setting       = $SettingName
            CurrentValue  = $cur
            RequiredValue = $req
            Compliant     = $true
            Status        = 'IGNORED'
        }
    }

    if ($NotApplicable) {
        Write-LogEntry -Message "Check [$PolicyName] $SettingName - Not applicable (property not present)" -Level 'WARN'
        return [pscustomobject]@{
            Policy        = $PolicyName
            Setting       = $SettingName
            CurrentValue  = 'Not present'
            RequiredValue = $req
            Compliant     = $true
            Status        = 'N/A'
        }
    }

    $ok = Compare-OwaSettingValue -Current $CurrentValue -Required $RequiredValue
    $status = if ($ok) { 'PASS' } else { 'FAIL' }
    Write-LogEntry -Message "Check [$PolicyName] $SettingName - Current: $cur, Required: $req, Status: $status" -Level $(if ($ok) { 'INFO' } else { 'WARN' })

    return [pscustomobject]@{
        Policy        = $PolicyName
        Setting       = $SettingName
        CurrentValue  = $cur
        RequiredValue = $req
        Compliant     = $ok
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
        [array]$CheckResults,

        [Parameter(Mandatory)]
        [string]$ReportPath,

        [Parameter(Mandatory)]
        [pscustomobject]$TenantInfo
    )

    $total = $CheckResults.Count
    $passed = @($CheckResults | Where-Object { $_.Status -eq 'PASS' }).Count
    $informational = @($CheckResults | Where-Object { $_.Status -in @('IGNORED', 'N/A') }).Count
    $compliant = @($CheckResults | Where-Object { $_.Compliant }).Count
    $failed = @($CheckResults | Where-Object { $_.Status -eq 'FAIL' }).Count
    $pct = if ($total -gt 0) { [math]::Round(($compliant / $total) * 100, 2) } else { 0 }
    $overall = if ($pct -eq 100) { 'COMPLIANT' } else { 'NON-COMPLIANT' }
    $statusColor = if ($pct -eq 100) { '#28a745' } else { '#dc3545' }

    $tenantHeaderParts = [System.Collections.Generic.List[string]]::new()
    if (-not [string]::IsNullOrWhiteSpace($TenantInfo.DisplayName)) {
        $tenantHeaderParts.Add($TenantInfo.DisplayName)
    }
    if (-not [string]::IsNullOrWhiteSpace($TenantInfo.Domain) -and $TenantInfo.Domain -ne $TenantInfo.DisplayName) {
        $tenantHeaderParts.Add($TenantInfo.Domain)
    }
    $tenantLabel = $tenantHeaderParts -join ' - '
    $domainHtml = if (-not [string]::IsNullOrWhiteSpace($tenantLabel)) {
        "<p style='margin-top:6px;font-size:1.05em;font-weight:600'>$(ConvertTo-HtmlText $tenantLabel)</p>"
    }
    else {
        ''
    }

    $reportDate = ConvertTo-HtmlText (Get-Date -Format 'dd MMMM yyyy - HH:mm:ss')
    $policyNames = @($CheckResults | ForEach-Object { [string]$_.Policy } | Select-Object -Unique)
    $policiesCheckedDisplay = ConvertTo-HtmlText ($policyNames -join ', ')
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
<meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>ASD OWA Mailbox Policy Compliance Report</title>
<style>
body{font-family:'Segoe UI',Tahoma,Verdana,sans-serif;background:#f0f2f5;padding:20px;color:#212529;line-height:1.5}
.container{max-width:1200px;margin:0 auto;background:#fff;border-radius:10px;box-shadow:0 10px 30px rgba(0,0,0,.15);overflow:hidden}
.header{background:linear-gradient(135deg,#1e3c72,#2a5298);color:#fff;padding:30px;text-align:center}
.degraded-banner{background:#fff3cd;color:#664d03;border-left:5px solid #ffc107;padding:15px 25px;margin:20px 25px 0 25px;border-radius:5px}
.degraded-banner ul{margin:8px 0 0 20px}
.summary{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:16px;padding:20px 25px;background:#f8f9fa}
.card{background:#fff;padding:18px;border-radius:8px;box-shadow:0 2px 8px rgba(0,0,0,.08);text-align:center}
.card .value{font-size:2.1em;font-weight:700;margin-top:6px}
.card.total .value{color:#007bff}
.card.passed .value{color:#28a745}
.card.info .value{color:#fd7e14}
.card.failed .value{color:#dc3545}
.card.compliance .value{color:$statusColor}
.info-section{padding:20px 25px;border-bottom:1px solid #e9ecef}
.info-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));gap:12px}
.info-item{background:#f8f9fa;padding:10px 14px;border-radius:6px;border-left:4px solid #2a5298}
.results{padding:25px}
table{width:100%;border-collapse:collapse}
thead{background:linear-gradient(135deg,#1e3c72,#2a5298);color:#fff}
th,td{padding:11px 14px;border-bottom:1px solid #e9ecef;text-align:left}
tbody tr:nth-child(even){background:#f8f9fa}
.badge{display:inline-block;padding:4px 10px;border-radius:14px;font-weight:600;font-size:.85em;white-space:nowrap}
.pass{background:#d4edda;color:#155724;border:1px solid #c3e6cb}
.fail{background:#f8d7da;color:#721c24;border:1px solid #f5c6cb}
.ignored{background:#fff3cd;color:#856404;border:1px solid #ffeeba}
.na{background:#d1ecf1;color:#0c5460;border:1px solid #bee5eb}
.overall{background:$statusColor;color:#fff;text-align:center;padding:24px}
.footer{padding:20px;text-align:center;background:#f8f9fa;color:#6c757d;font-size:.9em;border-top:1px solid #e9ecef}
.footer a{color:#2a5298;text-decoration:none;font-weight:700}
.footer a:hover{text-decoration:underline}
</style>
</head>
<body>
  <div class="container">
    <div class="header">
      <h1>🛡️ ASD OWA Mailbox Policy Compliance Report</h1>
      $domainHtml
      <p>Generated: $reportDate</p>
    </div>
    $degradedBanner
    <div class="summary">
      <div class="card total"><div>Total Checks</div><div class="value">$total</div></div>
      <div class="card passed"><div>Passed</div><div class="value">$passed</div></div>
      <div class="card info"><div>Informational</div><div class="value">$informational</div></div>
      <div class="card failed"><div>Failed</div><div class="value">$failed</div></div>
      <div class="card compliance"><div>Compliance</div><div class="value">$pct%</div></div>
    </div>
    <div class="info-section">
      <div class="info-grid">
        <div class="info-item"><strong>Policies Checked:</strong> $policiesCheckedDisplay</div>
        <div class="info-item"><strong>Tenant ID:</strong> $tenantIdDisplay</div>
        <div class="info-item"><strong>Baseline Source:</strong> $baselineSourceDisplay</div>
      </div>
    </div>
    <div class="results">
      <table>
        <thead><tr><th>Status</th><th>Policy</th><th>Setting</th><th>Current</th><th>Required</th></tr></thead>
        <tbody>
"@)

    foreach ($r in $CheckResults) {
        $statusMeta = switch ($r.Status) {
            'PASS'    { @{ Class = 'pass'; Text = 'PASS' } }
            'IGNORED' { @{ Class = 'ignored'; Text = 'IGNORED' } }
            'N/A'     { @{ Class = 'na'; Text = 'N/A' } }
            default   { @{ Class = 'fail'; Text = 'FAIL' } }
        }
        [void]$sb.AppendLine(@"
          <tr>
            <td><span class="badge $($statusMeta.Class)">$(ConvertTo-HtmlText $statusMeta.Text)</span></td>
            <td><strong>$(ConvertTo-HtmlText $r.Policy)</strong></td>
            <td>$(ConvertTo-HtmlText $r.Setting)</td>
            <td>$(ConvertTo-HtmlText $r.CurrentValue)</td>
            <td>$(ConvertTo-HtmlText $r.RequiredValue)</td>
          </tr>
"@)
    }

    [void]$sb.AppendLine(@"
        </tbody>
      </table>
    </div>
    <div class="overall">
      <h2>Overall Status: $overall</h2>
      <p style="font-size:1.1em;margin-top:8px;">$compliant of $total checks are compliant or informational</p>
    </div>
    <div class="footer">
      <p><strong>Reference:</strong> <a href="https://blueprint.asd.gov.au/configuration/exchange-online/roles/outlook-web-app-policies/" target="_blank" rel="noopener noreferrer">ASD's Blueprint for Secure Cloud - OWA Mailbox Policies</a></p>
      <p style="margin-top:8px;"><strong>Documentation:</strong> <a href="https://github.com/directorcia/Office365/wiki/ASD-OWA-Mailbox-Configuration-Check" target="_blank" rel="noopener noreferrer">ASD OWA Mailbox Configuration Check Wiki</a> | <a href="https://github.com/directorcia/bp/wiki/Exchange-Online-OWA-Mailbox-Security-Controls" target="_blank" rel="noopener noreferrer">Security Controls Explanation</a></p>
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

function Invoke-OwaPolicyCheck {
    <#
    .SYNOPSIS
        Evaluates Exchange Online OWA mailbox policies against the ASD Blueprint baseline and writes reports.
    #>
    param(
        [Parameter(Mandatory)]
        [psobject]$Requirements,

        [Parameter(Mandatory)]
        [array]$Policies,

        [Parameter(Mandatory)]
        [pscustomobject]$TenantInfo,

        [Parameter(Mandatory)]
        [hashtable]$OutputPaths,

        [string[]]$IgnoreList,

        [switch]$IncludeAllPolicies,

        [switch]$ExportToCSV,

        [switch]$ExportJson,

        [switch]$NoBrowser
    )

    Write-ColorOutput "`n========================================" -Type Info
    Write-ColorOutput "  $script:ScriptName v$script:ScriptVersion" -Type Info
    Write-ColorOutput '  ASD Blueprint Compliance Check' -Type Info
    Write-ColorOutput "========================================`n" -Type Info

    # Normalize ignore list (supports array and comma-separated strings)
    $ignoredSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($item in @($IgnoreList)) {
        if ([string]::IsNullOrWhiteSpace([string]$item)) { continue }
        foreach ($part in ([string]$item -split ',')) {
            $trimmed = $part.Trim()
            if (-not [string]::IsNullOrWhiteSpace($trimmed)) {
                [void]$ignoredSet.Add($trimmed)
            }
        }
    }

    $results = [System.Collections.Generic.List[pscustomobject]]::new()
    $baselinePolicyProps = @($Requirements.PSObject.Properties | Where-Object { $_.MemberType -eq 'NoteProperty' })
    $baselinePolicyNames = @($baselinePolicyProps | ForEach-Object { $_.Name })

    # Build evaluation queue: all policies in baseline, plus any extra tenant policies if -IncludeAllPolicies
    $evalQueue = [System.Collections.Generic.List[hashtable]]::new()
    foreach ($policyName in $baselinePolicyNames) {
        $evalQueue.Add(@{
            PolicyName     = $policyName
            BaselineObject = $Requirements.$policyName
        })
    }

    if ($IncludeAllPolicies -and $baselinePolicyNames.Count -gt 0) {
        $defaultBaselineName = if ($baselinePolicyNames -contains 'OwaMailboxPolicy-Default') { 'OwaMailboxPolicy-Default' } else { $baselinePolicyNames[0] }
        $defaultBaselineObj = $Requirements.$defaultBaselineName
        $checkedSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($bn in $baselinePolicyNames) { [void]$checkedSet.Add($bn) }

        foreach ($tp in $Policies) {
            $tpName = if ($tp.PSObject.Properties.Name -contains 'Name' -and -not [string]::IsNullOrWhiteSpace([string]$tp.Name)) { [string]$tp.Name } else { [string]$tp.Identity }
            if (-not [string]::IsNullOrWhiteSpace($tpName) -and -not $checkedSet.Contains($tpName)) {
                [void]$checkedSet.Add($tpName)
                $evalQueue.Add(@{
                    PolicyName     = $tpName
                    BaselineObject = $defaultBaselineObj
                })
            }
        }
    }

    foreach ($entry in $evalQueue) {
        $policyName = $entry.PolicyName
        $baselinePolicy = $entry.BaselineObject
        $tenantPolicy = $Policies | Where-Object {
            ($_.PSObject.Properties.Name -contains 'Name' -and [string]$_.Name -eq $policyName) -or
            ($_.PSObject.Properties.Name -contains 'Identity' -and [string]$_.Identity -eq $policyName)
        } | Select-Object -First 1

        $settingNames = @($baselinePolicy.PSObject.Properties | Where-Object { $_.MemberType -eq 'NoteProperty' } | ForEach-Object { $_.Name })

        if ($null -eq $tenantPolicy) {
            Write-ColorOutput "Policy not found in tenant: $policyName" -Type Error
            foreach ($s in $settingNames) {
                $results.Add((Test-OwaSetting -PolicyName $policyName -SettingName $s -CurrentValue $null -RequiredValue $baselinePolicy.$s))
            }
            continue
        }

        $tenantPropNames = @($tenantPolicy.PSObject.Properties.Name)
        $processedActual = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

        foreach ($setting in $settingNames) {
            $required = $baselinePolicy.$setting
            $actualName = if ($script:PropertyAliases.Contains($setting)) { $script:PropertyAliases[$setting] } else { $setting }

            if ($ignoredSet.Contains($setting) -or $ignoredSet.Contains($actualName)) {
                $ignoredCurrent = if ($tenantPropNames -contains $actualName) { $tenantPolicy.$actualName } elseif ($tenantPropNames -contains $setting) { $tenantPolicy.$setting } else { $null }
                $results.Add((Test-OwaSetting -PolicyName $policyName -SettingName $setting -CurrentValue $ignoredCurrent -RequiredValue $required -Ignored))
                continue
            }

            if ($processedActual.Contains($actualName)) {
                continue
            }

            $current = $null
            $propPresent = ($tenantPropNames -contains $actualName)
            if ($propPresent) {
                $current = $tenantPolicy.$actualName
            }

            # Offline access fallback: Exchange Online OfflineEnabledWeb / OfflineEnabledWin or on-prem AllowOfflineOn
            if (($setting -eq 'OfflineAccessEnabled' -or $setting -eq 'OfflineEnabledWeb') -and (-not $propPresent -or $null -eq $current)) {
                foreach ($alt in @('OfflineEnabledWeb', 'OfflineEnabledWin', 'AllowOfflineOn')) {
                    if ($tenantPropNames -contains $alt) {
                        $altVal = $tenantPolicy.$alt
                        if ($null -ne $altVal) {
                            $current = $altVal
                            $actualName = $alt
                            $propPresent = $true
                            break
                        }
                    }
                }
            }

            if (-not $propPresent) {
                $results.Add((Test-OwaSetting -PolicyName $policyName -SettingName $setting -CurrentValue $null -RequiredValue $required -NotApplicable))
                continue
            }

            [void]$processedActual.Add($actualName)
            $results.Add((Test-OwaSetting -PolicyName $policyName -SettingName $setting -CurrentValue $current -RequiredValue $required))
        }
    }

    Write-ColorOutput "`n========================================" -Type Info
    Write-ColorOutput '  CHECK RESULTS' -Type Info
    Write-ColorOutput "========================================`n" -Type Info

    foreach ($r in $results) {
        $type = switch ($r.Status) {
            'PASS'    { 'Success' }
            'IGNORED' { 'Warning' }
            'N/A'     { 'Warning' }
            default   { 'Error' }
        }
        $sym = switch ($r.Status) {
            'PASS'    { '[✓]' }
            'IGNORED' { '[~]' }
            'N/A'     { '[≈]' }
            default   { '[✗]' }
        }
        Write-ColorOutput "$sym [$($r.Policy)] $($r.Setting)" -Type $type
        Write-ColorOutput "    Current : $($r.CurrentValue)" -Type Plain
        Write-ColorOutput "    Required: $($r.RequiredValue)" -Type Plain
        Write-ColorOutput "    Status  : $($r.Status)" -Type Plain
    }

    $total = $results.Count
    $passedExact = @($results | Where-Object { $_.Status -eq 'PASS' }).Count
    $informational = @($results | Where-Object { $_.Status -in @('IGNORED', 'N/A') }).Count
    $compliantCount = @($results | Where-Object { $_.Compliant }).Count
    $failed = $total - $compliantCount
    $pct = if ($total -gt 0) { [math]::Round(($compliantCount / $total) * 100, 2) } else { 0 }
    $overallCompliant = ($pct -eq 100)

    Write-ColorOutput '========================================' -Type Info
    Write-ColorOutput '  SUMMARY' -Type Info
    Write-ColorOutput '========================================' -Type Info
    Write-ColorOutput "Total Checks  : $total" -Type Plain
    Write-ColorOutput "Passed        : $passedExact" -Type Success
    Write-ColorOutput "Informational : $informational" -Type Warning
    Write-ColorOutput "Failed        : $failed" -Type $(if ($failed -gt 0) { 'Error' } else { 'Success' })
    Write-ColorOutput "Compliance    : $pct%" -Type Plain
    Write-ColorOutput ("Status        : " + $(if ($overallCompliant) { 'COMPLIANT ✓' } else { 'NON-COMPLIANT ✗' })) -Type $(if ($overallCompliant) { 'Success' } else { 'Error' })
    Write-ColorOutput "========================================`n" -Type Info

    $writtenCsv = $null
    if ($ExportToCSV) {
        $csvDir = Split-Path -Parent $OutputPaths.Csv
        if (-not [string]::IsNullOrWhiteSpace($csvDir) -and -not (Test-Path -LiteralPath $csvDir)) {
            $null = New-Item -Path $csvDir -ItemType Directory -Force -ErrorAction Stop
        }
        $results | Select-Object Policy, Setting, CurrentValue, RequiredValue, Status | Export-Csv -LiteralPath $OutputPaths.Csv -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
        $writtenCsv = $OutputPaths.Csv
        Write-ColorOutput "Results exported to: $writtenCsv" -Type Success
    }

    Write-ColorOutput 'Generating HTML report...' -Type Info
    $htmlOk = Export-HtmlReport -CheckResults @($results) -ReportPath $OutputPaths.Html -TenantInfo $TenantInfo
    if (-not $htmlOk) {
        throw "Failed to write HTML report to '$($OutputPaths.Html)'."
    }
    Write-ColorOutput "HTML report generated: $($OutputPaths.Html)" -Type Success

    $writtenJson = $null
    if ($ExportJson) {
        $jsonDir = Split-Path -Parent $OutputPaths.Json
        if (-not [string]::IsNullOrWhiteSpace($jsonDir) -and -not (Test-Path -LiteralPath $jsonDir)) {
            $null = New-Item -Path $jsonDir -ItemType Directory -Force -ErrorAction Stop
        }
        $policiesChecked = @($results | ForEach-Object { [string]$_.Policy } | Select-Object -Unique)
        $jsonPayload = [ordered]@{
            Metadata = [ordered]@{
                ScriptName      = $script:ScriptName
                ScriptVersion   = $script:ScriptVersion
                GeneratedUtc    = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
                BaselineSource  = Get-BaselineSourceDisplay -SourcePath $script:BaselineSourcePath -LoadedFromExternalSource $script:BaselineLoaded
                BaselinePath    = $script:BaselineSourcePath
                IgnoredSettings = @($ignoredSet)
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
                PoliciesChecked      = $policiesChecked.Count
                TotalChecks          = $total
                PassedChecks         = $passedExact
                InformationalChecks  = $informational
                CompliantChecks      = $compliantCount
                FailedChecks         = $failed
                CompliancePercentage = $pct
                Status               = if ($overallCompliant) { 'COMPLIANT' } else { 'NON-COMPLIANT' }
            }
            Checks = @($results)
        }
        $utf8Bom = [System.Text.UTF8Encoding]::new($true)
        [System.IO.File]::WriteAllText($OutputPaths.Json, ($jsonPayload | ConvertTo-Json -Depth 10), $utf8Bom)
        $writtenJson = $OutputPaths.Json
        Write-ColorOutput "JSON report exported to: $writtenJson" -Type Success
    }

    if (-not $NoBrowser -and -not (Test-IsHeadlessEnvironment)) {
        Write-ColorOutput 'Opening report in default browser...' -Type Info
        try {
            Start-Process -FilePath $OutputPaths.Html -ErrorAction Stop
        }
        catch {
            Write-ColorOutput "Could not automatically open browser: $($_.Exception.Message)" -Type Warning
            Write-ColorOutput "Please open the report manually: $($OutputPaths.Html)" -Type Warning
        }
    }

    return [pscustomobject]@{
        ScriptVersion        = $script:ScriptVersion
        Tenant               = $TenantInfo
        BaselineSource       = Get-BaselineSourceDisplay -SourcePath $script:BaselineSourcePath -LoadedFromExternalSource $script:BaselineLoaded
        Degraded             = $script:Degraded
        DegradedReasons      = @($script:DegradedReasons)
        PoliciesChecked      = @($results | ForEach-Object { [string]$_.Policy } | Select-Object -Unique).Count
        TotalChecks          = $total
        PassedChecks         = $passedExact
        InformationalChecks  = $informational
        CompliantChecks      = $compliantCount
        FailedChecks         = $failed
        CompliancePercentage = $pct
        Compliant            = $overallCompliant
        HtmlReportPath       = $OutputPaths.Html
        CsvReportPath        = $writtenCsv
        JsonReportPath       = $writtenJson
        LogPath              = if ($DetailedLogging) { $OutputPaths.Log } else { $null }
        CheckResults         = @($results)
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
        Html = Resolve-OutputFilePath -ExplicitPath $HTMLPath -BaseFolder $baseOutputDir -DefaultFileName "asd-owamail-get-$script:RunTimestamp.html"
        Csv  = Resolve-OutputFilePath -ExplicitPath $CSVPath -BaseFolder $baseOutputDir -DefaultFileName "asd-owamail-get-$script:RunTimestamp.csv"
        Json = Resolve-OutputFilePath -ExplicitPath $JsonPath -BaseFolder $baseOutputDir -DefaultFileName "asd-owamail-get-$script:RunTimestamp.json"
        Log  = Resolve-OutputFilePath -ExplicitPath $LogPath -BaseFolder $baseOutputDir -DefaultFileName "asd-owamail-get-$script:RunTimestamp.log"
    }

    Write-LogEntry -Message '=== ASD OWA Mailbox Policy Settings Check Started ===' -Level 'INFO'
    Write-LogEntry -Message "Script Version: $script:ScriptVersion | PowerShell: $($PSVersionTable.PSVersion)" -Level 'INFO'

    Write-ColorOutput "`n========================================" -Type Info
    Write-ColorOutput '  ASD OWA Mailbox Policy Settings Check' -Type Info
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

    # 3. Verify tenant before reading OWA policies or writing any files
    $tenantInfo = Test-ExoTenantMatch -ExpectedTenant $TenantId
    if (-not $tenantInfo.Matched) {
        Write-ColorOutput "`nTenant verification failed. No files were written." -Type Error
        Exit-Script -Code 1
    }

    # 4. Validate permissions and retrieve OWA mailbox policies (before writing any files)
    $permResult = Test-ExchangePermission
    if (-not $permResult.Authorized) {
        Write-ColorOutput "`nScript cannot continue without Exchange Online OWA policy read access." -Type Error
        Exit-Script -Code 1
    }

    # 5. Load baseline settings
    $baseline = Get-BaselineSetting -Path $script:BaselineSourcePath

    # 6. Run compliance checks and write reports
    $summaryResult = Invoke-OwaPolicyCheck -Requirements $baseline -Policies $permResult.Policies -TenantInfo $tenantInfo -OutputPaths $outputPaths -IgnoreList $IgnoreSettings -IncludeAllPolicies:$IncludeAllPolicies -ExportToCSV:$ExportToCSV -ExportJson:$ExportJson -NoBrowser:$NoBrowser

    # 7. Flush buffered log entries only after successful run
    if ($DetailedLogging) {
        Write-LogEntry -Message '=== ASD OWA Mailbox Policy Settings Check Completed ===' -Level 'INFO'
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
