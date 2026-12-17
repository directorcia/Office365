<#
.SYNOPSIS
    Reports inactive, never-signed-in, disabled and unlicensed users in a Microsoft 365 tenant.

.DESCRIPTION
    m365-inactiveusers-get.ps1 reads every user in a Microsoft Entra ID (Microsoft 365) tenant through
    Microsoft Graph, works out when each user last signed in, and reports who is active, inactive,
    has never signed in, is disabled, or has sign-in data that cannot be read. It also reports
    licence assignments (SKU names, group-based assignments and assignment errors) and guest users.

    Outputs (by default in the folder that contains the script):
      - inactive-users-yyyy-MM-dd-HHmm.csv            CSV of every processed user (on by default)
      - inactive-users-report-yyyy-MM-dd-HHmm.html    Searchable HTML dashboard (on by default)
      - inactive-users-yyyy-MM-dd-HHmm.json           Metadata, summary, data quality and users (-ExportJson)
      - check-inactive-users-yyyy-MM-dd-HHmm.txt      Run log
    No file is written when the script stops with exit code 1 (for example a tenant mismatch).

    The script is strictly read-only. It only sends Microsoft Graph GET requests:
      - /v1.0/organization     tenant name, tenant ID and verified domains
      - /v1.0/subscribedSkus   licence SKU names (optional; SKU IDs are shown when it cannot be read)
      - /v1.0/users            all pages, including signInActivity

    Inactivity logic:
      - The most recent of signInActivity.lastSignInDateTime (interactive),
        lastNonInteractiveSignInDateTime and lastSuccessfulSignInDateTime is used, so users who only
        sign in non-interactively (for example token refresh from Outlook or Teams) are not reported
        as inactive. The interactive and non-interactive timestamps are kept in the output.
      - Active:          most recent sign-in is within -InactiveDays.
      - Inactive:        most recent sign-in is older than -InactiveDays.
      - Never Logged On: sign-in data is readable for the tenant and the user has no sign-in timestamp.
      - Unknown:         sign-in data cannot be read (the tenant has no Microsoft Entra ID P1/P2 licence,
                         or the session does not have AuditLog.Read.All). The run is marked degraded.
      - Disabled accounts (accountEnabled = false) are counted separately and are not included in the
        Active, Inactive, Never Logged On or Unknown totals. Their ActivityStatus is still reported.

    Sign-in options:
      - Default: interactive browser sign-in (falls back to device code if the local listener fails).
      - -UseDeviceCode (alias -Device): device code sign-in for headless or remote sessions.
      - -ClientId with -CertificateThumbprint or -CertificateFilePath: app-only certificate sign-in.
      - An existing Connect-MgGraph session is reused when it already has the required permissions
        (-SkipConnection forces reuse and never signs in).
    The script only disconnects from Microsoft Graph when it made the connection itself.

    Permissions (delegated scopes or application permissions):
      - User.Read.All (or Directory.Read.All)  users and licence assignments (required)
      - AuditLog.Read.All                      signInActivity (required for accurate results)
      - Directory.Read.All                     tenant details and licence SKU names
    signInActivity also needs a Microsoft Entra ID P1 or P2 licence in the tenant. Delegated sign-in
    needs a role that can read sign-in activity, such as Reports Reader, Security Reader or Global Reader.

.PARAMETER DebugMode
    Write detailed per-user processing details to the console and the log file.

.PARAMETER InactiveDays
    Number of days without a sign-in after which an account is reported as inactive (1-365, default 90).
    Alias: DaysInactive.

.PARAMETER IncludeGuests
    Include guest (external) users. On by default; use -IncludeGuests:$false to exclude guests.

.PARAMETER GenerateHtmlReport
    Write the HTML report. On by default; use -GenerateHtmlReport:$false to skip it.

.PARAMETER OpenReportInBrowser
    Open the HTML report in the default browser when the script finishes. On by default; use
    -OpenReportInBrowser:$false or -NoBrowser to skip it. The browser is never opened in a
    non-interactive session or on Linux without a graphical display.

.PARAMETER NoBrowser
    Do not open the HTML report in the default browser (same as -OpenReportInBrowser:$false).

.PARAMETER OutputPath
    Where to write the reports. Accepts a folder or a file path, relative paths and ~. Alias: OutputFolder.
    A folder (an existing folder, a path ending in / or \, or a path without a file extension) gets the
    default timestamped file names. A file path such as ./reports/contoso.html is used for the HTML
    report, and the CSV, JSON and log files use the same name with .csv, .json and -log.txt. Missing
    folders are created. Default: the folder that contains the script.

.PARAMETER ExportCsv
    Write the CSV export. On by default; use -ExportCsv:$false to skip it.

.PARAMETER ExportJson
    Also write a JSON file with run metadata, summary counts, data quality and every user.

.PARAMETER TenantId
    Expected tenant, as a tenant ID (GUID) or any verified domain (for example contoso.onmicrosoft.com).
    The script stops with exit code 1, before reading users or writing any file, when the signed-in
    tenant is different or cannot be read. Also used as the sign-in tenant for interactive, device code
    and certificate sign-in (required for certificate sign-in).

.PARAMETER UseDeviceCode
    Sign in with the device code flow instead of the interactive browser flow. Alias: Device.

.PARAMETER ClientId
    Application (client) ID for app-only certificate sign-in. Alias: AppId.
    Requires -TenantId and either -CertificateThumbprint or -CertificateFilePath.

.PARAMETER CertificateThumbprint
    Thumbprint of a certificate in the current user's certificate store, for app-only sign-in.

.PARAMETER CertificateFilePath
    Path to a .pfx certificate file for app-only sign-in. Use with -CertificatePassword when the file is
    password protected.

.PARAMETER CertificatePassword
    Password of the -CertificateFilePath file, as a SecureString.

.PARAMETER SkipConnection
    Reuse the current Microsoft Graph session (from Connect-MgGraph) and never sign in.
    The script exits with code 1 when there is no session.

.PARAMETER SkipModuleInstall
    Do not install Microsoft.Graph.Authentication when it is missing; exit with code 1 instead.

.PARAMETER FailOnDegraded
    Exit with code 2 instead of 0 when the reports were written but some data could not be read
    (for example sign-in activity or tenant details).

.PARAMETER PassThru
    Also write the per-user result objects to the pipeline.

.EXAMPLE
    .\m365-inactiveusers-get.ps1

    Interactive sign-in, 90-day threshold, guests included, CSV and HTML report written next to the
    script and opened in the browser.

.EXAMPLE
    .\m365-inactiveusers-get.ps1 -InactiveDays 30 -IncludeGuests:$false -NoBrowser -OutputPath ~/reports

    30-day threshold, members only, reports written to ~/reports without opening a browser.

.EXAMPLE
    .\m365-inactiveusers-get.ps1 -UseDeviceCode -TenantId contoso.onmicrosoft.com -ExportJson

    Device code sign-in to the expected tenant, with an additional JSON export.

.EXAMPLE
    $password = Read-Host -AsSecureString -Prompt 'PFX password'
    .\m365-inactiveusers-get.ps1 -ClientId 00000000-0000-0000-0000-000000000000 -TenantId contoso.onmicrosoft.com -CertificateFilePath ./app.pfx -CertificatePassword $password -NoBrowser -FailOnDegraded

    Unattended app-only run. Exits 2 when sign-in activity or tenant details could not be read.

.EXAMPLE
    Connect-MgGraph -Scopes User.Read.All,Directory.Read.All,AuditLog.Read.All
    $users = .\m365-inactiveusers-get.ps1 -SkipConnection -GenerateHtmlReport:$false -PassThru
    $users | Where-Object { $_.ReviewCategory -eq 'Inactive' -and -not $_.IsUnlicensed }

    Reuse an existing session and work with the results in PowerShell (the session stays connected).

.INPUTS
    None. You cannot pipe objects to this script.

.OUTPUTS
    None by default. With -PassThru, one PSCustomObject per processed user with the CSV columns:
    DisplayName, UserPrincipalName, UserType, AccountEnabled, ActivityStatus, LastSignIn,
    DaysSinceLastSignIn, IsUnlicensed, Licenses, CreatedDate, AccountState, ReviewCategory,
    LastInteractiveSignIn, LastNonInteractiveSignIn, LastSuccessfulSignIn, LicenseCount, LicenseSkus,
    GroupAssignedLicenseCount, LicenseAssignmentErrors, UserId.

.NOTES
    Version: 2.0
    Script provided as is. Use at own risk. No guarantees or warranty provided.
    Source: https://github.com/directorcia/Office365/blob/master/m365-inactiveusers-get.ps1

    Exit codes:
      0  Completed and all data was read (or data was incomplete and -FailOnDegraded was not used).
      1  Failed: module missing, sign-in failed, tenant mismatch or unreadable with -TenantId, users
         could not be read, or the reports could not be written. No report files are written.
      2  Reports written but data is incomplete (degraded) and -FailOnDegraded was specified.

    Times in the CSV, HTML and JSON are local times of the computer that runs the script.

.LINK
    https://github.com/directorcia/Office365/wiki/Microsoft-365-Inactive-Users-Check-Script

.LINK
    https://github.com/directorcia/Office365/blob/master/m365-inactiveusers-get.ps1

.LINK
    https://learn.microsoft.com/en-us/graph/api/resources/signinactivity
#>
#Requires -Version 5.1
[CmdletBinding(DefaultParameterSetName = 'Interactive')]
param(
    [Parameter(HelpMessage = 'Write detailed per-user processing details')]
    [switch]$DebugMode,

    [Parameter(HelpMessage = 'Number of days to consider a user inactive (default: 90 days)')]
    [ValidateRange(1, 365)]
    [Alias('DaysInactive')]
    [int]$InactiveDays = 90,

    [Parameter(HelpMessage = 'Include guest/external users in the analysis (default: on)')]
    [switch]$IncludeGuests,

    [Parameter(HelpMessage = 'Generate HTML report (default: on)')]
    [switch]$GenerateHtmlReport,

    [Parameter(HelpMessage = 'Automatically open HTML report in browser when completed (default: on)')]
    [switch]$OpenReportInBrowser,

    [switch]$NoBrowser,

    [Alias('OutputFolder')]
    [string]$OutputPath,

    [switch]$ExportCsv,

    [switch]$ExportJson,

    [string]$TenantId,

    [Parameter(ParameterSetName = 'DeviceCode')]
    [Alias('Device')]
    [switch]$UseDeviceCode,

    [Parameter(ParameterSetName = 'CertificateThumbprint', Mandatory = $true)]
    [Parameter(ParameterSetName = 'CertificateFile', Mandatory = $true)]
    [Alias('AppId')]
    [string]$ClientId,

    [Parameter(ParameterSetName = 'CertificateThumbprint', Mandatory = $true)]
    [string]$CertificateThumbprint,

    [Parameter(ParameterSetName = 'CertificateFile', Mandatory = $true)]
    [string]$CertificateFilePath,

    [Parameter(ParameterSetName = 'CertificateFile')]
    [securestring]$CertificatePassword,

    [Parameter(ParameterSetName = 'ExistingSession')]
    [switch]$SkipConnection,

    [switch]$SkipModuleInstall,

    [switch]$FailOnDegraded,

    [switch]$PassThru
)

$script:ScriptVersion = '2.0'
$script:WikiUrl = 'https://github.com/directorcia/Office365/wiki/Microsoft-365-Inactive-Users-Check-Script'
$script:GraphBaseUri = 'https://graph.microsoft.com'
$script:DelegatedScopes = @('User.Read.All', 'Directory.Read.All', 'AuditLog.Read.All')
$script:ParameterSetName = $PSCmdlet.ParameterSetName
$script:ConnectedByScript = $false
$script:ExitCode = 0
$script:OutputsWritten = $false
$script:OutputPlan = $null
$script:LogLines = [System.Collections.Generic.List[string]]::new()
$script:UserResults = [System.Collections.Generic.List[object]]::new()
$script:DataQualityIssues = [System.Collections.Generic.List[string]]::new()
$script:SignInDataAvailable = $false
$script:Summary = $null
$script:Tenant = [pscustomobject]@{ Name = 'Unknown'; Id = 'Unknown'; DefaultDomain = 'Unknown'; VerifiedDomains = @() }
$script:ConnectedAs = 'Unknown'
$script:RunStamp = Get-Date -Format 'yyyy-MM-dd-HHmm'

# Backwards compatible switches that default to on when they are not specified.
$script:IncludeGuestsEnabled = if ($PSBoundParameters.ContainsKey('IncludeGuests')) { $IncludeGuests.IsPresent } else { $true }
$script:GenerateHtmlReportEnabled = if ($PSBoundParameters.ContainsKey('GenerateHtmlReport')) { $GenerateHtmlReport.IsPresent } else { $true }
$script:OpenReportInBrowserEnabled = if ($PSBoundParameters.ContainsKey('OpenReportInBrowser')) { $OpenReportInBrowser.IsPresent } else { $true }
if ($NoBrowser) { $script:OpenReportInBrowserEnabled = $false }
$script:ExportCsvEnabled = if ($PSBoundParameters.ContainsKey('ExportCsv')) { $ExportCsv.IsPresent } else { $true }

function Write-Status {
    <#
    .SYNOPSIS
        Writes coloured console output (the one place the script calls Write-Host).
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Coloured interactive console output. Write-Host writes to the information stream (6) in PowerShell 5+, so it can still be captured or silenced.')]
    param(
        [Parameter(Position = 0)]
        [AllowEmptyString()]
        [string]$Message = '',

        [Parameter(Position = 1)]
        [string]$Color = 'White'
    )

    Write-Host $Message -ForegroundColor $Color
}

function Write-LogMessage {
    <#
    .SYNOPSIS
        Writes a console message and keeps it for the log file (written only when reports are written).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true, Position = 0)]
        [AllowEmptyString()]
        [string]$Message,

        [Parameter()]
        [ValidateSet('Information', 'Warning', 'Error', 'Success')]
        [string]$Level = 'Information'
    )

    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $script:LogLines.Add("[$timestamp] [$Level] $Message")

    $color = switch ($Level) {
        'Success' { 'Green' }
        'Warning' { 'Yellow' }
        'Error' { 'Red' }
        default { 'White' }
    }
    Write-Status $Message $color
}

function Add-DataQualityIssue {
    <#
    .SYNOPSIS
        Records a data quality problem (the run is then reported as degraded).
    #>
    param([Parameter(Mandatory = $true)][string]$Message)
    $script:DataQualityIssues.Add($Message)
    Write-LogMessage "⚠️ $Message" -Level Warning
}

function Disconnect-GraphIfOwned {
    <#
    .SYNOPSIS
        Disconnects from Microsoft Graph only when this script created the connection.
    #>
    if ($script:ConnectedByScript) {
        try {
            Disconnect-MgGraph -ErrorAction Stop | Out-Null
            Write-LogMessage 'Disconnected from Microsoft Graph' -Level Information
        }
        catch {
            Write-Verbose "Disconnect-MgGraph failed: $($_.Exception.Message)"
        }
        $script:ConnectedByScript = $false
    }
}

function ConvertTo-HtmlEncoded {
    <#
    .SYNOPSIS
        HTML-encodes text before it is placed in the report.
    #>
    param([AllowNull()][object]$Text)
    if ($null -eq $Text) { return '' }
    return [System.Net.WebUtility]::HtmlEncode([string]$Text)
}

function Resolve-OutputPlan {
    <#
    .SYNOPSIS
        Works out the output file paths (file or folder, relative paths and ~) without creating anything.
    #>
    param(
        [AllowEmptyString()][string]$Path,
        [Parameter(Mandatory = $true)][string]$Stamp
    )

    $folder = $null
    $stem = $null
    if ([string]::IsNullOrWhiteSpace($Path)) {
        $folder = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).ProviderPath }
    }
    else {
        $trimmed = $Path.Trim()
        if ($trimmed -eq '~' -or $trimmed -match '^~[\\/]') { $trimmed = $HOME + $trimmed.Substring(1) }
        $resolved = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($trimmed)
        $isFolder = (Test-Path -LiteralPath $resolved -PathType Container) -or ($trimmed -match '[\\/]$') -or (-not [System.IO.Path]::HasExtension($resolved))
        if ($isFolder) {
            $folder = $resolved.TrimEnd('\', '/')
            if (-not $folder) { $folder = $resolved }
        }
        else {
            $folder = Split-Path -Path $resolved -Parent
            if (-not $folder) { $folder = (Get-Location).ProviderPath }
            $stem = [System.IO.Path]::GetFileNameWithoutExtension($resolved)
        }
    }

    if ($stem) {
        return [pscustomobject]@{
            Folder   = $folder
            HtmlPath = Join-Path -Path $folder -ChildPath "$stem.html"
            CsvPath  = Join-Path -Path $folder -ChildPath "$stem.csv"
            JsonPath = Join-Path -Path $folder -ChildPath "$stem.json"
            LogPath  = Join-Path -Path $folder -ChildPath "$stem-log.txt"
        }
    }
    return [pscustomobject]@{
        Folder   = $folder
        HtmlPath = Join-Path -Path $folder -ChildPath "inactive-users-report-$Stamp.html"
        CsvPath  = Join-Path -Path $folder -ChildPath "inactive-users-$Stamp.csv"
        JsonPath = Join-Path -Path $folder -ChildPath "inactive-users-$Stamp.json"
        LogPath  = Join-Path -Path $folder -ChildPath "check-inactive-users-$Stamp.txt"
    }
}

function Get-GraphErrorStatusCode {
    <#
    .SYNOPSIS
        Returns the HTTP status code of a Microsoft Graph error record, or 0 when unknown.
    #>
    param([System.Management.Automation.ErrorRecord]$ErrorRecord)
    $exception = $ErrorRecord.Exception
    while ($exception) {
        $response = $exception.PSObject.Properties['Response']
        if ($response -and $response.Value -and $response.Value.PSObject.Properties['StatusCode']) {
            try { return [int]$response.Value.StatusCode } catch { Write-Verbose 'Status code is not numeric.' }
        }
        $exception = $exception.InnerException
    }
    $text = "$($ErrorRecord.Exception.Message) $($ErrorRecord.ErrorDetails)"
    if ($text -match '\b(400|401|403|404|408|429|500|502|503|504)\b') { return [int]$Matches[1] }
    if ($text -match 'Forbidden|Authorization_RequestDenied|Authentication_RequestFromNonPremiumTenant') { return 403 }
    if ($text -match 'TooManyRequests') { return 429 }
    if ($text -match 'ServiceUnavailable|InternalServerError|BadGateway|GatewayTimeout') { return 503 }
    return 0
}

function Get-GraphFailureMessage {
    <#
    .SYNOPSIS
        Short, actionable description of a failed Graph read.
    #>
    param([System.Management.Automation.ErrorRecord]$ErrorRecord, [string]$Permission)
    $statusCode = Get-GraphErrorStatusCode -ErrorRecord $ErrorRecord
    $firstLine = (([string]$ErrorRecord.Exception.Message) -split '\r?\n')[0]
    if ($statusCode -eq 401 -or $statusCode -eq 403) {
        return "Access denied (HTTP $statusCode). Grant $Permission and a role that can read it."
    }
    if ($statusCode -gt 0) { return "HTTP $statusCode - $firstLine" }
    return $firstLine
}

function Invoke-GraphGetAll {
    <#
    .SYNOPSIS
        Sends a Graph GET request and follows @odata.nextLink so every page is returned.
        Retries throttling (429) and transient server errors (5xx) with exponential back-off.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$Uri,

        [int]$MaxRetries = 4
    )

    $items = [System.Collections.Generic.List[object]]::new()
    $nextUri = $Uri
    while ($nextUri) {
        $attempt = 0
        $response = $null
        while ($true) {
            try {
                $response = Invoke-MgGraphRequest -Method GET -Uri $nextUri -OutputType PSObject -ErrorAction Stop
                break
            }
            catch {
                $statusCode = Get-GraphErrorStatusCode -ErrorRecord $_
                $attempt++
                if (($statusCode -eq 429 -or $statusCode -ge 500) -and $attempt -le $MaxRetries) {
                    $delay = [int][math]::Pow(2, $attempt)
                    Write-Verbose "Graph request returned $statusCode; retry $attempt of $MaxRetries in $delay s: $nextUri"
                    Start-Sleep -Seconds $delay
                    continue
                }
                throw
            }
        }

        if ($null -eq $response) { break }
        if ($response.PSObject.Properties['value']) {
            foreach ($item in @($response.value)) {
                if ($null -ne $item) { $items.Add($item) }
            }
            $nextLinkProperty = $response.PSObject.Properties['@odata.nextLink']
            $nextUri = if ($nextLinkProperty -and $nextLinkProperty.Value) { [string]$nextLinkProperty.Value } else { $null }
        }
        else {
            $items.Add($response)
            $nextUri = $null
        }
    }
    return , $items
}

function Test-ExpectedTenant {
    <#
    .SYNOPSIS
        Returns $true when the expected tenant (GUID or verified domain) matches the session tenant.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$Expected,
        [string]$ActualTenantId,
        [string[]]$VerifiedDomains
    )
    $value = $Expected.Trim()
    $expectedGuid = [guid]::Empty
    if ([guid]::TryParse($value, [ref]$expectedGuid)) {
        $actualGuid = [guid]::Empty
        return ([guid]::TryParse([string]$ActualTenantId, [ref]$actualGuid) -and $actualGuid -eq $expectedGuid)
    }
    foreach ($domain in @($VerifiedDomains)) {
        if ($domain -and $domain.Trim().ToLowerInvariant() -eq $value.ToLowerInvariant()) { return $true }
    }
    return $false
}

function Test-RequiredGraphScope {
    <#
    .SYNOPSIS
        Returns $true when a Graph session can read users (User.Read.All or Directory.Read.All) and sign-in activity (AuditLog.Read.All).
    #>
    param([AllowNull()][string[]]$Scopes)
    $list = @($Scopes | Where-Object { $_ })
    $canReadUsers = @($list | Where-Object { $_ -in @('User.Read.All', 'User.ReadWrite.All', 'Directory.Read.All', 'Directory.ReadWrite.All') }).Count -gt 0
    $canReadSignIns = $list -contains 'AuditLog.Read.All'
    return ($canReadUsers -and $canReadSignIns)
}

function ConvertTo-UtcDateTime {
    <#
    .SYNOPSIS
        Converts a Graph timestamp (string or DateTime) to a UTC DateTime, or $null when empty or invalid.
    #>
    param([AllowNull()][object]$Value)
    if ($null -eq $Value) { return $null }
    $result = $null
    if ($Value -is [datetime]) {
        $result = switch ($Value.Kind) {
            'Local' { $Value.ToUniversalTime() }
            'Utc' { $Value }
            default { [datetime]::SpecifyKind($Value, [System.DateTimeKind]::Utc) }
        }
    }
    elseif ($Value -is [System.DateTimeOffset]) {
        $result = $Value.UtcDateTime
    }
    else {
        $text = ([string]$Value).Trim()
        if (-not $text) { return $null }
        $parsed = [System.DateTimeOffset]::MinValue
        $styles = [System.Globalization.DateTimeStyles]::AssumeUniversal -bor [System.Globalization.DateTimeStyles]::AdjustToUniversal
        if (-not [System.DateTimeOffset]::TryParse($text, [System.Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$parsed)) { return $null }
        $result = $parsed.UtcDateTime
    }
    # Graph uses 0001-01-01 style placeholders for "no value".
    if ($result.Year -lt 2000) { return $null }
    return $result
}

function Format-LocalTimestamp {
    <#
    .SYNOPSIS
        Formats a UTC DateTime as local time (yyyy-MM-dd HH:mm:ss), or returns the fallback text.
    #>
    param([AllowNull()][object]$UtcDate, [string]$Fallback = '')
    if ($null -eq $UtcDate) { return $Fallback }
    return ([datetime]$UtcDate).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture)
}

function Get-SignInDetail {
    <#
    .SYNOPSIS
        Reads every signInActivity timestamp and returns them with the most recent valid sign-in.
    #>
    param([AllowNull()][object]$SignInActivity)
    $interactive = $null
    $nonInteractive = $null
    $successful = $null
    if ($null -ne $SignInActivity) {
        $interactive = ConvertTo-UtcDateTime $SignInActivity.lastSignInDateTime
        $nonInteractive = ConvertTo-UtcDateTime $SignInActivity.lastNonInteractiveSignInDateTime
        $successful = ConvertTo-UtcDateTime $SignInActivity.lastSuccessfulSignInDateTime
    }
    $mostRecent = $null
    foreach ($candidate in @($interactive, $nonInteractive, $successful)) {
        if ($null -ne $candidate -and ($null -eq $mostRecent -or $candidate -gt $mostRecent)) { $mostRecent = $candidate }
    }
    return [pscustomobject]@{
        Interactive    = $interactive
        NonInteractive = $nonInteractive
        Successful     = $successful
        MostRecent     = $mostRecent
    }
}

function Get-ActivityStatus {
    <#
    .SYNOPSIS
        Returns Active, Inactive, Never Logged On or Unknown for one user.
    #>
    param(
        [AllowNull()][object]$MostRecentUtc,
        [Parameter(Mandatory = $true)][datetime]$CutoffUtc,
        [Parameter(Mandatory = $true)][bool]$SignInDataAvailable
    )
    if (-not $SignInDataAvailable) { return 'Unknown' }
    if ($null -eq $MostRecentUtc) { return 'Never Logged On' }
    if ([datetime]$MostRecentUtc -lt $CutoffUtc) { return 'Inactive' }
    return 'Active'
}

function Get-LicenseDetail {
    <#
    .SYNOPSIS
        Summarises assignedLicenses and licenseAssignmentStates for one user.
    #>
    param(
        [AllowNull()][object]$User,
        [hashtable]$SkuNames = @{}
    )
    $skuIds = @($User.assignedLicenses | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_.skuId } | Where-Object { $_ })
    $names = @($skuIds | ForEach-Object { if ($SkuNames.ContainsKey($_.ToLowerInvariant())) { $SkuNames[$_.ToLowerInvariant()] } else { $_ } } | Sort-Object)
    $states = @($User.licenseAssignmentStates | Where-Object { $null -ne $_ })
    $groupAssigned = @($states | Where-Object { $_.assignedByGroup }).Count
    $errors = @($states | Where-Object { $_.error -and [string]$_.error -ne 'None' } | ForEach-Object {
            $skuId = [string]$_.skuId
            $skuName = if ($skuId -and $SkuNames.ContainsKey($skuId.ToLowerInvariant())) { $SkuNames[$skuId.ToLowerInvariant()] } else { $skuId }
            "$skuName ($($_.error))"
        })
    $count = $skuIds.Count
    return [pscustomobject]@{
        IsUnlicensed  = ($count -eq 0)
        Count         = $count
        Skus          = ($names -join '; ')
        Text          = if ($count -eq 0) { 'No licenses assigned' } else { "Licensed ($count): $($names -join ', ')" }
        GroupAssigned = $groupAssigned
        Errors        = ($errors -join '; ')
    }
}

function Get-InactiveUserReport {
    <#
    .SYNOPSIS
        Builds one result object per user and the summary counts.
    #>
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Users,
        [Parameter(Mandatory = $true)][datetime]$CutoffUtc,
        [Parameter(Mandatory = $true)][bool]$SignInDataAvailable,
        [hashtable]$SkuNames = @{}
    )

    $nowUtc = (Get-Date).ToUniversalTime()
    $summary = [ordered]@{
        TotalUsers              = 0
        ActiveUsers             = 0
        InactiveUsers           = 0
        NeverLoggedOn           = 0
        UnknownActivity         = 0
        DisabledUsers           = 0
        UnlicensedUsers         = 0
        LicensedInactiveUsers   = 0
        LicenseAssignmentErrors = 0
        GuestUsers              = 0
        GuestsExcluded          = 0
    }
    $results = [System.Collections.Generic.List[object]]::new()

    foreach ($user in $Users) {
        if ($null -eq $user) { continue }
        $isGuest = ([string]$user.userType) -eq 'Guest'
        if ($isGuest -and -not $script:IncludeGuestsEnabled) {
            $summary.GuestsExcluded++
            continue
        }

        $isDisabled = ($null -ne $user.accountEnabled) -and ([string]$user.accountEnabled -eq 'False')
        $signIn = Get-SignInDetail -SignInActivity $user.signInActivity
        $status = Get-ActivityStatus -MostRecentUtc $signIn.MostRecent -CutoffUtc $CutoffUtc -SignInDataAvailable $SignInDataAvailable
        $days = $null
        if ($null -ne $signIn.MostRecent) {
            $days = [int][math]::Max(0, [math]::Floor(($nowUtc - $signIn.MostRecent).TotalDays))
        }
        $license = Get-LicenseDetail -User $user -SkuNames $SkuNames

        $category = 'Disabled'
        if (-not $isDisabled) {
            $category = switch ($status) {
                'Active' { 'Active' }
                'Inactive' { 'Inactive' }
                'Never Logged On' { 'Never Logged On' }
                default { 'Sign-in data unavailable' }
            }
        }

        $summary.TotalUsers++
        if ($isDisabled) { $summary.DisabledUsers++ }
        else {
            switch ($status) {
                'Active' { $summary.ActiveUsers++ }
                'Inactive' { $summary.InactiveUsers++ }
                'Never Logged On' { $summary.NeverLoggedOn++ }
                default { $summary.UnknownActivity++ }
            }
            if (-not $license.IsUnlicensed -and ($status -eq 'Inactive' -or $status -eq 'Never Logged On')) { $summary.LicensedInactiveUsers++ }
        }
        if ($license.IsUnlicensed) { $summary.UnlicensedUsers++ }
        if ($license.Errors) { $summary.LicenseAssignmentErrors++ }
        if ($isGuest) { $summary.GuestUsers++ }

        $lastSignInText = 'Unknown'
        if ($null -ne $signIn.MostRecent) { $lastSignInText = Format-LocalTimestamp $signIn.MostRecent }
        elseif ($SignInDataAvailable) { $lastSignInText = 'Never' }
        $unknownFallback = if ($SignInDataAvailable) { '' } else { 'Unknown' }
        $created = ConvertTo-UtcDateTime $user.createdDateTime
        $createdText = if ($created) { $created.ToLocalTime().ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture) } else { 'Unknown' }

        $result = [pscustomobject][ordered]@{
            DisplayName               = [string]$user.displayName
            UserPrincipalName         = [string]$user.userPrincipalName
            UserType                  = [string]$user.userType
            AccountEnabled            = (-not $isDisabled)
            ActivityStatus            = $status
            LastSignIn                = $lastSignInText
            DaysSinceLastSignIn       = $days
            IsUnlicensed              = $license.IsUnlicensed
            Licenses                  = $license.Text
            CreatedDate               = $createdText
            AccountState              = if ($isDisabled) { 'Disabled' } else { 'Enabled' }
            ReviewCategory            = $category
            LastInteractiveSignIn     = Format-LocalTimestamp $signIn.Interactive $unknownFallback
            LastNonInteractiveSignIn  = Format-LocalTimestamp $signIn.NonInteractive $unknownFallback
            LastSuccessfulSignIn      = Format-LocalTimestamp $signIn.Successful $unknownFallback
            LicenseCount              = $license.Count
            LicenseSkus               = $license.Skus
            GroupAssignedLicenseCount = $license.GroupAssigned
            LicenseAssignmentErrors   = $license.Errors
            UserId                    = [string]$user.id
        }
        $results.Add($result)

        if ($DebugMode) {
            Write-LogMessage "DEBUG: $($result.UserPrincipalName)" -Level Warning
            Write-LogMessage "  Display Name: $($result.DisplayName) | Type: $($result.UserType) | Enabled: $($result.AccountEnabled)" -Level Information
            Write-LogMessage "  Status: $status | Category: $category | Last sign-in: $lastSignInText | Days: $days" -Level Information
            Write-LogMessage "  Interactive: $($result.LastInteractiveSignIn) | Non-interactive: $($result.LastNonInteractiveSignIn) | Successful: $($result.LastSuccessfulSignIn)" -Level Information
            Write-LogMessage "  Licenses: $($license.Text) | Group-assigned: $($license.GroupAssigned) | Errors: $($license.Errors)" -Level Information
        }
    }

    return [pscustomobject]@{ Users = $results; Summary = [pscustomobject]$summary }
}

function ConvertTo-HtmlReport {
    <#
    .SYNOPSIS
        Returns the HTML dashboard as a string. Every value from Graph is HTML-encoded.
    #>
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Users,
        [Parameter(Mandatory = $true)][object]$Summary
    )

    $nl = [Environment]::NewLine
    $sb = [System.Text.StringBuilder]::new()
    $reportDate = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $tenantText = "$($script:Tenant.Name) ($($script:Tenant.DefaultDomain), $($script:Tenant.Id))"
    $cutoffText = (Get-Date).AddDays(-$InactiveDays).ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)

    [void]$sb.Append(@"
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Microsoft 365 Inactive Users Report</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; background: #f5f5f5; padding: 20px; }
        .container { max-width: 1400px; margin: 0 auto; background: white; border-radius: 10px; box-shadow: 0 4px 6px rgba(0,0,0,0.1); overflow: hidden; }
        .header { background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: white; padding: 30px; text-align: center; }
        .header h1 { font-size: 2.2em; margin-bottom: 10px; }
        .header p { opacity: 0.9; font-size: 1.05em; }
        .notice { margin: 20px 30px 0 30px; padding: 15px 20px; border-radius: 6px; }
        .notice.warning { background: #fff3cd; color: #856404; }
        .notice.ok { background: #d4edda; color: #155724; }
        .notice ul { margin: 8px 0 0 20px; }
        .stats-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 16px; padding: 30px; background: #f8f9fa; }
        .stat-card { background: white; padding: 18px; border-radius: 8px; text-align: center; border-left: 4px solid #667eea; }
        .stat-card.warning { border-left-color: #ffc107; }
        .stat-card.danger { border-left-color: #dc3545; }
        .stat-card.success { border-left-color: #28a745; }
        .stat-card.muted { border-left-color: #6c757d; }
        .stat-card h3 { font-size: 2em; margin-bottom: 5px; }
        .stat-card p { color: #666; font-weight: 500; }
        .content { padding: 30px; }
        .content h2 { margin: 20px 0 10px 0; }
        .search-box { width: 100%; padding: 12px; border: 1px solid #ddd; border-radius: 6px; margin-bottom: 20px; font-size: 16px; }
        table { width: 100%; border-collapse: collapse; margin-bottom: 30px; font-size: 0.9em; }
        th, td { padding: 10px; text-align: left; border-bottom: 1px solid #eee; }
        th { background: #f8f9fa; font-weight: 600; color: #495057; position: sticky; top: 0; }
        tr:hover { background: #f8f9fa; }
        .status-active { color: #28a745; font-weight: 600; }
        .status-inactive { color: #dc3545; font-weight: 600; }
        .status-never { color: #d39e00; font-weight: 600; }
        .status-unknown { color: #6c757d; font-weight: 600; }
        .license-yes { color: #28a745; }
        .license-no { color: #dc3545; }
        .footer { text-align: center; padding: 20px; background: #f8f9fa; color: #666; }
        .footer a { color: #667eea; text-decoration: none; }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>🔍 Microsoft 365 Inactive Users Report</h1>
            <p>Tenant: $(ConvertTo-HtmlEncoded $tenantText)</p>
            <p>Connected as: $(ConvertTo-HtmlEncoded $script:ConnectedAs)</p>
            <p>Generated on $(ConvertTo-HtmlEncoded $reportDate) &middot; Inactive threshold: $InactiveDays days (no sign-in since $cutoffText)</p>
        </div>

"@)

    if ($script:DataQualityIssues.Count -gt 0) {
        [void]$sb.Append('        <div class="notice warning"><strong>Incomplete data (degraded).</strong> Some information could not be read:<ul>' + $nl)
        foreach ($issue in $script:DataQualityIssues) {
            [void]$sb.Append('            <li>' + (ConvertTo-HtmlEncoded $issue) + '</li>' + $nl)
        }
        [void]$sb.Append('        </ul></div>' + $nl)
    }
    else {
        [void]$sb.Append('        <div class="notice ok">All data was read. Activity uses the most recent interactive, non-interactive or successful sign-in.</div>' + $nl)
    }

    $cards = @(
        @{ Value = $Summary.ActiveUsers; Label = 'Active Users'; Class = 'success' },
        @{ Value = $Summary.InactiveUsers; Label = 'Inactive Users (enabled)'; Class = 'danger' },
        @{ Value = $Summary.NeverLoggedOn; Label = 'Never Logged In (enabled)'; Class = 'warning' },
        @{ Value = $Summary.UnknownActivity; Label = 'Sign-in Data Unavailable'; Class = 'muted' },
        @{ Value = $Summary.DisabledUsers; Label = 'Disabled Accounts'; Class = 'muted' },
        @{ Value = $Summary.LicensedInactiveUsers; Label = 'Licensed &amp; Inactive/Never'; Class = 'danger' },
        @{ Value = $Summary.UnlicensedUsers; Label = 'Unlicensed Users'; Class = 'warning' },
        @{ Value = $Summary.GuestUsers; Label = 'External/Guest Users'; Class = '' },
        @{ Value = $Summary.TotalUsers; Label = 'Total Users'; Class = '' }
    )
    [void]$sb.Append('        <div class="stats-grid">' + $nl)
    foreach ($card in $cards) {
        [void]$sb.Append('            <div class="stat-card ' + $card.Class + '"><h3>' + [int]$card.Value + '</h3><p>' + $card.Label + '</p></div>' + $nl)
    }
    [void]$sb.Append('        </div>' + $nl + $nl + '        <div class="content">' + $nl)
    [void]$sb.Append('            <input type="text" id="searchBox" class="search-box" placeholder="🔍 Search users..." onkeyup="filterTable()">' + $nl)

    if ($Users.Count -eq 0) {
        [void]$sb.Append(@"
            <div style="padding: 20px; background: #fff3cd; border-radius: 6px; color: #856404;">
                <strong>No user records were found.</strong> The script completed, but no matching users were returned from Microsoft Graph.
            </div>

"@)
    }
    else {
        $categories = @(
            @{ Name = 'Inactive Users (enabled)'; Id = 'Inactive'; Icon = '⚠️'; Users = @($Users | Where-Object { $_.ReviewCategory -eq 'Inactive' }) },
            @{ Name = 'Never Logged In Users (enabled)'; Id = 'NeverLoggedIn'; Icon = '🚫'; Users = @($Users | Where-Object { $_.ReviewCategory -eq 'Never Logged On' }) },
            @{ Name = 'Sign-in Data Unavailable (enabled)'; Id = 'Unknown'; Icon = '❔'; Users = @($Users | Where-Object { $_.ReviewCategory -eq 'Sign-in data unavailable' }) },
            @{ Name = 'Disabled Accounts'; Id = 'Disabled'; Icon = '⛔'; Users = @($Users | Where-Object { $_.ReviewCategory -eq 'Disabled' }) },
            @{ Name = 'Active Users'; Id = 'Active'; Icon = '✅'; Users = @($Users | Where-Object { $_.ReviewCategory -eq 'Active' }) },
            @{ Name = 'Unlicensed Users'; Id = 'Unlicensed'; Icon = '💳'; Users = @($Users | Where-Object { $_.IsUnlicensed }) },
            @{ Name = 'External/Guest Users'; Id = 'Guests'; Icon = '🌐'; Users = @($Users | Where-Object { $_.UserType -eq 'Guest' }) }
        )

        foreach ($category in $categories) {
            if ($category.Users.Count -eq 0) { continue }
            [void]$sb.Append(@"
            <h2>$($category.Icon) $($category.Name) ($($category.Users.Count))</h2>
            <table id="usersTable$($category.Id)">
                <thead>
                    <tr>
                        <th>Display Name</th>
                        <th>User Principal Name</th>
                        <th>Status</th>
                        <th>Last Sign In</th>
                        <th>Days Since Last Sign In</th>
                        <th>Last Interactive</th>
                        <th>Last Non-interactive</th>
                        <th>Licensed</th>
                        <th>Licenses</th>
                        <th>User Type</th>
                        <th>Account Enabled</th>
                        <th>Created Date</th>
                    </tr>
                </thead>
                <tbody>

"@)
            foreach ($user in $category.Users) {
                $statusClass = switch ($user.ActivityStatus) {
                    'Active' { 'status-active' }
                    'Inactive' { 'status-inactive' }
                    'Never Logged On' { 'status-never' }
                    default { 'status-unknown' }
                }
                $licensedClass = if ($user.IsUnlicensed) { 'license-no' } else { 'license-yes' }
                $licensedText = if ($user.IsUnlicensed) { '❌ No' } else { '✅ Yes' }
                $enabledText = if ($user.AccountEnabled) { '✅ Yes' } else { '❌ No' }
                $daysDisplay = if ($null -ne $user.DaysSinceLastSignIn) { [string]$user.DaysSinceLastSignIn } else { 'N/A' }
                $licenseText = $user.Licenses
                if ($user.LicenseAssignmentErrors) { $licenseText = "$licenseText (errors: $($user.LicenseAssignmentErrors))" }
                [void]$sb.Append(@"
                    <tr>
                        <td>$(ConvertTo-HtmlEncoded $user.DisplayName)</td>
                        <td>$(ConvertTo-HtmlEncoded $user.UserPrincipalName)</td>
                        <td class="$statusClass">$(ConvertTo-HtmlEncoded $user.ActivityStatus)</td>
                        <td>$(ConvertTo-HtmlEncoded $user.LastSignIn)</td>
                        <td>$(ConvertTo-HtmlEncoded $daysDisplay)</td>
                        <td>$(ConvertTo-HtmlEncoded $user.LastInteractiveSignIn)</td>
                        <td>$(ConvertTo-HtmlEncoded $user.LastNonInteractiveSignIn)</td>
                        <td class="$licensedClass">$licensedText</td>
                        <td>$(ConvertTo-HtmlEncoded $licenseText)</td>
                        <td>$(ConvertTo-HtmlEncoded $user.UserType)</td>
                        <td>$enabledText</td>
                        <td>$(ConvertTo-HtmlEncoded $user.CreatedDate)</td>
                    </tr>

"@)
            }
            [void]$sb.Append('                </tbody>' + $nl + '            </table>' + $nl)
        }
    }

    [void]$sb.Append(@"
        </div>

        <div class="footer">
            <p>Generated by CIAOPS Inactive Users Check Script v$($script:ScriptVersion) &middot; <a href="$($script:WikiUrl)">Documentation</a></p>
        </div>
    </div>

    <script>
        function filterTable() {
            var filter = document.getElementById("searchBox").value.toUpperCase();
            var tables = document.getElementsByTagName("table");
            for (var t = 0; t < tables.length; t++) {
                var tr = tables[t].getElementsByTagName("tr");
                for (var i = 1; i < tr.length; i++) {
                    tr[i].style.display = "none";
                    var td = tr[i].getElementsByTagName("td");
                    for (var j = 0; j < td.length; j++) {
                        var txtValue = td[j].textContent || td[j].innerText;
                        if (txtValue.toUpperCase().indexOf(filter) > -1) { tr[i].style.display = ""; break; }
                    }
                }
            }
        }
    </script>
</body>
</html>
"@)
    return $sb.ToString()
}

function Export-Report {
    <#
    .SYNOPSIS
        Writes the CSV, HTML and JSON outputs. Returns the HTML path (or $null when no HTML was written).
    #>
    param([Parameter(Mandatory = $true)][object]$Plan)

    if (-not (Test-Path -LiteralPath $Plan.Folder -PathType Container)) {
        New-Item -ItemType Directory -Path $Plan.Folder -Force | Out-Null
    }
    $script:OutputsWritten = $true
    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    $users = @($script:UserResults.ToArray())

    if ($script:ExportCsvEnabled) {
        Write-LogMessage "📄 Exporting results to CSV: $($Plan.CsvPath)" -Level Information
        if ($users.Count -gt 0) {
            $users | Export-Csv -LiteralPath $Plan.CsvPath -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
        }
        else {
            $header = '"DisplayName","UserPrincipalName","UserType","AccountEnabled","ActivityStatus","LastSignIn","DaysSinceLastSignIn","IsUnlicensed","Licenses","CreatedDate","AccountState","ReviewCategory","LastInteractiveSignIn","LastNonInteractiveSignIn","LastSuccessfulSignIn","LicenseCount","LicenseSkus","GroupAssignedLicenseCount","LicenseAssignmentErrors","UserId"'
            [System.IO.File]::WriteAllText($Plan.CsvPath, $header + [Environment]::NewLine, $utf8Bom)
        }
        Write-LogMessage "✅ CSV export completed: $($Plan.CsvPath)" -Level Success
    }

    if ($ExportJson) {
        Write-LogMessage "🧾 Exporting results to JSON: $($Plan.JsonPath)" -Level Information
        $document = [ordered]@{
            Metadata    = [ordered]@{
                Script              = 'm365-inactiveusers-get.ps1'
                ScriptVersion       = $script:ScriptVersion
                GeneratedUtc        = (Get-Date).ToUniversalTime().ToString('o')
                TimeZone            = [System.TimeZoneInfo]::Local.Id
                TenantName          = $script:Tenant.Name
                TenantId            = $script:Tenant.Id
                TenantDomain        = $script:Tenant.DefaultDomain
                ConnectedAs         = $script:ConnectedAs
                InactiveDays        = $InactiveDays
                IncludeGuests       = $script:IncludeGuestsEnabled
                SignInDataAvailable = $script:SignInDataAvailable
                Documentation       = $script:WikiUrl
            }
            DataQuality = [ordered]@{
                Complete = ($script:DataQualityIssues.Count -eq 0)
                Issues   = @($script:DataQualityIssues.ToArray())
            }
            Summary     = $script:Summary
            Users       = $users
        }
        [System.IO.File]::WriteAllText($Plan.JsonPath, ($document | ConvertTo-Json -Depth 6), $utf8Bom)
        Write-LogMessage "✅ JSON export completed: $($Plan.JsonPath)" -Level Success
    }

    if ($script:GenerateHtmlReportEnabled) {
        Write-LogMessage "📊 Generating HTML report: $($Plan.HtmlPath)" -Level Information
        $html = ConvertTo-HtmlReport -Users $users -Summary $script:Summary
        [System.IO.File]::WriteAllText($Plan.HtmlPath, $html, $utf8Bom)
        Write-LogMessage "✅ HTML report generated: $($Plan.HtmlPath)" -Level Success
        return $Plan.HtmlPath
    }
    return $null
}

function Test-CanOpenBrowser {
    <#
    .SYNOPSIS
        Returns $true when a browser can be opened (interactive session with a desktop).
    #>
    if (-not [Environment]::UserInteractive) { return $false }
    if ($IsLinux -and -not ($env:DISPLAY -or $env:WAYLAND_DISPLAY)) { return $false }
    return $true
}

function Initialize-GraphConnection {
    <#
    .SYNOPSIS
        Reuses a suitable Microsoft Graph session or signs in. Returns $true when a session is ready.
    #>
    $context = Get-MgContext -ErrorAction SilentlyContinue
    $contextScopes = if ($context) { @($context.Scopes) } else { @() }
    $contextIsUsable = [bool]$context -and (Test-RequiredGraphScope -Scopes $contextScopes)
    if ($contextIsUsable -and $TenantId -and $context.TenantId) {
        $expectedGuid = [guid]::Empty
        if ([guid]::TryParse($TenantId.Trim(), [ref]$expectedGuid) -and ([string]$context.TenantId) -ne $expectedGuid.ToString()) {
            $contextIsUsable = $false
        }
    }
    $isCertificateAuth = $script:ParameterSetName -like 'Certificate*'

    if ($SkipConnection) {
        if (-not $context) {
            Write-LogMessage 'No Microsoft Graph session found. Run Connect-MgGraph first or omit -SkipConnection.' -Level Error
            return $false
        }
        Write-LogMessage '✅ Using the existing Microsoft Graph session (-SkipConnection)' -Level Success
        if (-not (Test-RequiredGraphScope -Scopes $contextScopes)) {
            Write-LogMessage '⚠️ The session does not list User.Read.All/Directory.Read.All and AuditLog.Read.All; some data may not be readable.' -Level Warning
        }
        return $true
    }

    if ($contextIsUsable -and -not $isCertificateAuth -and -not $UseDeviceCode) {
        Write-LogMessage '✅ Reusing the existing Microsoft Graph session (it has the required permissions)' -Level Success
        return $true
    }

    if ($context) {
        Write-LogMessage 'The existing Microsoft Graph session is not reused (missing permissions, different tenant or another sign-in method was requested).' -Level Information
    }

    if ($isCertificateAuth) {
        if ([string]::IsNullOrWhiteSpace($TenantId)) {
            Write-LogMessage 'Certificate sign-in needs -TenantId (tenant ID or verified domain).' -Level Error
            return $false
        }
        try {
            if ($script:ParameterSetName -eq 'CertificateThumbprint') {
                Connect-MgGraph -ClientId $ClientId -TenantId $TenantId.Trim() -CertificateThumbprint $CertificateThumbprint -NoWelcome -ErrorAction Stop | Out-Null
            }
            else {
                $pfxPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($CertificateFilePath)
                if (-not (Test-Path -LiteralPath $pfxPath -PathType Leaf)) {
                    throw "Certificate file not found: $pfxPath"
                }
                $certificate = if ($CertificatePassword) {
                    New-Object System.Security.Cryptography.X509Certificates.X509Certificate2 -ArgumentList $pfxPath, $CertificatePassword
                }
                else {
                    New-Object System.Security.Cryptography.X509Certificates.X509Certificate2 -ArgumentList $pfxPath
                }
                Connect-MgGraph -ClientId $ClientId -TenantId $TenantId.Trim() -Certificate $certificate -NoWelcome -ErrorAction Stop | Out-Null
            }
            $script:ConnectedByScript = $true
            Write-LogMessage '✅ Connected to Microsoft Graph with app-only certificate authentication' -Level Success
            return $true
        }
        catch {
            Write-LogMessage "Certificate sign-in failed: $($_.Exception.Message)" -Level Error
            return $false
        }
    }

    $connectParams = @{ Scopes = $script:DelegatedScopes; NoWelcome = $true; ErrorAction = 'Stop' }
    if ($TenantId) { $connectParams['TenantId'] = $TenantId.Trim() }
    try {
        if ($UseDeviceCode) {
            Write-LogMessage 'Starting device code sign-in. Open https://microsoft.com/devicelogin and enter the code shown below.' -Level Information
            Connect-MgGraph @connectParams -UseDeviceAuthentication | Out-Default
            $script:ConnectedByScript = $true
        }
        else {
            try {
                Write-LogMessage 'Connecting to Microsoft Graph...' -Level Information
                Connect-MgGraph @connectParams | Out-Null
                $script:ConnectedByScript = $true
            }
            catch {
                # Fall back to device code when the local HTTP listener used by browser sign-in fails.
                $isHttpListenerIssue = $false
                $currentException = $_.Exception
                while ($currentException) {
                    if ($currentException.GetType().FullName -eq 'System.Net.HttpListenerException' -or
                        $currentException.Message -match 'HttpListener|localhost.*listen|unable to listen|127\.0\.0\.1.*listen') {
                        $isHttpListenerIssue = $true
                        break
                    }
                    $currentException = $currentException.InnerException
                }
                if (-not $isHttpListenerIssue) { throw }
                Write-LogMessage 'Interactive browser sign-in failed (localhost binding issue). Switching to device code: open https://microsoft.com/devicelogin and enter the code shown below.' -Level Warning
                Connect-MgGraph @connectParams -UseDeviceAuthentication | Out-Default
                $script:ConnectedByScript = $true
            }
        }
        Write-LogMessage '✅ Successfully connected to Microsoft Graph' -Level Success
        return $true
    }
    catch {
        Write-LogMessage "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -Level Error
        return $false
    }
}

function Invoke-InactiveUserCheck {
    <#
    .SYNOPSIS
        Main workflow. Sets $script:ExitCode and never writes files before the tenant is verified.
    #>
    Write-LogMessage "=== CIAOPS Inactive Users Check v$($script:ScriptVersion) - Started ===" -Level Information
    Write-LogMessage 'Configuration:' -Level Information
    Write-LogMessage "  • Inactive Days Threshold: $InactiveDays days" -Level Information
    Write-LogMessage "  • Include Guests: $($script:IncludeGuestsEnabled)" -Level Information
    Write-LogMessage "  • Generate HTML Report: $($script:GenerateHtmlReportEnabled)" -Level Information
    Write-LogMessage "  • Export CSV: $($script:ExportCsvEnabled) | Export JSON: $([bool]$ExportJson)" -Level Information
    Write-LogMessage "  • Auto-open Report in Browser: $($script:OpenReportInBrowserEnabled)" -Level Information

    $script:OutputPlan = Resolve-OutputPlan -Path $OutputPath -Stamp $script:RunStamp
    Write-LogMessage "  • Output folder: $($script:OutputPlan.Folder)" -Level Information

    if (-not (Get-Module -ListAvailable -Name 'Microsoft.Graph.Authentication')) {
        if ($SkipModuleInstall) {
            Write-LogMessage 'Microsoft.Graph.Authentication is not installed and -SkipModuleInstall was specified. Run: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser' -Level Error
            $script:ExitCode = 1
            return
        }
        try {
            Write-LogMessage 'Installing Microsoft.Graph.Authentication for the current user...' -Level Information
            Install-Module -Name 'Microsoft.Graph.Authentication' -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        }
        catch {
            Write-LogMessage "Could not install Microsoft.Graph.Authentication: $($_.Exception.Message)" -Level Error
            $script:ExitCode = 1
            return
        }
    }

    if (-not (Initialize-GraphConnection)) {
        $script:ExitCode = 1
        return
    }

    $context = Get-MgContext -ErrorAction SilentlyContinue
    $script:ConnectedAs = if ($context -and $context.Account) { [string]$context.Account } elseif ($context -and $context.ClientId) { "app $($context.ClientId) (app-only)" } else { 'Unknown' }
    Write-LogMessage "Connected as: $($script:ConnectedAs)" -Level Information

    # Tenant details and verification (before any user data is read or any file is written)
    $tenantRead = $false
    try {
        $organizations = Invoke-GraphGetAll -Uri ($script:GraphBaseUri + '/v1.0/organization?$select=id,displayName,verifiedDomains')
        if ($organizations.Count -eq 0) { throw 'The organization endpoint returned no tenant.' }
        $org = $organizations[0]
        $domains = @($org.verifiedDomains | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_.name } | Where-Object { $_ })
        $defaultDomain = @($org.verifiedDomains | Where-Object { $null -ne $_ -and $_.isDefault -eq $true } | ForEach-Object { [string]$_.name }) | Select-Object -First 1
        if (-not $defaultDomain) { $defaultDomain = $domains | Select-Object -First 1 }
        $script:Tenant = [pscustomobject]@{
            Name            = if ($org.displayName) { [string]$org.displayName } else { 'Unknown' }
            Id              = if ($org.id) { [string]$org.id } else { 'Unknown' }
            DefaultDomain   = if ($defaultDomain) { [string]$defaultDomain } else { 'Unknown' }
            VerifiedDomains = $domains
        }
        $tenantRead = $true
        Write-LogMessage "Tenant: $($script:Tenant.Name) ($($script:Tenant.DefaultDomain), $($script:Tenant.Id))" -Level Success
    }
    catch {
        $message = Get-GraphFailureMessage -ErrorRecord $_ -Permission 'Directory.Read.All (or Organization.Read.All)'
        if ($TenantId) {
            Write-LogMessage "Tenant details could not be read: $message" -Level Error
        }
        else {
            Add-DataQualityIssue "Tenant details could not be read: $message"
        }
    }

    if ($TenantId) {
        if (-not $tenantRead) {
            Write-LogMessage "Cannot verify -TenantId '$TenantId' because the signed-in tenant could not be read. No report was written." -Level Error
            $script:ExitCode = 1
            return
        }
        if (-not (Test-ExpectedTenant -Expected $TenantId -ActualTenantId $script:Tenant.Id -VerifiedDomains $script:Tenant.VerifiedDomains)) {
            Write-LogMessage "Tenant mismatch: -TenantId '$TenantId' does not match the signed-in tenant '$($script:Tenant.Name)' ($($script:Tenant.Id)). No report was written." -Level Error
            $script:ExitCode = 1
            return
        }
        Write-LogMessage "✅ Tenant verified against -TenantId '$TenantId'" -Level Success
    }

    # Licence SKU names (optional)
    $skuNames = @{}
    try {
        foreach ($sku in (Invoke-GraphGetAll -Uri ($script:GraphBaseUri + '/v1.0/subscribedSkus?$select=skuId,skuPartNumber'))) {
            if ($sku.skuId -and $sku.skuPartNumber) { $skuNames[([string]$sku.skuId).ToLowerInvariant()] = [string]$sku.skuPartNumber }
        }
    }
    catch {
        Write-LogMessage "⚠️ Licence SKU names could not be read ($(Get-GraphFailureMessage -ErrorRecord $_ -Permission 'Directory.Read.All (or Organization.Read.All)')); SKU IDs are shown instead." -Level Warning
    }

    # Users and sign-in activity
    $cutoffUtc = (Get-Date).ToUniversalTime().AddDays(-$InactiveDays)
    Write-LogMessage "🔍 Starting user analysis (inactive = no sign-in since $((Get-Date).AddDays(-$InactiveDays).ToString('yyyy-MM-dd')))" -Level Information
    Write-LogMessage 'Fetching users from Microsoft Graph...' -Level Information
    $baseSelect = 'id,userPrincipalName,displayName,userType,accountEnabled,createdDateTime,assignedLicenses,licenseAssignmentStates'
    $users = $null
    try {
        $users = Invoke-GraphGetAll -Uri ($script:GraphBaseUri + '/v1.0/users?$select=' + $baseSelect + ',signInActivity&$top=999')
        $script:SignInDataAvailable = $true
    }
    catch {
        $statusCode = Get-GraphErrorStatusCode -ErrorRecord $_
        if ($statusCode -ne 400 -and $statusCode -ne 401 -and $statusCode -ne 403) {
            Write-LogMessage "Users could not be read: $(Get-GraphFailureMessage -ErrorRecord $_ -Permission 'User.Read.All and AuditLog.Read.All')" -Level Error
            $script:ExitCode = 1
            return
        }
        $errorText = "$($_.Exception.Message) $($_.ErrorDetails)"
        $reason = if ($errorText -match 'NonPremium|premium|B2C') { 'the tenant does not have a Microsoft Entra ID P1/P2 licence' } else { 'the session is missing AuditLog.Read.All (and, for delegated sign-in, a role such as Reports Reader or Global Reader) or the tenant has no Microsoft Entra ID P1/P2 licence' }
        Add-DataQualityIssue "Sign-in activity could not be read (HTTP $statusCode): $reason. Activity is reported as Unknown instead of Active/Inactive/Never Logged On."
        try {
            $users = Invoke-GraphGetAll -Uri ($script:GraphBaseUri + '/v1.0/users?$select=' + $baseSelect + '&$top=999')
        }
        catch {
            Write-LogMessage "Users could not be read: $(Get-GraphFailureMessage -ErrorRecord $_ -Permission 'User.Read.All (or Directory.Read.All)')" -Level Error
            $script:ExitCode = 1
            return
        }
    }

    $userArray = @($users.ToArray())
    if ($script:SignInDataAvailable -and $userArray.Count -gt 0) {
        $withActivity = @($userArray | Where-Object { $null -ne $_.signInActivity }).Count
        if ($withActivity -eq 0) {
            $script:SignInDataAvailable = $false
            Add-DataQualityIssue 'Microsoft Graph returned no signInActivity for any user (check the Microsoft Entra ID P1/P2 licence and AuditLog.Read.All). Activity is reported as Unknown.'
        }
    }

    Write-LogMessage "Processing $($userArray.Count) users..." -Level Information
    $report = Get-InactiveUserReport -Users $userArray -CutoffUtc $cutoffUtc -SignInDataAvailable $script:SignInDataAvailable -SkuNames $skuNames
    foreach ($item in $report.Users) { $script:UserResults.Add($item) }
    $script:Summary = $report.Summary
    $s = $script:Summary

    Write-LogMessage '✅ User analysis completed' -Level Success
    Write-LogMessage '📊 SUMMARY STATISTICS:' -Level Success
    Write-LogMessage "  • Total Users Processed: $($s.TotalUsers)" -Level Information
    Write-LogMessage "  • Active Users: $($s.ActiveUsers)" -Level Success
    Write-LogMessage "  • Inactive Users (enabled): $($s.InactiveUsers)" -Level Warning
    Write-LogMessage "  • Never Logged On (enabled): $($s.NeverLoggedOn)" -Level Warning
    Write-LogMessage "  • Sign-in Data Unavailable (enabled): $($s.UnknownActivity)" -Level Warning
    Write-LogMessage "  • Disabled Accounts: $($s.DisabledUsers)" -Level Information
    Write-LogMessage "  • Licensed and Inactive/Never Logged On: $($s.LicensedInactiveUsers)" -Level Warning
    Write-LogMessage "  • Unlicensed Users: $($s.UnlicensedUsers)" -Level Warning
    Write-LogMessage "  • Users with Licence Assignment Errors: $($s.LicenseAssignmentErrors)" -Level Information
    Write-LogMessage "  • External/Guest Users: $($s.GuestUsers)" -Level Information
    if ($s.GuestsExcluded -gt 0) { Write-LogMessage "  • Guest Users Excluded: $($s.GuestsExcluded)" -Level Information }

    try {
        $htmlReportPath = Export-Report -Plan $script:OutputPlan
    }
    catch {
        Write-LogMessage "Error during export: $($_.Exception.Message)" -Level Error
        $script:ExitCode = 1
        return
    }

    if ($htmlReportPath -and (Test-Path -LiteralPath $htmlReportPath)) {
        if ($script:OpenReportInBrowserEnabled -and (Test-CanOpenBrowser)) {
            Write-LogMessage '🌐 Opening HTML report in default browser...' -Level Information
            try {
                Start-Process -FilePath $htmlReportPath -ErrorAction Stop
            }
            catch {
                Write-LogMessage "⚠️ Could not open HTML report automatically: $($_.Exception.Message)" -Level Warning
            }
        }
        elseif ($script:OpenReportInBrowserEnabled) {
            Write-LogMessage 'No interactive desktop detected; the HTML report was not opened.' -Level Information
        }
        Write-LogMessage "📁 HTML report saved to: $htmlReportPath" -Level Information
    }

    if ($script:DataQualityIssues.Count -gt 0) {
        Write-LogMessage "=== CIAOPS Inactive Users Check - Completed with incomplete data ($($script:DataQualityIssues.Count) issue(s)) ===" -Level Warning
        if ($FailOnDegraded) { $script:ExitCode = 2 }
    }
    else {
        Write-LogMessage '=== CIAOPS Inactive Users Check - Completed ===' -Level Success
    }
}

# Main execution
try {
    Invoke-InactiveUserCheck
}
catch {
    Write-LogMessage "Script execution failed: $($_.Exception.Message)" -Level Error
    $script:ExitCode = 1
}
finally {
    Disconnect-GraphIfOwned
    if ($script:OutputsWritten -and $script:OutputPlan) {
        try {
            [System.IO.File]::WriteAllLines($script:OutputPlan.LogPath, $script:LogLines.ToArray(), (New-Object System.Text.UTF8Encoding($true)))
        }
        catch {
            Write-Verbose "Could not write the log file: $($_.Exception.Message)"
        }
    }
}

if ($PassThru -and $script:ExitCode -ne 1) {
    Write-Output $script:UserResults.ToArray()
}
exit $script:ExitCode
