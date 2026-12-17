#Requires -Modules ExchangeOnlineManagement

<#
.SYNOPSIS
    Extracts Exchange Online configuration, security and compliance settings to JSON files.

.DESCRIPTION
    Connects to Exchange Online (or reuses an existing session), verifies that the session
    belongs to the tenant named by -TenantDomain, collects configuration, security and
    compliance data, and writes it to JSON files for analysis or archiving.

    Every run writes a full summary and an AI-optimised compact summary. -Compact adds an
    ultra-compact single-page summary.

    Tenant safety: before anything is collected, the script reads Get-AcceptedDomain from the
    connected session. When -TenantDomain (a domain or the tenant ID) is not one of that
    tenant's accepted domains, the script stops with exit code 1 and writes nothing. This also
    applies to -SkipConnection and to sessions opened before the script ran.

    Sign-in options (pick one; with none of them the sign-in is interactive):
      -Credential                      : delegated, non-interactive credential.
      -Device                          : device code sign-in (headless Linux, SSH, containers).
      -AppId with -CertificateThumbprint, or -AppId with -CertificateFilePath
                                       : app-only certificate auth. -TenantDomain is passed as
                                         -Organization and should be the tenant's
                                         .onmicrosoft.com domain.
      -SkipConnection                  : reuse an existing session (any sign-in type) and never
                                         connect.

    Data quality: each category gets a status in CategoryStatus: Succeeded, Degraded (collected,
    but some per-item lookups such as one mailbox's permissions or one group's members failed),
    Failed, or Skipped (the cmdlet is not available in this session, for example Defender for
    Office 365 cmdlets on a tenant without that licence). DataQuality summarises the run. Treat a
    Degraded, Failed or Skipped category as unknown or incomplete, never as "none configured".

    Large collections use -ResultSize Unlimited, so groups, members, role groups, mailboxes and
    permissions are not silently cut off at 1,000 items.

.PARAMETER TenantDomain
    The tenant to export, as one of its accepted domains (for example contoso.onmicrosoft.com)
    or its tenant ID. The connected session must belong to this tenant or the script stops.
    For app-only certificate auth use the .onmicrosoft.com domain.

.PARAMETER OutputFolder
    Folder for the exported files. Alias: -OutputPath. A leading ~ is expanded to the home folder
    and relative paths resolve against the current location. The folder is created if it does
    not exist. Defaults to the parent of the script folder.

.PARAMETER Compact
    Also write an ultra-compact single-page summary (exo_summary_*_ultra-compact.json).

.PARAMETER MaxRetries
    Maximum attempts for each data collection command, including per-item lookups (1-10,
    default 3). Only transient errors (throttling, timeouts, service busy) are retried.

.PARAMETER SkipConnection
    Never connect: reuse the Exchange Online session that is already open in this PowerShell
    process. The script stops with exit code 1 when there is no session or when it belongs to
    another tenant.

.PARAMETER Credential
    PSCredential for delegated, non-interactive sign-in. Cannot be combined with -Device or
    certificate parameters.

.PARAMETER ConnectionRetries
    Number of connection attempts (1-10, default 3).

.PARAMETER JsonDepth
    JSON serialisation depth (4-200, default 64). A truncation warning is recorded if an object
    is deeper than this.

.PARAMETER Device
    Sign in with a device code (Connect-ExchangeOnline -Device). Useful on Linux, over SSH or
    in containers where no browser is available.

.PARAMETER AppId
    Application (client) ID for app-only certificate auth. Requires -CertificateThumbprint or
    -CertificateFilePath. The app needs the Exchange.ManageAsApp permission and an Exchange
    role (View-Only Organization Management, or Global Reader, is enough to read everything).

.PARAMETER CertificateThumbprint
    Thumbprint of a certificate in the current user's certificate store, for app-only auth
    (Windows). Requires -AppId.

.PARAMETER CertificateFilePath
    Path to a .pfx file for app-only auth (Windows, Linux, macOS). Requires -AppId. Use
    -CertificatePassword when the file is password protected.

.PARAMETER CertificatePassword
    SecureString password for -CertificateFilePath.

.PARAMETER FailOnDegraded
    Exit with code 2 when no critical category failed but a category was Degraded, or a
    non-critical category Failed. Skipped (not licensed or unavailable) categories do not
    count. Off by default (exit code 0).

.EXAMPLE
    .\exo-extract.ps1 -TenantDomain contoso.onmicrosoft.com

    Connects interactively and writes the full and compact summaries to the parent of the
    script folder.

.EXAMPLE
    .\exo-extract.ps1 -TenantDomain contoso.onmicrosoft.com -Device -OutputFolder ~/exo-export -Compact

    Signs in with a device code and writes all three files to ~/exo-export.

.EXAMPLE
    .\exo-extract.ps1 -TenantDomain contoso.onmicrosoft.com -AppId 11111111-2222-3333-4444-555555555555 -CertificateFilePath ./exo-app.pfx -CertificatePassword (Read-Host -AsSecureString) -FailOnDegraded

    App-only certificate auth. Exits with 2 when any category is degraded.

.EXAMPLE
    Connect-ExchangeOnline -Organization contoso.onmicrosoft.com -AppId $appId -CertificateThumbprint $thumb
    .\exo-extract.ps1 -TenantDomain contoso.onmicrosoft.com -SkipConnection

    Reuses an existing session. The script checks that the session belongs to contoso first.

.EXAMPLE
    $cred = Get-Credential
    .\exo-extract.ps1 -TenantDomain contoso.onmicrosoft.com -Credential $cred

    Delegated, non-interactive sign-in with a credential.

.INPUTS
    None.

.OUTPUTS
    Files written to -OutputFolder:
      exo_summary_<tenant>_<timestamp>.json                : full configuration (all data), with
                                                             CategoryStatus, DataQuality and
                                                             TenantVerification.
      exo_summary_<tenant>_<timestamp>_compact.json        : AI-optimised compact summary.
      exo_summary_<tenant>_<timestamp>_ultra-compact.json  : single-page summary (-Compact).

.NOTES
    Exit codes:
      0  All critical categories collected (Degraded or non-critical failures still exit 0
         unless -FailOnDegraded is used).
      1  Fatal: invalid parameters, no connection, tenant mismatch, a critical category Failed,
         or the full summary could not be written.
      2  -FailOnDegraded and a category was Degraded or a non-critical category Failed.

    Compatible with Windows PowerShell 5.1 and PowerShell 7+ on Windows, Linux and macOS.
    Requires the ExchangeOnlineManagement module (3.x). All collection cmdlets are read-only.

.LINK
    https://github.com/directorcia/Office365/wiki/Extract-Exchange-Online-information
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string]$TenantDomain,
    [Alias('OutputPath')]
    [string]$OutputFolder,
    [switch]$Compact,
    [ValidateRange(1, 10)]
    [int]$MaxRetries = 3,
    [switch]$SkipConnection,
    [PSCredential]$Credential,
    [ValidateRange(1, 10)]
    [int]$ConnectionRetries = 3,
    [ValidateRange(4, 200)]
    [int]$JsonDepth = 64,
    [switch]$Device,
    [string]$AppId,
    [string]$CertificateThumbprint,
    [string]$CertificateFilePath,
    [securestring]$CertificatePassword,
    [switch]$FailOnDegraded
)

#region Script Defaults & State
$script:ScriptVersion = '1.3'
$script:ErrorCount = 0
$script:WarningCount = 0
$script:ErrorList = [System.Collections.Generic.List[string]]::new()
$script:WarningList = [System.Collections.Generic.List[string]]::new()
$script:CategoryTimings = [ordered]@{}
$script:ExportMetadata = @{}
$script:ItemErrors = @{}
$script:results = @{}
$script:DataQualityNote = 'A Degraded, Failed or Skipped category means that data set is missing or incomplete: treat it as unknown, not as empty, none configured or clean.'
#endregion

#region Helper Functions
function Write-Status {
    <#
    .SYNOPSIS
        Writes coloured console output (the one place the script calls Write-Host).
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Coloured interactive console output. Write-Host writes to the information stream (6) in PowerShell 5+, so it can still be captured or silenced.')]
    param(
        [AllowEmptyString()][string]$Message = '',
        [ConsoleColor]$Color = [ConsoleColor]::Gray,
        [Nullable[ConsoleColor]]$BackgroundColor
    )
    if ($null -ne $BackgroundColor) {
        Write-Host $Message -ForegroundColor $Color -BackgroundColor $BackgroundColor
    } else {
        Write-Host $Message -ForegroundColor $Color
    }
}

function Write-Warn {
    <#
    .SYNOPSIS
        Writes a warning message and tracks the warning count.
    #>
    param([Parameter(Mandatory)][string]$Message)
    Write-Warning $Message
    $script:WarningCount++
    $script:WarningList.Add($Message)
    Write-Debug "[Write-Warn] $Message"
}

function Write-Info {
    <#
    .SYNOPSIS
        Writes an informational message.
    #>
    param([Parameter(Mandatory)][string]$Message)
    Write-Status -Message $Message -Color Cyan
    Write-Debug "[Write-Info] $Message"
}

function Write-Err {
    <#
    .SYNOPSIS
        Writes a non-terminating error message and tracks the error count.
    .DESCRIPTION
        Uses -ErrorAction Continue so a caller's $ErrorActionPreference = 'Stop' does not turn a
        reported error into an unhandled terminating error part way through the export.
    #>
    param([Parameter(Mandatory)][string]$Message)
    Write-Error -Message $Message -ErrorAction Continue
    $script:ErrorCount++
    $script:ErrorList.Add($Message)
    Write-Debug "[Write-Err] $Message"
}

function Write-Stat {
    <#
    .SYNOPSIS
        Writes a statistics message.
    #>
    param([Parameter(Mandatory)][string]$Message)
    Write-Status -Message $Message -Color Magenta
    Write-Debug "[Write-Stat] $Message"
}

function Format-TimeSpan {
    <#
    .SYNOPSIS
        Formats a time span for display.
    #>
    param([TimeSpan]$ts)
    if ($ts.TotalSeconds -lt 60) { return "{0:N1}s" -f $ts.TotalSeconds }
    elseif ($ts.TotalMinutes -lt 60) { return "{0:N1}m" -f $ts.TotalMinutes }
    else { return "{0:N1}h" -f $ts.TotalHours }
}

function Get-RetryDelay {
    <#
    .SYNOPSIS
        Computes a bounded linear retry delay.
    #>
    param(
        [int]$Attempt,
        [int]$BaseSeconds = 2,
        [int]$MaxSeconds = 30
    )
    if ($Attempt -lt 1) { $Attempt = 1 }
    return [Math]::Min(($BaseSeconds * $Attempt), $MaxSeconds)
}

function Get-SafeCount {
    <#
    .SYNOPSIS
        Returns an item count for null, single objects and collections.
    #>
    param($obj)
    if ($null -eq $obj) { return 0 }
    elseif ($obj -is [System.Collections.IEnumerable] -and $obj -isnot [string] -and $obj -isnot [System.Collections.IDictionary]) { return @($obj).Count }
    else { return 1 }
}

function Get-LocalUserName {
    <#
    .SYNOPSIS
        Returns the local account name on Windows, Linux and macOS.
    .DESCRIPTION
        $env:USERNAME is only set on Windows; Linux and macOS set $env:USER.
    #>
    if (-not [string]::IsNullOrWhiteSpace($env:USERNAME)) { return $env:USERNAME }
    if (-not [string]::IsNullOrWhiteSpace($env:USER)) { return $env:USER }
    return [Environment]::UserName
}

function Resolve-UserPath {
    <#
    .SYNOPSIS
        Resolves -OutputFolder: expands a leading ~ and makes relative paths absolute.
    #>
    param(
        [AllowEmptyString()][string]$Path,
        [Parameter(Mandatory)][string]$DefaultPath
    )
    if ([string]::IsNullOrWhiteSpace($Path)) { return $DefaultPath }
    $expanded = $Path.Trim()
    if ($expanded -eq '~' -or $expanded -match '^~[\\/]') {
        $homePath = $HOME
        if ([string]::IsNullOrWhiteSpace($homePath)) { $homePath = [Environment]::GetFolderPath('UserProfile') }
        $expanded = $homePath + $expanded.Substring(1)
    }
    return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($expanded)
}

function Get-ExoErrorKind {
    <#
    .SYNOPSIS
        Classifies an error as Unavailable (cmdlet missing or not licensed), Transient or Error.
    #>
    param([Parameter(Mandatory)][System.Management.Automation.ErrorRecord]$ErrorRecord)
    $message = [string]$ErrorRecord.Exception.Message
    if ($ErrorRecord.Exception -is [System.Management.Automation.CommandNotFoundException] -or $ErrorRecord.FullyQualifiedErrorId -like 'CommandNotFoundException*') {
        return 'Unavailable'
    }
    if ($message -match "not licensed|license|isn't available for your organization|is not available for your organization|not enabled for your organization|not supported for your organization|requires an? .*subscription") {
        return 'Unavailable'
    }
    if ($message -match 'timeout|timed out|temporarily|rate limit|network|transient|unavailable|throttl|server busy|server is busy|try again|too many requests|\b429\b|\b503\b|\b504\b|connection was closed|MicroDelay') {
        return 'Transient'
    }
    return 'Error'
}

function Invoke-WithRetry {
    <#
    .SYNOPSIS
        Executes a script block with retry logic for transient errors.
    .DESCRIPTION
        Runs the script block with $ErrorActionPreference = 'Stop' so non-terminating errors are
        caught too (collection commands also pass -ErrorAction Stop, because module functions do
        not inherit the caller's preference). Only transient errors are retried.
    .OUTPUTS
        [hashtable] Success, Data, Critical, Message, Attempts, ErrorKind, LastError.
    #>
    param(
        [Parameter(Mandatory)] [scriptblock]$Script,
        [int]$MaxAttempts = 3,
        [string]$Category = "",
        [switch]$Critical,
        [object[]]$ArgumentList = @(),
        [switch]$Quiet
    )
    if ($MaxAttempts -lt 1) { $MaxAttempts = 1 }

    $attempt = 0
    $lastError = $null
    $errorKind = $null
    while ($attempt -lt $MaxAttempts) {
        try {
            $attempt++
            Write-Debug "[Invoke-WithRetry] Attempt $attempt for $Category."
            $ErrorActionPreference = 'Stop'
            $data = & $Script @ArgumentList
            return @{ Success = $true; Data = $data; Critical = [bool]$Critical; Message = ""; Attempts = $attempt; ErrorKind = $null; LastError = $null }
        } catch {
            $lastError = $_.Exception.Message
            $errorKind = Get-ExoErrorKind -ErrorRecord $_
            if ($errorKind -eq 'Transient' -and $attempt -lt $MaxAttempts) {
                $delaySeconds = Get-RetryDelay -Attempt $attempt
                Write-Warn "$($Category): Attempt $attempt failed (retryable) - $lastError"
                Start-Sleep -Seconds $delaySeconds
            } else {
                if (-not $Quiet -and $errorKind -ne 'Unavailable') {
                    Write-Err "$($Category): Attempt $attempt failed (non-retryable) - $lastError"
                }
                break
            }
        }
    }
    $msg = "$($Category) collection failed after $attempt attempts: $lastError"
    if (-not $Quiet -and $errorKind -ne 'Unavailable') {
        if ($Critical) {
            Write-Err "CRITICAL: $msg"
        } else {
            Write-Warn "NON-CRITICAL: $msg"
        }
    }
    return @{ Success = $false; Data = $null; Critical = [bool]$Critical; Message = $msg; Attempts = $attempt; ErrorKind = $errorKind; LastError = $lastError }
}

function Invoke-ItemQuery {
    <#
    .SYNOPSIS
        Runs one per-item lookup (one mailbox's permissions, one group's members) with retry.
    .DESCRIPTION
        A failure is recorded against the category (which becomes Degraded) and reported as a
        warning instead of being silently returned as an empty result.
    .OUTPUTS
        [hashtable] Success, Data, Error.
    #>
    param(
        [Parameter(Mandatory)][string]$Category,
        [Parameter(Mandatory)][string]$Label,
        [Parameter(Mandatory)][scriptblock]$Script,
        [object[]]$ArgumentList = @()
    )
    if (-not $script:ItemErrors.ContainsKey($Category)) { $script:ItemErrors[$Category] = [ordered]@{} }
    $r = Invoke-WithRetry -Script $Script -ArgumentList $ArgumentList -MaxAttempts $MaxRetries -Category "$Category [$Label]" -Quiet
    if ($r.Success) {
        if ($script:ItemErrors[$Category].Contains($Label)) { $script:ItemErrors[$Category].Remove($Label) }
        return @{ Success = $true; Data = $r.Data; Error = $null }
    }
    $script:ItemErrors[$Category][$Label] = [string]$r.LastError
    Write-Warn "$($Category): lookup failed for '$Label' - $($r.LastError)"
    return @{ Success = $false; Data = $null; Error = [string]$r.LastError }
}

function Get-ObjectIdentityValue {
    <#
    .SYNOPSIS
        Returns the most specific identity for a recipient or role group (Guid, then
        ExternalDirectoryObjectId, then Identity) so lookups are not ambiguous.
    #>
    param([Parameter(Mandatory)]$InputObject)
    foreach ($name in @('Guid', 'ExternalDirectoryObjectId', 'Identity')) {
        $prop = $InputObject.PSObject.Properties[$name]
        if ($null -ne $prop -and -not [string]::IsNullOrWhiteSpace([string]$prop.Value) -and [string]$prop.Value -ne [guid]::Empty.ToString()) {
            return [string]$prop.Value
        }
    }
    return [string]$InputObject
}

function Get-ObjectLabel {
    <#
    .SYNOPSIS
        Returns a readable label for an item in warnings and ItemErrors.
    #>
    param([Parameter(Mandatory)]$InputObject)
    foreach ($name in @('PrimarySmtpAddress', 'UserPrincipalName', 'Name', 'DisplayName', 'Identity')) {
        $prop = $InputObject.PSObject.Properties[$name]
        if ($null -ne $prop -and -not [string]::IsNullOrWhiteSpace([string]$prop.Value)) { return [string]$prop.Value }
    }
    return [string]$InputObject
}

function ConvertTo-ExportSafeValue {
    <#
    .SYNOPSIS
        Returns @{ Changed; Value } with JSON-hostile values replaced (see ConvertTo-ExportSafeObject).
    #>
    param($Value, [int]$Depth)
    if ($null -eq $Value -or $Value -is [string]) { return @{ Changed = $false; Value = $Value } }
    if ($Value -is [System.Globalization.CultureInfo]) { return @{ Changed = $true; Value = $Value.Name } }
    if ($Value -is [Enum] -or $Value.PSObject.TypeNames -contains 'Deserialized.System.Enum') {
        $valueProp = $Value.PSObject.Properties['Value']
        if ($null -ne $valueProp -and $valueProp.MemberType -in @('NoteProperty', 'ScriptProperty')) {
            $text = $null
            try { $text = [string]$valueProp.Value } catch { $text = $null }
            if ([string]::IsNullOrEmpty($text)) { $text = $Value.ToString() }
            return @{ Changed = $true; Value = $text }
        }
        return @{ Changed = $false; Value = $Value }
    }
    if ($Value -is [ValueType] -or $Value -is [System.Collections.IDictionary]) { return @{ Changed = $false; Value = $Value } }
    if ($Value -is [System.Collections.IEnumerable]) {
        $items = @($Value)
        if (@($items | Where-Object { $_ -is [System.Globalization.CultureInfo] }).Count -gt 0) {
            return @{ Changed = $true; Value = @($items | ForEach-Object { if ($_ -is [System.Globalization.CultureInfo]) { $_.Name } else { $_ } }) }
        }
        return @{ Changed = $false; Value = $Value }
    }
    if ($Depth -le 0) { return @{ Changed = $false; Value = $Value } }
    $replace = @{}
    foreach ($prop in $Value.PSObject.Properties) {
        if ($prop.MemberType -notin @('NoteProperty', 'Property')) { continue }
        $inner = $null
        try { $inner = $prop.Value } catch { Write-Debug "[ConvertTo-ExportSafeValue] Could not read $($prop.Name): $($_.Exception.Message)"; continue }
        $converted = ConvertTo-ExportSafeValue -Value $inner -Depth ($Depth - 1)
        if ($converted.Changed) { $replace[$prop.Name] = $converted.Value }
    }
    if ($replace.Count -eq 0) { return @{ Changed = $false; Value = $Value } }
    $copy = $Value | Select-Object -Property *
    foreach ($name in $replace.Keys) { $copy.$name = $replace[$name] }
    return @{ Changed = $true; Value = $copy }
}

function ConvertTo-ExportSafeObject {
    <#
    .SYNOPSIS
        Makes collected objects safe to serialise before JSON export.
    .DESCRIPTION
        Replaces two value types (up to two levels deep) that ConvertTo-Json handles badly:
          - CultureInfo (for example Get-UnifiedGroup Language) serialises recursively through
            Parent/DateTimeFormat until -JsonDepth is hit. It inflated the full export by
            megabytes and triggered depth truncation warnings. It becomes the culture name.
          - Enums carrying an extra Value property (for example the deserialized
            Get-OrganizationConfig RootPublicFolderMailbox.Type) serialise as
            {"value": 1, "Value": "Unknown"}: keys that differ only by case, which
            ConvertFrom-Json in PowerShell 7 refuses to read. They become the enum name.
        Objects without such values are passed through unchanged.
    #>
    param(
        [Parameter(ValueFromPipeline)]$InputObject,
        [int]$Depth = 2
    )
    process {
        if ($null -eq $InputObject) { return }
        $converted = ConvertTo-ExportSafeValue -Value $InputObject -Depth $Depth
        return $converted.Value
    }
}

function Save-Json {
    <#
    .SYNOPSIS
        Writes data to a JSON file and records it in ExportMetadata.
    .OUTPUTS
        [bool] $true when the file was written.
    #>
    param(
        [Parameter(Mandatory)] $Data,
        [Parameter(Mandatory)] $FilePath,
        [string]$Category = "",
        [ValidateRange(4, 200)]
        [int]$JsonDepth = 64
    )
    $isEmpty = $false
    $dataType = $null
    if ($null -eq $Data) {
        $isEmpty = $true
        $dataType = "Null"
    } elseif ($Data -is [System.Collections.IEnumerable] -and $Data -isnot [string]) {
        $dataType = $Data.GetType().Name
        if (@($Data).Count -eq 0) { $isEmpty = $true }
    } else {
        $dataType = $Data.GetType().Name
    }
    Write-Debug "[Save-Json] DataType: $dataType, IsEmpty: $isEmpty, JsonDepth: $JsonDepth"
    if ($isEmpty) {
        Write-Warn "No data to save for $($FilePath). Skipping file."
        return $false
    }
    $jsonFilePath = [string]$FilePath
    if (-not $jsonFilePath.ToLower().EndsWith('.json')) {
        $jsonFilePath = "$jsonFilePath.json"
    }
    try {
        $depthWarnings = $null
        $json = $Data | ConvertTo-Json -Depth $JsonDepth -WarningVariable depthWarnings -WarningAction SilentlyContinue
        if ($depthWarnings) {
            Write-Warn "JSON for $(Split-Path -Leaf $jsonFilePath) exceeded -JsonDepth $JsonDepth and was truncated."
        }
        $json | Out-File -FilePath $jsonFilePath -Encoding UTF8 -ErrorAction Stop
        $size = (Get-Item -LiteralPath $jsonFilePath).Length
        $sizeStr = if ($size -gt 1MB) { "{0:N2} MB" -f ($size / 1MB) } elseif ($size -gt 1KB) { "{0:N1} KB" -f ($size / 1KB) } else { "$size bytes" }
        Write-Info "Saved: $jsonFilePath ($sizeStr)"
        if ($Category) { $script:ExportMetadata[$Category] = @{ File = $jsonFilePath; Size = $sizeStr } }
        return $true
    } catch {
        Write-Err "Failed to save $($jsonFilePath): $($_.Exception.Message)"
        return $false
    }
}
#endregion

#region Connection & Tenant Verification Functions
function Test-ExchangeOnlineConnection {
    <#
    .SYNOPSIS
        Tests if a valid Exchange Online connection exists.
    .OUTPUTS
        [bool] $true if connected, $false otherwise
    #>
    try {
        Write-Debug "[Test-ExchangeOnlineConnection] Checking for active Exchange Online session..."
        $connInfo = Get-ConnectionInformation -ErrorAction SilentlyContinue
        if ($null -eq $connInfo -or @($connInfo).Count -eq 0) {
            Write-Debug "[Test-ExchangeOnlineConnection] No active connection information found."
            return $false
        }
        $null = Get-OrganizationConfig -ErrorAction Stop
        Write-Debug "[Test-ExchangeOnlineConnection] Connection is valid."
        return $true
    } catch {
        Write-Debug "[Test-ExchangeOnlineConnection] Connection test failed: $($_.Exception.Message)"
        return $false
    }
}

function Get-ExoConnectionContext {
    <#
    .SYNOPSIS
        Returns the most recent connected Exchange Online (not Security & Compliance) connection.
    #>
    $connections = @(Get-ConnectionInformation -ErrorAction SilentlyContinue | Where-Object { $null -ne $_ -and [string]$_.State -eq 'Connected' -and -not $_.IsEopSession })
    if ($connections.Count -eq 0) { return $null }
    return $connections[$connections.Count - 1]
}

function Test-ExoTenantMatch {
    <#
    .SYNOPSIS
        Verifies that the connected Exchange Online session belongs to the expected tenant.
    .DESCRIPTION
        Reads Get-AcceptedDomain from the live session (the authoritative list of domains the
        connected tenant owns) and checks that the expected domain is one of them, or that the
        expected value is the session's tenant ID.
    .OUTPUTS
        [pscustomobject] ExpectedTenant, Matched, ConnectedOrganization, TenantId, InitialDomain,
        AcceptedDomainCount, Message.
    #>
    param([Parameter(Mandatory)][string]$ExpectedTenant)
    $result = [ordered]@{
        ExpectedTenant        = $ExpectedTenant
        Matched               = $false
        ConnectedOrganization = $null
        TenantId              = $null
        InitialDomain         = $null
        AcceptedDomainCount   = 0
        Message               = $null
    }
    $conn = Get-ExoConnectionContext
    if ($null -ne $conn) {
        $org = [string]$conn.DelegatedOrganization
        if ([string]::IsNullOrWhiteSpace($org)) { $org = [string]$conn.Organization }
        $result.ConnectedOrganization = $org
        $result.TenantId = [string]$conn.TenantID
    }
    try {
        $accepted = @(Get-AcceptedDomain -ErrorAction Stop)
    } catch {
        $result.Message = "Could not read accepted domains to verify the tenant: $($_.Exception.Message)"
        return [pscustomobject]$result
    }
    $domains = @($accepted | ForEach-Object { [string]$_.DomainName } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    $result.AcceptedDomainCount = $domains.Count
    $initial = @($accepted | Where-Object { $_.InitialDomain -eq $true } | ForEach-Object { [string]$_.DomainName })
    if ($initial.Count -gt 0) { $result.InitialDomain = $initial[0] }
    $connectedName = $result.InitialDomain
    if ([string]::IsNullOrWhiteSpace($connectedName)) { $connectedName = $result.ConnectedOrganization }
    $expected = $ExpectedTenant.Trim()
    $idMatch = (-not [string]::IsNullOrWhiteSpace($result.TenantId)) -and ($result.TenantId -eq $expected)
    if ($domains -contains $expected -or $idMatch) {
        $result.Matched = $true
        $result.Message = "Connected tenant '$connectedName' owns '$expected'."
    } else {
        $shown = ($domains | Select-Object -First 10) -join ', '
        $result.Message = "Connected tenant '$connectedName' does not own '$expected' (accepted domains: $shown)."
    }
    return [pscustomobject]$result
}

function Get-ExoCollectorIdentity {
    <#
    .SYNOPSIS
        Returns who collected the data: the signed-in UPN, app:<AppId> for app-only sessions,
        or the local account name.
    #>
    param($Connection, [string]$LocalUser)
    if ($null -ne $Connection) {
        $upn = [string]$Connection.UserPrincipalName
        $appOnly = ($Connection.CertificateAuthentication -eq $true) -or ($upn -like 'OAuthUser@*')
        if ($appOnly -and -not [string]::IsNullOrWhiteSpace([string]$Connection.AppId)) { return "app:$($Connection.AppId)" }
        if (-not [string]::IsNullOrWhiteSpace($upn)) { return $upn }
    }
    return $LocalUser
}

function Connect-ExchangeOnlineWithRetry {
    <#
    .SYNOPSIS
        Attempts to connect to Exchange Online with retry logic.
    .PARAMETER ConnectParameters
        Parameters passed to Connect-ExchangeOnline (sign-in method, Organization, ...).
    .PARAMETER MaxAttempts
        Maximum number of connection attempts (default: 3).
    .OUTPUTS
        [bool] $true if connection successful, $false otherwise
    #>
    param(
        [hashtable]$ConnectParameters = @{},
        [int]$MaxAttempts = 3
    )
    if ($MaxAttempts -lt 1) { $MaxAttempts = 1 }
    $attempt = 0
    while ($attempt -lt $MaxAttempts) {
        try {
            $attempt++
            Write-Info "Attempting to connect to Exchange Online (Attempt $attempt of $MaxAttempts)..."
            $params = @{ ShowBanner = $false; ErrorAction = 'Stop' }
            foreach ($key in $ConnectParameters.Keys) { $params[$key] = $ConnectParameters[$key] }
            Connect-ExchangeOnline @params
            if (Test-ExchangeOnlineConnection) {
                Write-Info "Successfully connected to Exchange Online."
                return $true
            }
            throw "Connection verification failed."
        } catch {
            $lastError = $_.Exception.Message
            if ($attempt -lt $MaxAttempts) {
                $delaySeconds = Get-RetryDelay -Attempt $attempt
                Write-Warn "Connection attempt $attempt failed: $lastError. Retrying in $delaySeconds seconds..."
                Start-Sleep -Seconds $delaySeconds
            } else {
                Write-Err "Failed to connect to Exchange Online after $MaxAttempts attempts: $lastError"
            }
        }
    }
    return $false
}
#endregion

#region Policy Rule Helpers
function Get-PolicyRuleStateMap {
    <#
    .SYNOPSIS
        Maps policy names to the State (Enabled/Disabled) of the rules that apply them.
    #>
    param([AllowNull()][object[]]$Rules, [string[]]$PolicyProperty)
    $map = @{}
    foreach ($rule in @($Rules)) {
        if ($null -eq $rule) { continue }
        foreach ($propertyName in $PolicyProperty) {
            $prop = $rule.PSObject.Properties[$propertyName]
            if ($null -eq $prop -or [string]::IsNullOrWhiteSpace([string]$prop.Value)) { continue }
            $policyName = [string]$prop.Value
            $state = [string]$rule.State
            if (-not $map.ContainsKey($policyName) -or $state -eq 'Enabled') { $map[$policyName] = $state }
        }
    }
    return $map
}

function Get-PolicyRuleState {
    <#
    .SYNOPSIS
        Returns Default, BuiltIn, Enabled, Disabled, NoRule or Unknown for one policy.
    #>
    param($Policy, [hashtable]$Map, [bool]$RulesCollected)
    if ($Policy.PSObject.Properties['IsDefault'] -and $Policy.IsDefault -eq $true) { return 'Default' }
    if ($Policy.PSObject.Properties['IsBuiltInProtection'] -and $Policy.IsBuiltInProtection -eq $true) { return 'BuiltIn' }
    $name = [string]$Policy.Name
    if ($null -ne $Map -and $Map.ContainsKey($name)) { return $Map[$name] }
    if (-not $RulesCollected) { return 'Unknown' }
    return 'NoRule'
}

function Select-PolicySummary {
    <#
    .SYNOPSIS
        Selects compact policy properties and adds RuleState (and IsEnabled from it when asked).
    #>
    param(
        [AllowNull()][object[]]$Policies,
        [Parameter(Mandatory)][object[]]$Property,
        [hashtable]$RuleMap = @{},
        [bool]$RulesCollected = $false,
        [int]$First = 25,
        [switch]$MapIsEnabled
    )
    foreach ($policy in (@($Policies) | Select-Object -First $First)) {
        if ($null -eq $policy) { continue }
        $state = Get-PolicyRuleState -Policy $policy -Map $RuleMap -RulesCollected $RulesCollected
        $row = $policy | Select-Object -Property $Property
        if ($MapIsEnabled) {
            $enabled = $null
            if ($state -in @('Default', 'BuiltIn', 'Enabled')) { $enabled = $true } elseif ($state -in @('Disabled', 'NoRule')) { $enabled = $false }
            $row.IsEnabled = $enabled
        }
        $row | Add-Member -NotePropertyName RuleState -NotePropertyValue $state -Force
        $row
    }
}

function Test-CategoryCollected {
    <#
    .SYNOPSIS
        True when every named category Succeeded or was Degraded.
    #>
    param([string[]]$Name)
    foreach ($n in $Name) {
        if (-not $script:CategoryStatus.Contains($n)) { return $false }
        if ($script:CategoryStatus[$n].Status -notin @('Succeeded', 'Degraded')) { return $false }
    }
    return $true
}
#endregion

#region Parameter Validation
$certificateRequested = (-not [string]::IsNullOrWhiteSpace($AppId)) -or (-not [string]::IsNullOrWhiteSpace($CertificateThumbprint)) -or (-not [string]::IsNullOrWhiteSpace($CertificateFilePath)) -or ($null -ne $CertificatePassword)
$signInModes = @()
if ($Credential) { $signInModes += '-Credential' }
if ($Device) { $signInModes += '-Device' }
if ($certificateRequested) { $signInModes += 'certificate (-AppId)' }
$validationErrors = [System.Collections.Generic.List[string]]::new()
if ($signInModes.Count -gt 1) { $validationErrors.Add("Use only one sign-in method; got: $($signInModes -join ', ').") }
if ($certificateRequested) {
    if ([string]::IsNullOrWhiteSpace($AppId)) { $validationErrors.Add('Certificate sign-in needs -AppId.') }
    $hasThumb = -not [string]::IsNullOrWhiteSpace($CertificateThumbprint)
    $hasFile = -not [string]::IsNullOrWhiteSpace($CertificateFilePath)
    if (-not $hasThumb -and -not $hasFile) { $validationErrors.Add('-AppId needs -CertificateThumbprint or -CertificateFilePath.') }
    if ($hasThumb -and $hasFile) { $validationErrors.Add('Use either -CertificateThumbprint or -CertificateFilePath, not both.') }
    if ($hasThumb -and -not $SkipConnection) {
        $connectCommand = Get-Command -Name Connect-ExchangeOnline -ErrorAction SilentlyContinue
        if ($null -ne $connectCommand -and -not $connectCommand.Parameters.ContainsKey('CertificateThumbprint')) {
            $validationErrors.Add('-CertificateThumbprint needs the Windows certificate store and is not available on this platform; use -CertificateFilePath with a .pfx file instead.')
        }
    }
    if ($null -ne $CertificatePassword -and -not $hasFile) { $validationErrors.Add('-CertificatePassword is only used with -CertificateFilePath.') }
    if ($hasFile) {
        $CertificateFilePath = Resolve-UserPath -Path $CertificateFilePath -DefaultPath $CertificateFilePath
        if (-not $SkipConnection -and -not (Test-Path -LiteralPath $CertificateFilePath -PathType Leaf)) { $validationErrors.Add("Certificate file not found: $CertificateFilePath") }
    }
}
if ($validationErrors.Count -gt 0) {
    foreach ($message in $validationErrors) { Write-Err $message }
    exit 1
}
if ($SkipConnection -and $signInModes.Count -gt 0) {
    Write-Warn "-SkipConnection is set, so the sign-in parameters ($($signInModes -join ', ')) are ignored and the existing session is reused."
}
#endregion

#region Output Directory
Write-Status -Message "Initializing Exchange Online extraction script..." -Color Green
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$OutputDir = Resolve-UserPath -Path $OutputFolder -DefaultPath (Split-Path -Parent $scriptDir)
$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$sanitizedDomain = $TenantDomain -replace '[^a-zA-Z0-9]', '-'
#endregion

#region Connect to Exchange Online
Import-Module ExchangeOnlineManagement -ErrorAction SilentlyContinue

$connectionMethod = 'ExistingSession'
$tenantVerification = $null
$isConnected = Test-ExchangeOnlineConnection
if ($isConnected) {
    $tenantVerification = Test-ExoTenantMatch -ExpectedTenant $TenantDomain
}

if ($SkipConnection) {
    if (-not $isConnected) {
        Write-Err "No active Exchange Online session found and -SkipConnection was specified. Please run Connect-ExchangeOnline before running this script with -SkipConnection. Aborting extraction."
        exit 1
    }
    if (-not $tenantVerification.Matched) {
        Write-Err "Tenant mismatch: $($tenantVerification.Message) Refusing to export the wrong tenant. Connect to '$TenantDomain' or correct -TenantDomain. Aborting extraction."
        exit 1
    }
    Write-Info "Active Exchange Online session verified: $($tenantVerification.Message)"
} elseif (-not $isConnected -or -not $tenantVerification.Matched) {
    if ($isConnected) {
        Write-Warn "The existing Exchange Online session is for another tenant: $($tenantVerification.Message) Connecting to '$TenantDomain' instead."
    } else {
        Write-Info "No active Exchange Online session detected. Establishing connection..."
    }
    $connectParams = @{}
    if ($certificateRequested) {
        $connectParams['AppId'] = $AppId
        $connectParams['Organization'] = $TenantDomain
        if (-not [string]::IsNullOrWhiteSpace($CertificateThumbprint)) {
            $connectParams['CertificateThumbprint'] = $CertificateThumbprint
            $connectionMethod = 'CertificateThumbprint'
        } else {
            $connectParams['CertificateFilePath'] = $CertificateFilePath
            if ($null -ne $CertificatePassword) { $connectParams['CertificatePassword'] = $CertificatePassword }
            $connectionMethod = 'CertificateFile'
        }
    } elseif ($Device) {
        $connectParams['Device'] = $true
        $connectionMethod = 'DeviceCode'
    } elseif ($Credential) {
        $connectParams['Credential'] = $Credential
        $connectionMethod = 'Credential'
    } else {
        $connectionMethod = 'Interactive'
    }
    if (-not (Connect-ExchangeOnlineWithRetry -ConnectParameters $connectParams -MaxAttempts $ConnectionRetries)) {
        Write-Err "Unable to establish Exchange Online connection. Aborting extraction."
        exit 1
    }
    $tenantVerification = Test-ExoTenantMatch -ExpectedTenant $TenantDomain
    if (-not $tenantVerification.Matched) {
        Write-Err "Tenant mismatch after sign-in: $($tenantVerification.Message) Refusing to export the wrong tenant. Sign in to '$TenantDomain' (the new session is still open; run Disconnect-ExchangeOnline to close it). Aborting extraction."
        exit 1
    }
    Write-Info "Exchange Online session verified: $($tenantVerification.Message)"
} else {
    Write-Info "Active Exchange Online session verified: $($tenantVerification.Message)"
}

$connectionContext = Get-ExoConnectionContext
$localUser = Get-LocalUserName
$collectedBy = Get-ExoCollectorIdentity -Connection $connectionContext -LocalUser $localUser
$authType = 'Unknown'
if ($null -ne $connectionContext) {
    if ($connectionContext.CertificateAuthentication -eq $true -or [string]$connectionContext.UserPrincipalName -like 'OAuthUser@*') { $authType = 'AppOnly' } else { $authType = 'Delegated' }
}

if (-not (Test-Path -LiteralPath $OutputDir)) {
    Write-Info "Creating output directory: $OutputDir"
    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
}
Write-Info "Output directory: $OutputDir"
#endregion

#region Category Definitions
# Per-item lookups (mailbox permissions, group and role group members) are N+1 queries and slow
# at scale. Each lookup is retried on transient errors; a lookup that still fails is recorded in
# CategoryStatus.<category>.ItemErrors and marks the category Degraded (never a silent empty list).
$defenderLicense = 'Microsoft Defender for Office 365'
$categories = @(
    @{ Name = "Organization config";      Cmd = { Get-OrganizationConfig -ErrorAction Stop }; Desc = "General organization settings."; Critical = $true },
    @{ Name = "Mailboxes";                Cmd = { Get-Mailbox -ResultSize Unlimited -ErrorAction Stop | Select-Object -Property * }; Desc = "Full mailbox details."; Critical = $true },
    @{ Name = "Mailbox permissions";      Cmd = {
            foreach ($mbx in @($script:results['Mailboxes'])) {
                if ($null -eq $mbx) { continue }
                $r = Invoke-ItemQuery -Category 'Mailbox permissions' -Label (Get-ObjectLabel $mbx) -ArgumentList @(Get-ObjectIdentityValue $mbx) -Script { param($id) Get-MailboxPermission -Identity $id -ResultSize Unlimited -ErrorAction Stop }
                if ($r.Success) { $r.Data }
            }
        }; Desc = "Mailbox permissions (one lookup per mailbox, reusing the mailbox list above)."; Critical = $true; DependsOn = 'Mailboxes' },
    @{ Name = "Transport rules";          Cmd = { Get-TransportRule -ResultSize Unlimited -ErrorAction Stop }; Desc = "Mail flow rules."; Critical = $true },
    @{ Name = "Retention policies";       Cmd = { Get-RetentionPolicy -ErrorAction Stop }; Desc = "Retention policies."; Critical = $false },
    @{ Name = "Retention policy tags";    Cmd = { Get-RetentionPolicyTag -ErrorAction Stop }; Desc = "Retention policy tags."; Critical = $false },
    @{ Name = "Mobile device policies";   Cmd = { Get-MobileDeviceMailboxPolicy -ErrorAction Stop }; Desc = "Mobile device mailbox policies."; Critical = $false },
    @{ Name = "Inbound connectors";       Cmd = { Get-InboundConnector -ResultSize Unlimited -ErrorAction Stop }; Desc = "Inbound mail connectors."; Critical = $false },
    @{ Name = "Outbound connectors";      Cmd = { Get-OutboundConnector -ErrorAction Stop }; Desc = "Outbound mail connectors."; Critical = $false },
    @{ Name = "Accepted domains";         Cmd = { Get-AcceptedDomain -ErrorAction Stop }; Desc = "Accepted domains."; Critical = $true },
    @{ Name = "Remote domains";           Cmd = { Get-RemoteDomain -ErrorAction Stop }; Desc = "Remote domains."; Critical = $false },
    @{ Name = "Journaling rules";         Cmd = { Get-JournalRule -ErrorAction Stop }; Desc = "Journaling rules."; Critical = $false },
    @{ Name = "Anti-spam policies";       Cmd = { Get-HostedContentFilterPolicy -ErrorAction Stop }; Desc = "Anti-spam policies."; Critical = $true },
    @{ Name = "Anti-malware policies";    Cmd = { Get-MalwareFilterPolicy -ErrorAction Stop }; Desc = "Anti-malware policies."; Critical = $true },
    @{ Name = "Safe Links policies";      Cmd = { Get-SafeLinksPolicy -ErrorAction Stop }; Desc = "Defender for Office 365 Safe Links."; Critical = $false; License = $defenderLicense },
    @{ Name = "Safe Attachments policies";Cmd = { Get-SafeAttachmentPolicy -ErrorAction Stop }; Desc = "Defender for Office 365 Safe Attachments."; Critical = $false; License = $defenderLicense },
    @{ Name = "Sharing policies";         Cmd = { Get-SharingPolicy -ErrorAction Stop }; Desc = "Sharing policies."; Critical = $false },
    @{ Name = "Email address policies";   Cmd = { Get-EmailAddressPolicy -ErrorAction Stop }; Desc = "Email address policies."; Critical = $false },
    @{ Name = "OWA policies";             Cmd = { Get-OwaMailboxPolicy -ErrorAction Stop }; Desc = "OWA mailbox policies."; Critical = $false },
    @{ Name = "Anti-phishing policies";   Cmd = { Get-AntiPhishPolicy -ErrorAction Stop }; Desc = "Anti-phishing policies."; Critical = $true },
    @{ Name = "ATP policies";             Cmd = { Get-AtpPolicyForO365 -ErrorAction Stop }; Desc = "ATP (Advanced Threat Protection) policies for O365."; Critical = $true; License = $defenderLicense },
    @{ Name = "Distribution groups";      Cmd = {
            foreach ($group in @(Get-DistributionGroup -ResultSize Unlimited -ErrorAction Stop)) {
                if ($null -eq $group) { continue }
                $r = Invoke-ItemQuery -Category 'Distribution groups' -Label (Get-ObjectLabel $group) -ArgumentList @(Get-ObjectIdentityValue $group) -Script { param($id) Get-DistributionGroupMember -Identity $id -ResultSize Unlimited -ErrorAction Stop }
                [PSCustomObject]@{ Group = $group; Members = $r.Data; MembersCollected = $r.Success; MembersError = $r.Error }
            }
        }; Desc = "Distribution groups with members (one member lookup per group)."; Critical = $false },
    @{ Name = "Unified groups";           Cmd = {
            foreach ($group in @(Get-UnifiedGroup -ResultSize Unlimited -ErrorAction Stop)) {
                if ($null -eq $group) { continue }
                $r = Invoke-ItemQuery -Category 'Unified groups' -Label (Get-ObjectLabel $group) -ArgumentList @(Get-ObjectIdentityValue $group) -Script { param($id) Get-UnifiedGroupLinks -Identity $id -LinkType Members -ResultSize Unlimited -ErrorAction Stop }
                [PSCustomObject]@{ Group = $group; Members = $r.Data; MembersCollected = $r.Success; MembersError = $r.Error }
            }
        }; Desc = "Unified groups (Microsoft 365 Groups) with members."; Critical = $false },
    @{ Name = "DKIM signing config";      Cmd = { Get-DkimSigningConfig -ErrorAction Stop }; Desc = "DKIM signing configuration for all domains."; Critical = $true },
    @{ Name = "Connection filter policy"; Cmd = { Get-HostedConnectionFilterPolicy -ErrorAction Stop }; Desc = "IP allow/block lists for inbound mail."; Critical = $true },
    @{ Name = "Outbound spam policy";     Cmd = { Get-HostedOutboundSpamFilterPolicy -ErrorAction Stop }; Desc = "Outbound spam filter policies."; Critical = $true },
    @{ Name = "Admin audit log config";   Cmd = { Get-AdminAuditLogConfig -ErrorAction Stop }; Desc = "Admin audit log settings."; Critical = $true },
    @{ Name = "Transport config";         Cmd = { Get-TransportConfig -ErrorAction Stop }; Desc = "Global transport/mail flow configuration."; Critical = $true },
    @{ Name = "IRM configuration";        Cmd = { Get-IRMConfiguration -ErrorAction Stop }; Desc = "Information Rights Management (IRM/AIP) settings."; Critical = $false },
    @{ Name = "CAS mailbox settings";     Cmd = { Get-CASMailbox -ResultSize Unlimited -ErrorAction Stop }; Desc = "Client Access Settings per mailbox (protocols, ActiveSync, OWA, etc.)."; Critical = $false },
    @{ Name = "Role groups";              Cmd = {
            foreach ($rg in @(Get-RoleGroup -ResultSize Unlimited -ErrorAction Stop)) {
                if ($null -eq $rg) { continue }
                $r = Invoke-ItemQuery -Category 'Role groups' -Label (Get-ObjectLabel $rg) -ArgumentList @(Get-ObjectIdentityValue $rg) -Script { param($id) Get-RoleGroupMember -Identity $id -ResultSize Unlimited -ErrorAction Stop }
                [PSCustomObject]@{ RoleGroup = $rg; Members = $r.Data; MembersCollected = $r.Success; MembersError = $r.Error }
            }
        }; Desc = "Exchange RBAC role groups with members."; Critical = $true },
    @{ Name = "Anti-spam rules";          Cmd = { Get-HostedContentFilterRule -ErrorAction Stop }; Desc = "Rules that apply custom anti-spam policies (policy enabled state)."; Critical = $false },
    @{ Name = "Anti-malware rules";       Cmd = { Get-MalwareFilterRule -ErrorAction Stop }; Desc = "Rules that apply custom anti-malware policies."; Critical = $false },
    @{ Name = "Anti-phishing rules";      Cmd = { Get-AntiPhishRule -ErrorAction Stop }; Desc = "Rules that apply custom anti-phishing policies."; Critical = $false },
    @{ Name = "EOP preset policy rules";  Cmd = { Get-EOPProtectionPolicyRule -ErrorAction Stop }; Desc = "Standard/Strict preset security policy rules (EOP)."; Critical = $false },
    @{ Name = "Safe Links rules";         Cmd = { Get-SafeLinksRule -ErrorAction Stop }; Desc = "Rules that apply custom Safe Links policies."; Critical = $false; License = $defenderLicense },
    @{ Name = "Safe Attachments rules";   Cmd = { Get-SafeAttachmentRule -ErrorAction Stop }; Desc = "Rules that apply custom Safe Attachments policies."; Critical = $false; License = $defenderLicense },
    @{ Name = "Defender preset policy rules"; Cmd = { Get-ATPProtectionPolicyRule -ErrorAction Stop }; Desc = "Standard/Strict preset security policy rules (Defender for Office 365)."; Critical = $false; License = $defenderLicense },
    @{ Name = "Built-in protection rules"; Cmd = { Get-ATPBuiltInProtectionRule -ErrorAction Stop }; Desc = "Defender for Office 365 built-in protection rule and exclusions."; Critical = $false; License = $defenderLicense }
)
#endregion

#region Pre-Collection Summary
$psver = $PSVersionTable.PSVersion.ToString()
$modver = (Get-Module ExchangeOnlineManagement | Select-Object -First 1).Version
Write-Status -Message ""
Write-Status -Message "================================================================" -Color Cyan
Write-Status -Message " EXCHANGE ONLINE CONFIGURATION EXTRACTION " -Color Black -BackgroundColor Cyan
Write-Status -Message "================================================================" -Color Cyan
Write-Status -Message ""
Write-Status -Message "Tenant: $TenantDomain (verified)" -Color Cyan
Write-Status -Message "Collected by: $collectedBy ($authType, $connectionMethod)" -Color Cyan
Write-Status -Message "Local user: $localUser" -Color Cyan
Write-Status -Message "PowerShell: $psver" -Color Cyan
Write-Status -Message "ExchangeOnlineManagement: $modver" -Color Cyan
Write-Status -Message "Output Directory: $OutputDir" -Color Cyan
Write-Status -Message "MaxRetries: $MaxRetries" -Color Cyan
Write-Status -Message ""
Write-Status -Message "Categories to collect:"
foreach ($cat in $categories) { Write-Status -Message "  - $($cat.Name)" -Color Yellow }
Write-Status -Message ""
#endregion

#region Extraction
$script:CategoryStatus = [ordered]@{}
$total = $categories.Count
$swTotal = [System.Diagnostics.Stopwatch]::StartNew()
$categoryStats = @{}
for ($i = 0; $i -lt $total; $i++) {
    $cat = $categories[$i]
    $name = $cat.Name
    $percent = [math]::Round((($i + 1) / $total) * 100, 1)
    Write-Progress -Activity "Exchange Online Config Export" -Status "[$($percent)%] Collecting $name... ($($i + 1)/$total)" -PercentComplete $percent
    Write-Status -Message "────────────────────────────────────────────────────────────────" -Color DarkGray
    Write-Status -Message "→ $($name): $($cat.Desc)" -Color Yellow
    $swCat = [System.Diagnostics.Stopwatch]::StartNew()
    $script:ItemErrors[$name] = [ordered]@{}
    $status = $null
    $reason = $null
    $dependency = $cat['DependsOn']
    if ($dependency -and -not (Test-CategoryCollected -Name $dependency)) {
        $result = @{ Success = $false; Data = $null; Critical = [bool]$cat.Critical; Message = "Not collected because '$dependency' was not collected."; Attempts = 0; ErrorKind = 'Dependency'; LastError = $null }
        $status = 'Failed'
        $reason = $result.Message
        if ($cat.Critical) { Write-Err "CRITICAL: $($name): $reason" } else { Write-Warn "NON-CRITICAL: $($name): $reason" }
    } else {
        $result = Invoke-WithRetry -Script $cat.Cmd -MaxAttempts $MaxRetries -Category $name -Critical:($cat.Critical)
    }
    if ($result.Success -and $null -ne $result.Data) { $result.Data = $result.Data | ConvertTo-ExportSafeObject }
    $swCat.Stop()
    $data = $result.Data
    $duration = $swCat.Elapsed
    $count = Get-SafeCount $data
    $categoryItemErrors = @(foreach ($key in $script:ItemErrors[$name].Keys) { [pscustomobject]@{ Item = $key; Error = $script:ItemErrors[$name][$key] } })

    if ($null -eq $status) {
        if ($result.Success) {
            if ($categoryItemErrors.Count -gt 0) {
                $status = 'Degraded'
                $reason = "$($categoryItemErrors.Count) per-item lookup(s) failed; see ItemErrors."
            } else {
                $status = 'Succeeded'
            }
        } elseif ($result.ErrorKind -eq 'Unavailable' -and $cat['License']) {
            $status = 'Skipped'
            $reason = "Cmdlet not available in this session: the tenant is not licensed for $($cat['License']) or the account lacks the Exchange role. Error: $($result.LastError)"
        } elseif ($result.ErrorKind -eq 'Unavailable') {
            $status = 'Failed'
            $reason = "Cmdlet not available in this session; check the account's Exchange role assignments. Error: $($result.LastError)"
            if ($cat.Critical) { Write-Err "CRITICAL: $($name): $reason" } else { Write-Warn "NON-CRITICAL: $($name): $reason" }
        } else {
            $status = 'Failed'
            $reason = $result.Message
        }
    }

    if ($result.Success -and $count -gt 500 -and ($name -match 'Mailbox permissions|Distribution groups|Unified groups|Role groups')) {
        Write-Warn "$($name): Collected $count items in $($duration.TotalSeconds) seconds. Per-item lookups are inherently slow at scale."
    }
    $script:results[$name] = $data
    $script:CategoryTimings[$name] = Format-TimeSpan $duration
    $categoryStats[$name] = @{ Count = $count; Duration = $duration.TotalSeconds; Success = [bool]$result.Success; Critical = [bool]$result.Critical }
    $errorText = $null
    if (-not $result.Success) { $errorText = $result.LastError }
    $script:CategoryStatus[$name] = [pscustomobject][ordered]@{
        Status          = $status
        Count           = $count
        DurationSeconds = [math]::Round($duration.TotalSeconds, 2)
        Critical        = [bool]$cat.Critical
        Attempts        = $result.Attempts
        Error           = $errorText
        Reason          = $reason
        ItemErrorCount  = $categoryItemErrors.Count
        ItemErrors      = @($categoryItemErrors | Select-Object -First 50)
    }

    switch ($status) {
        'Succeeded' {
            if ($count -eq 0 -and $name -eq 'Transport rules') {
                Write-Info "  $($name): No transport rules found. Treated as informational only."
            } else {
                Write-Status -Message ("  ✓ $($name): {0} item(s) collected in {1}" -f $count, (Format-TimeSpan $duration)) -Color Green
            }
        }
        'Degraded' { Write-Status -Message ("  ! $($name): DEGRADED - {0} item(s) collected, {1} lookup(s) failed, in {2}" -f $count, $categoryItemErrors.Count, (Format-TimeSpan $duration)) -Color Yellow }
        'Skipped' { Write-Status -Message ("  - $($name): SKIPPED (not licensed or cmdlet unavailable) in {0}" -f (Format-TimeSpan $duration)) -Color DarkYellow }
        default {
            if ($cat.Critical) {
                Write-Status -Message ("  ✗ $($name): FAILED (CRITICAL) in {0}" -f (Format-TimeSpan $duration)) -Color Red
            } else {
                Write-Status -Message ("  ✗ $($name): FAILED (non-critical) in {0}" -f (Format-TimeSpan $duration)) -Color Yellow
            }
        }
    }
}
$swTotal.Stop()
Write-Progress -Activity "Exchange Online Config Export" -Completed -Status "Collection finished."

$statusNames = @($script:CategoryStatus.Keys)
$succeededCategories = @($statusNames | Where-Object { $script:CategoryStatus[$_].Status -eq 'Succeeded' })
$degradedCategories = @($statusNames | Where-Object { $script:CategoryStatus[$_].Status -eq 'Degraded' })
$failedCategories = @($statusNames | Where-Object { $script:CategoryStatus[$_].Status -eq 'Failed' })
$skippedCategories = @($statusNames | Where-Object { $script:CategoryStatus[$_].Status -eq 'Skipped' })
$criticalFailedCategories = @($failedCategories | Where-Object { $script:CategoryStatus[$_].Critical })
$itemErrorTotal = 0
foreach ($n in $statusNames) { $itemErrorTotal += $script:CategoryStatus[$n].ItemErrorCount }
$dataQuality = [pscustomobject][ordered]@{
    Complete                 = ($failedCategories.Count -eq 0 -and $degradedCategories.Count -eq 0)
    TotalCategories          = $total
    SucceededCategories      = $succeededCategories.Count
    DegradedCategories       = $degradedCategories
    FailedCategories         = $failedCategories
    CriticalFailedCategories = $criticalFailedCategories
    SkippedCategories        = $skippedCategories
    ItemErrorCount           = $itemErrorTotal
    Note                     = $script:DataQualityNote
}

Write-Status -Message ""
Write-Status -Message "================================================================" -Color Cyan
if ($failedCategories.Count -eq 0 -and $degradedCategories.Count -eq 0) {
    $skippedNote = ''
    if ($skippedCategories.Count -gt 0) { $skippedNote = " ($($skippedCategories.Count) skipped: not licensed or unavailable)" }
    Write-Status -Message "  ✓ ALL CONFIGURATION CATEGORIES COLLECTED$skippedNote" -Color Green
} else {
    $bannerColor = [ConsoleColor]::Yellow
    if ($criticalFailedCategories.Count -gt 0) { $bannerColor = [ConsoleColor]::Red }
    Write-Status -Message ("  ✗ COLLECTION FINISHED WITH ISSUES: {0} failed ({1} critical), {2} degraded, {3} skipped" -f $failedCategories.Count, $criticalFailedCategories.Count, $degradedCategories.Count, $skippedCategories.Count) -Color $bannerColor
    foreach ($n in ($failedCategories + $degradedCategories)) {
        Write-Status -Message ("    - {0}: {1} - {2}" -f $n, $script:CategoryStatus[$n].Status, $script:CategoryStatus[$n].Reason) -Color $bannerColor
    }
}
Write-Status -Message "================================================================" -Color Cyan
Write-Status -Message ""
#endregion

#region Assign Results
$results = $script:results
$orgConfig          = $results["Organization config"]
$mailboxes          = $results["Mailboxes"]
$mailboxPermissions = $results["Mailbox permissions"]
$transportRules     = $results["Transport rules"]
$retentionPolicies  = $results["Retention policies"]
$retentionTags      = $results["Retention policy tags"]
$mobilePolicies     = $results["Mobile device policies"]
$inboundConnectors  = $results["Inbound connectors"]
$outboundConnectors = $results["Outbound connectors"]
$acceptedDomains    = $results["Accepted domains"]
$remoteDomains      = $results["Remote domains"]
$journalRules       = $results["Journaling rules"]
$antiSpam           = $results["Anti-spam policies"]
$antiMalware        = $results["Anti-malware policies"]
$safeLinks          = $results["Safe Links policies"]
$safeAttachments    = $results["Safe Attachments policies"]
$sharingPolicies    = $results["Sharing policies"]
$emailAddrPolicies  = $results["Email address policies"]
$owaPolicies        = $results["OWA policies"]
$antiPhishingPolicies = $results["Anti-phishing policies"]
$atpPolicies        = $results["ATP policies"]
$distributionGroups = $results["Distribution groups"]
$unifiedGroups      = $results["Unified groups"]
$dkimConfig         = $results["DKIM signing config"]
$connectionFilter   = $results["Connection filter policy"]
$outboundSpam       = $results["Outbound spam policy"]
$adminAuditLog      = $results["Admin audit log config"]
$transportConfig    = $results["Transport config"]
$irmConfig          = $results["IRM configuration"]
$casMailboxes       = $results["CAS mailbox settings"]
$roleGroups         = $results["Role groups"]
$antiSpamRules      = $results["Anti-spam rules"]
$antiMalwareRules   = $results["Anti-malware rules"]
$antiPhishRules     = $results["Anti-phishing rules"]
$eopPresetRules     = $results["EOP preset policy rules"]
$safeLinksRules     = $results["Safe Links rules"]
$safeAttachmentRules = $results["Safe Attachments rules"]
$atpPresetRules     = $results["Defender preset policy rules"]
$builtInProtectionRules = $results["Built-in protection rules"]
#endregion

#region Summary Output
Write-Info "Bundling all configuration data into a single summary JSON file..."
$summary = [pscustomobject]@{
    OrganizationConfig = $orgConfig
    Mailboxes = $mailboxes
    MailboxPermissions = $mailboxPermissions
    TransportRules = $transportRules
    RetentionPolicies = $retentionPolicies
    RetentionPolicyTags = $retentionTags
    MobileDevicePolicies = $mobilePolicies
    InboundConnectors = $inboundConnectors
    OutboundConnectors = $outboundConnectors
    AcceptedDomains = $acceptedDomains
    RemoteDomains = $remoteDomains
    JournalRules = $journalRules
    AntiSpamPolicies = $antiSpam
    AntiMalwarePolicies = $antiMalware
    SafeLinksPolicies = $safeLinks
    SafeAttachmentsPolicies = $safeAttachments
    SharingPolicies = $sharingPolicies
    EmailAddressPolicies = $emailAddrPolicies
    OWAPolicies = $owaPolicies
    AntiPhishingPolicies = $antiPhishingPolicies
    ATPPolicies = $atpPolicies
    DistributionGroups = $distributionGroups
    UnifiedGroups = $unifiedGroups
    DkimSigningConfig = $dkimConfig
    ConnectionFilterPolicy = $connectionFilter
    OutboundSpamPolicy = $outboundSpam
    AdminAuditLogConfig = $adminAuditLog
    TransportConfig = $transportConfig
    IRMConfiguration = $irmConfig
    CASMailboxSettings = $casMailboxes
    RoleGroups = $roleGroups
    AntiSpamRules = $antiSpamRules
    AntiMalwareRules = $antiMalwareRules
    AntiPhishingRules = $antiPhishRules
    EOPProtectionPolicyRules = $eopPresetRules
    SafeLinksRules = $safeLinksRules
    SafeAttachmentsRules = $safeAttachmentRules
    ATPProtectionPolicyRules = $atpPresetRules
    ATPBuiltInProtectionRules = $builtInProtectionRules
    ErrorCount = $script:ErrorCount
    WarningCount = $script:WarningCount
    Timings = $script:CategoryTimings
    ExportMetadata = $script:ExportMetadata
    CollectionDate = (Get-Date).ToString('o')
    CollectedBy = $collectedBy
    CollectedByLocalUser = $localUser
    TenantDomain = $TenantDomain
    AuthType = $authType
    ConnectionMethod = $connectionMethod
    TenantVerification = $tenantVerification
    CategoryStatus = $script:CategoryStatus
    DataQuality = $dataQuality
    ScriptVersion = $script:ScriptVersion
}
$summaryFile = Join-Path -Path $OutputDir -ChildPath ("exo_summary_{0}_{1}.json" -f $sanitizedDomain, $timestamp)
$summarySaved = Save-Json -Data $summary -FilePath $summaryFile -Category "Summary" -JsonDepth $JsonDepth
#endregion

#region Compact Output (AI-Optimized)
Write-Info "Creating compact/AI-optimized summary JSON file..."
# Enabled state of custom policies lives on their rules; preset (Standard/Strict) policies on
# the EOP/Defender preset rules. RuleState is Default, BuiltIn, Enabled, Disabled, NoRule, or
# Unknown when the rules could not be collected. Legacy keys whose cmdlet property does not
# exist in Exchange Online are kept for compatibility (null) or mapped to the real property.
$antiSpamRuleMap = Get-PolicyRuleStateMap -Rules (@($antiSpamRules) + @($eopPresetRules)) -PolicyProperty 'HostedContentFilterPolicy'
$antiMalwareRuleMap = Get-PolicyRuleStateMap -Rules (@($antiMalwareRules) + @($eopPresetRules)) -PolicyProperty 'MalwareFilterPolicy'
$antiPhishRuleMap = Get-PolicyRuleStateMap -Rules (@($antiPhishRules) + @($eopPresetRules) + @($atpPresetRules)) -PolicyProperty 'AntiPhishPolicy'
$safeLinksRuleMap = Get-PolicyRuleStateMap -Rules (@($safeLinksRules) + @($atpPresetRules)) -PolicyProperty 'SafeLinksPolicy'
$safeAttachmentRuleMap = Get-PolicyRuleStateMap -Rules (@($safeAttachmentRules) + @($atpPresetRules)) -PolicyProperty 'SafeAttachmentPolicy'
$eopRulesCollected = Test-CategoryCollected -Name 'EOP preset policy rules'
$defenderRulesCollected = Test-CategoryCollected -Name 'Defender preset policy rules'

$compactCategoryStatus = [ordered]@{}
foreach ($n in $statusNames) {
    $s = $script:CategoryStatus[$n]
    $compactCategoryStatus[$n] = [pscustomobject][ordered]@{ Status = $s.Status; Count = $s.Count; Reason = $s.Reason; ItemErrorCount = $s.ItemErrorCount }
}

$compactSummary = [pscustomobject]@{
    Metadata = [pscustomobject]@{
        TenantDomain = $TenantDomain
        CollectionDate = (Get-Date).ToString('o')
        ScriptVersion = $script:ScriptVersion
        ErrorCount = $script:ErrorCount
        WarningCount = $script:WarningCount
        TotalCategoriesCollected = ($succeededCategories.Count + $degradedCategories.Count)
        TotalCategories = $total
        TotalExecutionTime = Format-TimeSpan $swTotal.Elapsed
        CollectedBy = $collectedBy
        AuthType = $authType
        TenantVerified = [bool]$tenantVerification.Matched
        DataQuality = $dataQuality
        CategoryStatus = $compactCategoryStatus
    }
    OrganizationConfig = $orgConfig | Select-Object Name,@{Name='DomainName';Expression={$_.Name}},IsDehydrated,IsMultiGeo,DefaultPublicFolderMailbox,Languages,PublicFoldersEnabled,AddressBookPolicyRoutingEnabled,DisplayName,WhenCreated,ReleaseTrack,DefaultAuthenticationPolicy,OAuth2ClientProfileEnabled,AuditDisabled,CustomerLockboxEnabled,EwsEnabled,MapiHttpEnabled,ActivityBasedAuthenticationTimeoutEnabled,AutoExpandingArchiveEnabled,DefaultGroupAccessType,ConnectorsEnabled,MailTipsExternalRecipientsTipsEnabled,SendFromAliasEnabled
    MailboxesSummary = [pscustomobject]@{
        TotalCount = (Get-SafeCount $mailboxes)
        Sample = ($mailboxes | Select-Object -First 200 DisplayName,PrimarySmtpAddress,RecipientTypeDetails,ForwardingAddress,AuditEnabled,UserPrincipalName,DeliverToMailboxAndForward,RetentionPolicy,RetentionHoldEnabled,MailboxPlan,WhenCreated,WhenChanged,ForwardingSmtpAddress,LitigationHoldEnabled,SingleItemRecoveryEnabled,ArchiveStatus,AccountDisabled,AuditLogAgeLimit,HiddenFromAddressListsEnabled)
    }
    MailboxPermissionsSummary = [pscustomobject]@{
        TotalCount = (Get-SafeCount $mailboxPermissions)
        Sample = ($mailboxPermissions | Select-Object -First 400 Identity,User,AccessRights,IsInherited,Deny)
    }
    TransportRules = $transportRules | Select-Object -First 100 Name,Enabled,Priority,Mode,Comments,From,SentTo,SubjectContainsWords,Actions,State
    RetentionPolicies = $retentionPolicies | Select-Object -First 50 Name,IsDefault,Comment,RetentionId,RetentionPolicyTagLinks
    RetentionPolicyTags = $retentionTags | Select-Object -First 50 Name,Type,RetentionEnabled,RetentionAction,AgeLimitForRetention,IsVisible
    MobileDevicePolicies = $mobilePolicies | Select-Object -First 25 Name,AllowNonProvisionableDevices,PasswordEnabled,DeviceEncryptionEnabled,AllowSimplePassword,MinPasswordLength,IsDefault,RequireDeviceEncryption
    InboundConnectors = $inboundConnectors | Select-Object -First 25 Name,ConnectorType,Enabled,SenderDomains,RequireTls,CloudServicesMailEnabled
    OutboundConnectors = $outboundConnectors | Select-Object -First 25 Name,ConnectorType,Enabled,RecipientDomains,SmartHost,TlsSettings
    AcceptedDomains = $acceptedDomains | Select-Object -First 25 Name,DomainType,Default,DomainName,MatchSubdomains,InitialDomain
    RemoteDomains = $remoteDomains | Select-Object -First 25 Name,AllowedOOFType,AutoReplyEnabled,ContentType,TrustedMailInboundEnabled,AutoForwardEnabled,DomainName
    JournalRules = $journalRules | Select-Object -First 25 Name,Enabled,JournalEmailAddress,Recipient,Scope
    AntiSpamPolicies = Select-PolicySummary -Policies $antiSpam -RuleMap $antiSpamRuleMap -RulesCollected ((Test-CategoryCollected -Name 'Anti-spam rules') -and $eopRulesCollected) -MapIsEnabled -Property @('Name', @{Name='IsEnabled';Expression={$null}}, 'SpamAction', @{Name='QuarantineTag';Expression={$_.SpamQuarantineTag}}, 'BypassInboundMessages', 'BypassOutboundMessages', 'IsDefault', 'HighConfidenceSpamAction', 'PhishSpamAction', 'HighConfidencePhishAction', 'BulkThreshold', 'MarkAsSpamBulkMail', 'SpamZapEnabled', 'PhishZapEnabled', 'AllowedSenderDomains', 'AllowedSenders', 'BlockedSenderDomains', 'BlockedSenders')
    AntiMalwarePolicies = Select-PolicySummary -Policies $antiMalware -RuleMap $antiMalwareRuleMap -RulesCollected ((Test-CategoryCollected -Name 'Anti-malware rules') -and $eopRulesCollected) -MapIsEnabled -Property @('Name', @{Name='IsEnabled';Expression={$null}}, 'Action', 'QuarantineTag', 'BypassInboundMessages', 'BypassOutboundMessages', 'IsDefault', 'EnableFileFilter', 'FileTypeAction', 'ZapEnabled', 'EnableInternalSenderAdminNotifications', @{Name='FileTypeCount';Expression={@($_.FileTypes).Count}})
    SafeLinksPolicies = Select-PolicySummary -Policies $safeLinks -RuleMap $safeLinksRuleMap -RulesCollected ((Test-CategoryCollected -Name 'Safe Links rules') -and $defenderRulesCollected) -MapIsEnabled -Property @('Name', @{Name='IsEnabled';Expression={$null}}, 'ScanUrls', 'TrackClicks', @{Name='IsEnabledForInternalSenders';Expression={$_.EnableForInternalSenders}}, 'EnableSafeLinksForEmail', 'EnableSafeLinksForTeams', 'EnableSafeLinksForOffice', 'AllowClickThrough', 'DeliverMessageAfterScan', 'DisableUrlRewrite', 'IsBuiltInProtection')
    SafeAttachmentsPolicies = Select-PolicySummary -Policies $safeAttachments -RuleMap $safeAttachmentRuleMap -RulesCollected ((Test-CategoryCollected -Name 'Safe Attachments rules') -and $defenderRulesCollected) -MapIsEnabled -Property @('Name', @{Name='IsEnabled';Expression={$null}}, 'Action', @{Name='RedirectUrl';Expression={$_.RedirectAddress}}, 'IsEnabledForInternalSenders', 'Enable', 'Redirect', 'RedirectAddress', 'QuarantineTag', 'IsBuiltInProtection', 'IsDefault')
    SharingPolicies = $sharingPolicies | Select-Object -First 25 Name,Domains,Enabled,@{Name='DefaultSharingPolicy';Expression={$_.Default}}
    EmailAddressPolicies = $emailAddrPolicies | Select-Object -First 25 Name,Enabled,RecipientFilter,Priority,EnabledEmailAddressTemplates,EnabledPrimarySMTPAddressTemplate
    OWAPolicies = $owaPolicies | Select-Object -First 25 Name,IsDefault,InstantMessagingType,DefaultTheme,LogonPagePublicPrivateSelectionEnabled,AdditionalStorageProvidersAvailable,ThirdPartyFileProvidersEnabled,WacExternalServicesEnabled,ExternalImageProxyEnabled
    AntiPhishingPolicies = Select-PolicySummary -Policies $antiPhishingPolicies -RuleMap $antiPhishRuleMap -RulesCollected ((Test-CategoryCollected -Name 'Anti-phishing rules') -and $eopRulesCollected) -Property @('Name', 'Enabled', 'Action', 'IsDefault', 'AuthenticationMethods', 'EnableSpoofIntelligence', 'AuthenticationFailAction', 'HonorDmarcPolicy', 'EnableUnauthenticatedSender', 'EnableViaTag', 'EnableFirstContactSafetyTips', 'PhishThresholdLevel', 'EnableMailboxIntelligence', 'EnableMailboxIntelligenceProtection', 'EnableTargetedUserProtection', 'EnableTargetedDomainsProtection', 'EnableOrganizationDomainsProtection', 'ImpersonationProtectionState')
    ATPPolicies = $atpPolicies | Select-Object -First 25 Name,IsEnabled,Action,RedirectUrl,IsDefault,EnableATPForSPOTeamsODB,EnableSafeDocs,AllowSafeDocsOpen
    DistributionGroupsSummary = [pscustomobject]@{
        TotalCount = (Get-SafeCount $distributionGroups)
        Sample = ($distributionGroups | Select-Object -First 75 @{Name='GroupName';Expression={$_.Group.DisplayName}},@{Name='MemberCount';Expression={($_.Members | Measure-Object).Count}},@{Name='Members';Expression={($_.Members | Select-Object -First 10 DisplayName,PrimarySmtpAddress)}},MembersCollected)
    }
    UnifiedGroupsSummary = [pscustomobject]@{
        TotalCount = (Get-SafeCount $unifiedGroups)
        Sample = ($unifiedGroups | Select-Object -First 75 @{Name='GroupName';Expression={$_.Group.DisplayName}},@{Name='MemberCount';Expression={($_.Members | Measure-Object).Count}},@{Name='Members';Expression={($_.Members | Select-Object -First 10 DisplayName,PrimarySmtpAddress)}},MembersCollected,@{Name='AccessType';Expression={$_.Group.AccessType}})
    }
    DkimSigningConfig = $dkimConfig | Select-Object -First 25 Domain,Enabled,Status,KeySize,Selector1PublicKey,Selector2PublicKey,Selector1KeySize,Selector2KeySize,Selector1CNAME,Selector2CNAME,RotateOnDate
    ConnectionFilterPolicy = $connectionFilter | Select-Object -First 10 Name,IPAllowList,IPBlockList,EnableSafeList,AdminDisplayName
    OutboundSpamPolicy = $outboundSpam | Select-Object -First 10 Name,IsDefault,ActionWhenThresholdReached,NotifyOutboundSpam,NotifyOutboundSpamRecipients,AutoForwardingMode,RecipientLimitExternalPerHour,RecipientLimitInternalPerHour,RecipientLimitPerDay
    AdminAuditLogConfig = $adminAuditLog | Select-Object AdminAuditLogEnabled,AdminAuditLogCmdlets,AdminAuditLogParameters,UnifiedAuditLogIngestionEnabled
    TransportConfig = $transportConfig | Select-Object MaxSendSize,MaxReceiveSize,MaxRecipientEnvelopeLimit,TLSReceiveDomainSecureList,TLSSendDomainSecureList,ExternalDsnSendHtml,SmtpClientAuthenticationDisabled,AllowLegacyTLSClients
    IRMConfiguration = $irmConfig | Select-Object InternalLicensingEnabled,ExternalLicensingEnabled,AzureRMSLicensingEnabled,SearchEnabled,TransportDecryptionSetting
    CASMailboxSummary = [pscustomobject]@{
        TotalCount = (Get-SafeCount $casMailboxes)
        Sample = ($casMailboxes | Select-Object -First 100 DisplayName,ActiveSyncEnabled,OWAEnabled,ImapEnabled,PopEnabled,MAPIEnabled,EWSEnabled,SmtpClientAuthenticationDisabled,PrimarySmtpAddress)
    }
    RoleGroupsSummary = [pscustomobject]@{
        TotalCount = (Get-SafeCount $roleGroups)
        Sample = ($roleGroups | Select-Object -First 50 @{Name='RoleGroup';Expression={$_.RoleGroup.Name}},@{Name='MemberCount';Expression={($_.Members | Measure-Object).Count}},@{Name='Members';Expression={($_.Members | Select-Object -First 10 Name,DisplayName,RecipientTypeDetails)}},MembersCollected)
    }
    Timings = $script:CategoryTimings
}

$compactFile = Join-Path -Path $OutputDir -ChildPath ("exo_summary_{0}_{1}_compact.json" -f $sanitizedDomain, $timestamp)
$null = Save-Json -Data $compactSummary -FilePath $compactFile -Category "CompactSummary" -JsonDepth $JsonDepth
Write-Info "Compact/AI-optimized summary saved: $compactFile (optimized for smaller AI models)"

if ($Compact) {
    Write-Info "Additional compact mode requested (-Compact flag detected). Creating extra condensed summary..."
    $ultraCompactSummary = [pscustomobject]@{
        TenantDomain = $TenantDomain
        CollectionDate = (Get-Date).ToString('o')
        ScriptVersion = $script:ScriptVersion
        Status = @{
            ErrorCount = $script:ErrorCount
            WarningCount = $script:WarningCount
            SuccessfulCategories = @($categoryStats.Keys | Where-Object { $categoryStats[$_].Success }).Count
            DegradedCategories = $degradedCategories.Count
            FailedCategories = $failedCategories.Count
            SkippedCategories = $skippedCategories.Count
            DataComplete = $dataQuality.Complete
        }
        QuickStats = @{
            TotalMailboxes = (Get-SafeCount $mailboxes)
            TotalTransportRules = (Get-SafeCount $transportRules)
            TotalAcceptedDomains = (Get-SafeCount $acceptedDomains)
            TotalDistributionGroups = (Get-SafeCount $distributionGroups)
            TotalUnifiedGroups = (Get-SafeCount $unifiedGroups)
            TotalRoleGroups = (Get-SafeCount $roleGroups)
            DkimDomainsEnabled = @($dkimConfig | Where-Object { $_.Enabled }).Count
        }
        SecurityPolicies = @{
            AntiSpam = (Get-SafeCount $antiSpam)
            AntiMalware = (Get-SafeCount $antiMalware)
            SafeLinks = (Get-SafeCount $safeLinks)
            SafeAttachments = (Get-SafeCount $safeAttachments)
            AntiPhishing = (Get-SafeCount $antiPhishingPolicies)
            OutboundSpam = (Get-SafeCount $outboundSpam)
            DefenderForOffice365Available = (Test-CategoryCollected -Name 'Safe Links policies')
        }
        CriticalCategories = @{
            OrganizationConfigured = ($null -ne $orgConfig)
            MailboxesCollected = (Test-CategoryCollected -Name 'Mailboxes')
            DomainsConfigured = (Get-SafeCount $acceptedDomains)
            SecurityPoliciesActive = @($antiSpam, $antiMalware, $antiPhishingPolicies, $atpPolicies | Where-Object { $null -ne $_ }).Count
            AdminAuditLogEnabled = ($null -ne $adminAuditLog -and $adminAuditLog.AdminAuditLogEnabled)
            UnifiedAuditEnabled = ($null -ne $adminAuditLog -and $adminAuditLog.UnifiedAuditLogIngestionEnabled)
        }
    }
    $ultraCompactFile = Join-Path -Path $OutputDir -ChildPath ("exo_summary_{0}_{1}_ultra-compact.json" -f $sanitizedDomain, $timestamp)
    $null = Save-Json -Data $ultraCompactSummary -FilePath $ultraCompactFile -Category "UltraCompactSummary" -JsonDepth $JsonDepth
    Write-Info "Ultra-compact summary saved: $ultraCompactFile (single-page summary for instant AI analysis)"
}
#endregion

#region Final Report
$exitCode = 0
if ($criticalFailedCategories.Count -gt 0 -or -not $summarySaved) {
    $exitCode = 1
} elseif ($FailOnDegraded -and ($degradedCategories.Count -gt 0 -or $failedCategories.Count -gt 0)) {
    $exitCode = 2
}
$finalColor = [ConsoleColor]::Green
$finalMark = '✓'
if ($exitCode -ne 0 -or -not $dataQuality.Complete) { $finalColor = [ConsoleColor]::Yellow; $finalMark = '!' }
if ($exitCode -eq 1) { $finalColor = [ConsoleColor]::Red; $finalMark = '✗' }
Write-Status -Message ""
Write-Status -Message "═══════════════════════════════════════════════════════════════" -Color $finalColor
if ($dataQuality.Complete) {
    Write-Status -Message "  $finalMark EXCHANGE ONLINE CONFIG EXTRACTION COMPLETE" -Color $finalColor
} else {
    Write-Status -Message "  $finalMark EXCHANGE ONLINE CONFIG EXTRACTION FINISHED (DATA INCOMPLETE)" -Color $finalColor
}
Write-Status -Message "═══════════════════════════════════════════════════════════════" -Color $finalColor
Write-Status -Message "  Source Tenant:   $TenantDomain" -Color Cyan
Write-Status -Message "  Output Directory: $OutputDir" -Color Cyan
Write-Status -Message "  Collected:       $((Get-Date).ToString('o'))" -Color Cyan
Write-Status -Message ""
Write-Status -Message "GENERATED FILES:" -Color Yellow
if ($script:ExportMetadata["Summary"]) {
    $file = Split-Path -Leaf $script:ExportMetadata["Summary"].File
    Write-Status -Message "  ✓ Full Summary:          $file" -Color Green
    Write-Status -Message "    (Complete detailed data - use for full analysis/archiving)" -Color DarkGray
}
Write-Status -Message ""
if ($script:ExportMetadata["CompactSummary"]) {
    $file = Split-Path -Leaf $script:ExportMetadata["CompactSummary"].File
    Write-Status -Message "  ✓ Compact Summary:       $file" -Color Green
    Write-Status -Message "    (AI-optimized for smaller models - ~256KB, richer context)" -Color DarkGray
}
if ($Compact) {
    if ($script:ExportMetadata["UltraCompactSummary"]) {
        Write-Status -Message ""
        $file = Split-Path -Leaf $script:ExportMetadata["UltraCompactSummary"].File
        Write-Status -Message "  ✓ Ultra-Compact:         $file" -Color Green
        Write-Status -Message "    (Single-page summary - ~5KB, instant analysis)" -Color DarkGray
    }
}
Write-Status -Message ""
Write-Stat ("  Categories: {0} total, {1} succeeded, {2} degraded, {3} failed ({4} critical), {5} skipped" -f $total, $succeededCategories.Count, $degradedCategories.Count, $failedCategories.Count, $criticalFailedCategories.Count, $skippedCategories.Count)

$uniqueErrors = @($script:ErrorList | Select-Object -Unique)
$actionableErrors = @($uniqueErrors | Where-Object {
    $_ -notmatch 'CRITICAL: .+ collection failed after \d+ attempts[:\.]' -and
    $_ -ne 'Errors encountered during extraction:'
})
$genericErrors = @($uniqueErrors | Where-Object { $_ -match 'CRITICAL: .+ collection failed after \d+ attempts[:\.]' })
$uniqueWarnings = @($script:WarningList | Select-Object -Unique)
$actionableWarnings = @($uniqueWarnings | Where-Object {
    $_ -notmatch 'NON-CRITICAL: .+ collection failed after \d+ attempts[:\.]' -and
    $_ -ne 'Warnings encountered during extraction:'
})
$genericWarnings = @($uniqueWarnings | Where-Object { $_ -match 'NON-CRITICAL: .+ collection failed after \d+ attempts[:\.]' })

Write-Status -Message ""
Write-Status -Message "ERRORS (Actionable: $($actionableErrors.Count))" -Color Red
Write-Status -Message "---------------------------" -Color DarkGray
if ($actionableErrors.Count -gt 0) {
    foreach ($err in $actionableErrors) { Write-Status -Message "  $err" -Color Red }
} elseif ($genericErrors.Count -gt 0) {
    Write-Status -Message "  (No actionable errors. All failures were generic collection errors.)" -Color DarkGray
} else {
    Write-Status -Message "  (None.)" -Color DarkGray
}
Write-Debug "[ErrorList] Count: $($script:ErrorList.Count), Unique: $($uniqueErrors.Count), Actionable: $($actionableErrors.Count), Generic: $($genericErrors.Count)"

Write-Status -Message ""
Write-Status -Message "WARNINGS (Actionable: $($actionableWarnings.Count))" -Color Yellow
Write-Status -Message "------------------------------" -Color DarkGray
if ($actionableWarnings.Count -gt 0) {
    foreach ($warn in $actionableWarnings) { Write-Status -Message "  $warn" -Color Yellow }
} elseif ($genericWarnings.Count -gt 0) {
    Write-Status -Message "  (No actionable warnings. All failures were generic collection warnings.)" -Color DarkGray
} else {
    Write-Status -Message "  (None.)" -Color DarkGray
}
Write-Debug "[WarningList] Count: $($script:WarningList.Count), Unique: $($uniqueWarnings.Count), Actionable: $($actionableWarnings.Count), Generic: $($genericWarnings.Count)"

Write-Status -Message ""
Write-Stat "  Total Time: $(Format-TimeSpan $swTotal.Elapsed)"
if ($exitCode -eq 1) {
    Write-Status -Message "  Exit code 1: a critical category failed or the full summary could not be written." -Color Red
} elseif ($exitCode -eq 2) {
    Write-Status -Message "  Exit code 2 (-FailOnDegraded): a category was degraded or a non-critical category failed." -Color Yellow
}
Write-Status -Message ""
exit $exitCode
#endregion
