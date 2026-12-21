<#
.SYNOPSIS
    Flags unexpected Microsoft Entra cross-tenant service providers for GDAP review.

.DESCRIPTION
    Connects to Microsoft Graph with the Microsoft.Graph.Authentication module
    (interactive delegated sign-in by default, device code, or app-only
    certificate, client secret or access token authentication) and reads every
    page of cross-tenant partner entries with automatic retry on throttling
    (HTTP 429, 503, 504). A row is flagged OUTLIER if its service-provider flag
    is true and it is not the expected partner, or if its tenant ID or
    service-provider flag could not be read. Unreadable values are marked
    Unknown in the corresponding check columns. Outliers are returned first.

    The script is standalone. It needs only PowerShell and the
    Microsoft.Graph.Authentication module; no helper scripts are required.

    The isServiceProvider flag identifies a Cloud Solution Provider (CSP)
    configuration. It does not confirm active granular delegated admin privileges
    (GDAP), roles, expiry dates or older delegated admin privileges (DAP).
    Verify these in Microsoft 365 admin center > Settings > Partner relationships.

    Graph requests are read-only (GET only). WhatIf and Confirm apply to the
    optional local CSV write, not to sign-in or Graph reads.

.PARAMETER TenantId
    Entra tenant GUID or verified DNS domain to sign in to. Omit to use the
    tenant of an existing Microsoft Graph session or the tenant selected during
    interactive sign-in. Required for certificate and client secret sign-in.
    With -AccessToken, the script stops if the token is not for this tenant.
    Use the GUID with a token that cannot read the tenant's verified domains.

.PARAMETER MyPartnerTenantId
    One or more GUIDs of your expected CSP partners, such as your managed service
    provider and a distributor. Separate them with commas; when using
    pwsh.exe -File, pass them as one comma-separated value without spaces. Omit
    to flag every service provider. Even an expected partner is flagged if its
    service-provider flag is unknown.

.PARAMETER CsvPath
    Optional file-system path for the same rows. The parent directory must
    already exist. An existing file is overwritten unless WhatIf or Confirm
    prevents the write. Use a quoted path if it contains spaces.

.PARAMETER SkipNameLookup
    Leave PartnerName blank. Avoids one Graph request per unique partner and
    does not request the CrossTenantInformation.ReadBasic.All scope.

.PARAMETER MaxRetries
    Maximum number of retries for throttled or temporarily unavailable Graph
    requests (HTTP 429, 503, 504). Valid range is 0 to 10; defaults to 3.

.PARAMETER ClientId
    Application (client) ID of the app registration. Required for certificate
    thumbprint, certificate and client secret sign-in. Can also be used with
    interactive or device code sign-in.

.PARAMETER CertificateThumbprint
    Thumbprint of a certificate in the current user's or local machine's
    certificate store, for app-only sign-in. Requires -ClientId and -TenantId.

.PARAMETER Certificate
    X509Certificate2 object with a private key, for app-only sign-in. Requires
    -ClientId and -TenantId.

.PARAMETER CertificatePath
    Path to a PFX certificate file with a private key, for app-only sign-in.
    Requires -ClientId and -TenantId. The certificate is disposed when the
    script finishes. Alias: -CertificateFilePath.

.PARAMETER CertificatePassword
    SecureString password for the PFX file in -CertificatePath. Omit for a PFX
    file without a password.

.PARAMETER CertificatePasswordEnvironmentVariable
    Name of an environment variable that holds the password for the PFX file in
    -CertificatePath.

.PARAMETER ClientSecret
    SecureString client secret for app-only sign-in. Requires -ClientId and
    -TenantId.

.PARAMETER ClientSecretEnvironmentVariable
    Name of an environment variable that holds the client secret for app-only
    sign-in. Requires -ClientId and -TenantId.

.PARAMETER ClientSecretCredential
    PSCredential whose user name is the application (client) ID and whose
    password is the client secret, for app-only sign-in. Requires -TenantId.

.PARAMETER AccessToken
    SecureString Microsoft Graph access token.

.PARAMETER UseDeviceCode
    Use device code flow for delegated sign-in. Alias: -UseDeviceAuthentication.

.PARAMETER UseDeviceAuthentication
    Alias for -UseDeviceCode.

.PARAMETER ForceReconnect
    Do not reuse an existing Microsoft Graph session; sign in again.

.PARAMETER Headless
    Run unattended without browser prompts or progress bars. Requires an
    existing Microsoft Graph session or non-interactive authentication
    (certificate, client secret or access token).

.EXAMPLE
    .\gdap-partner-check.ps1 -TenantId contoso.onmicrosoft.com -Verbose

    Review all service providers and show the Graph and processing steps.

.EXAMPLE
    .\gdap-partner-check.ps1 -MyPartnerTenantId 11111111-2222-4333-8444-555555555555 |
        Where-Object Flag -eq 'OUTLIER'

    Return only the rows that need review, excluding a known service provider
    when both check values are readable.

.EXAMPLE
    .\gdap-partner-check.ps1 -MyPartnerTenantId 11111111-2222-4333-8444-555555555555, 66666666-7777-4888-9999-000000000000

    Accept two expected partners and flag every other service provider.

.EXAMPLE
    .\gdap-partner-check.ps1 -Headless -TenantId contoso.onmicrosoft.com -ClientId 11111111-2222-3333-4444-555555555555 -CertificateThumbprint ABCDEF0123456789ABCDEF0123456789ABCDEF01 -SkipNameLookup -CsvPath '.\GDAP partners [review].csv' -WhatIf

    Run unattended with app-only certificate authentication, produce an ID-only
    report, and preview the CSV write without changing a file.

.EXAMPLE
    .\gdap-partner-check.ps1 -Headless -TenantId contoso.onmicrosoft.com -ClientId 11111111-2222-3333-4444-555555555555 -CertificatePath '.\app.pfx' -CertificatePasswordEnvironmentVariable APP_PFX_PASSWORD

    Run unattended with a PFX file whose password is read from an environment
    variable.

.INPUTS
    None. The script does not read pipeline input.

.OUTPUTS
    System.Management.Automation.PSCustomObject. One object per partner with
    PartnerName, PartnerTenantId, IsServiceProvider, IsMyPartnerTenant, Flag and
    ReviewedTenantId (the tenant whose partner entries were read).

.NOTES
    Version: 2.1.0
    Author: Robert Crane (CIAOPS)

    Requires Windows PowerShell 5.1 or PowerShell 7 and
    Microsoft.Graph.Authentication. No helper scripts are required.
    Install the module with Install-Module Microsoft.Graph.Authentication -Scope CurrentUser.
    Use a work or school account with a role such as Global Reader or Security
    Reader (or an app registration with Policy.Read.All and optionally
    CrossTenantInformation.ReadBasic.All for -Headless runs). Ask a tenant admin
    to consent to Policy.Read.All before use.
    If a matching Microsoft Graph session is already open and neither
    -ForceReconnect nor explicit app-only or token authentication is passed, the
    script reuses that session and leaves it connected when done. When -TenantId
    is a GUID it is compared with the session tenant ID. When -TenantId is a DNS
    domain, the session matches if the signed-in account ends with that domain or
    if the domain is a verified domain of the session tenant.

    When launched with pwsh.exe or powershell.exe -File, a completed report
    exits with 0 (even with outliers or name lookup warnings). A fatal error exits
    with 1. The information stream carries the summary; use
    -InformationAction SilentlyContinue to hide it.

    Changes in 2.1.0:
      - The -UseDeviceCode sign-in prompt goes to the console instead of the
        object stream, so capturing or piping the report no longer hides it.
      - -AccessToken with -TenantId now stops if the token is for another tenant.
      - -MyPartnerTenantId accepts several expected partners.
      - Each row, and the summary, identifies the reviewed tenant.

    Changes in 2.0.1:
      - Fixed -UseDeviceCode so Connect-MgGraph is not piped to Out-Null,
        ensuring the Microsoft device-login URL and code are displayed.

    Changes in 2.0:
      - Standalone: no external helper scripts are required. Connection, retry
        and paging are handled by built-in functions, and the connection profile
        parameters were removed.
      - Session reuse now matches a DNS domain -TenantId against the signed-in
        account or the tenant's verified domains, instead of comparing it with
        the session tenant GUID.
      - Disconnects only a session that this script opened.
      - -Headless without an existing session or non-interactive authentication
        stops with a clear error instead of prompting.
      - The summary counts rows without a readable tenant ID separately from
        name lookups skipped by -SkipNameLookup.
      - Comment-based help moved above the requirements statements, with version, author and the
        wiki link.

.LINK
    https://github.com/directorcia/Office365/wiki/GDAP-Partner-Check
#>

#Requires -Version 5.1
#Requires -Modules Microsoft.Graph.Authentication

# --- Parameters ---
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', 'CertificatePasswordEnvironmentVariable', Justification = 'The parameter is the name of an environment variable, not the PFX password.')]
[CmdletBinding(SupportsShouldProcess, PositionalBinding = $false)]
param(
    [ValidateNotNullOrEmpty()]
    [ValidateScript({
        $id = [guid]::Empty
        if ([guid]::TryParseExact($_, 'D', [ref]$id) -and $id -ne [guid]::Empty) { return $true }
        if ($_ -eq $_.Trim() -and $_.Contains('.') -and [uri]::CheckHostName($_) -eq 'Dns') { return $true }
        throw 'Specify a tenant GUID or a verified domain such as contoso.onmicrosoft.com.'
    })]
    [string]$TenantId,

    [ValidateScript({
        foreach ($value in $_ -split ',') {
            $id = [guid]::Empty
            if (-not [guid]::TryParse($value.Trim(), [ref]$id) -or $id -eq [guid]::Empty) {
                throw 'Specify the GUID of each expected CSP partner tenant, or omit this parameter.'
            }
        }
        return $true
    })]
    [string[]]$MyPartnerTenantId,

    [ValidateNotNullOrEmpty()]
    [ValidateScript({
        if ([string]::IsNullOrWhiteSpace($_)) { throw 'Specify a CSV file path, or omit this parameter.' }
        $provider = $null
        $drive = $null
        $filePath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($_, [ref]$provider, [ref]$drive)
        if ($provider.Name -ne 'FileSystem' -or (Test-Path -LiteralPath $_ -PathType Container)) {
            throw 'Specify a file path on the file system, not a directory or another PowerShell provider.'
        }
        $parentPath = Split-Path -Path $filePath -Parent
        if (-not (Test-Path -LiteralPath $parentPath -PathType Container)) {
            throw "CSV parent directory '$parentPath' does not exist. Create it or choose another path."
        }
        return $true
    })]
    [string]$CsvPath,

    [switch]$SkipNameLookup,

    [ValidateRange(0, 10)]
    [int]$MaxRetries = 3,

    [string]$ClientId,
    [string]$CertificateThumbprint,
    [System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate,
    [Alias('CertificateFilePath')]
    [string]$CertificatePath,
    [securestring]$CertificatePassword,
    [string]$CertificatePasswordEnvironmentVariable,
    [securestring]$ClientSecret,
    [string]$ClientSecretEnvironmentVariable,
    [pscredential]$ClientSecretCredential,
    [securestring]$AccessToken,
    [Alias('UseDeviceAuthentication')]
    [switch]$UseDeviceCode,
    [switch]$ForceReconnect,
    [switch]$Headless
)

# --- Configuration ---
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$partnersUri = 'v1.0/policies/crossTenantAccessPolicy/partners?$select=tenantId,isServiceProvider'
$progressActivity = 'Resolving cross-tenant partner names'
$expectedPartnerIds = @(foreach ($value in $MyPartnerTenantId) { foreach ($id in $value -split ',') { [guid]$id.Trim() } })
$scopes = @('Policy.Read.All')
if (-not $SkipNameLookup) { $scopes += 'CrossTenantInformation.ReadBasic.All' }
$retryableStatusCodes = @(429, 503, 504)
$supportsSkipHttpErrorCheck = (Get-Command -Name Invoke-MgGraphRequest -ErrorAction SilentlyContinue).Parameters.ContainsKey('SkipHttpErrorCheck')

# --- Helper functions ---
function Get-GraphErrorInfo {
    # Returns the HTTP status code and Retry-After value of a failed Graph request, if available.
    param([Parameter(Mandatory)][System.Management.Automation.ErrorRecord]$ErrorRecord)

    $status = $null
    $retryAfter = $null
    $exception = $ErrorRecord.Exception
    while ($null -ne $exception) {
        if ($null -eq $status -and $exception.PSObject.Properties['StatusCode'] -and $null -ne $exception.StatusCode) {
            try { $status = [int]$exception.StatusCode } catch { $status = $null }
        }
        if ($exception.PSObject.Properties['Response'] -and $null -ne $exception.Response) {
            $response = $exception.Response
            if ($null -eq $status -and $response.PSObject.Properties['StatusCode']) {
                try { $status = [int]$response.StatusCode } catch { $status = $null }
            }
            if ($null -eq $retryAfter -and $response.PSObject.Properties['Headers'] -and $null -ne $response.Headers) {
                $values = $null
                try {
                    if ($response.Headers.TryGetValues('Retry-After', [ref]$values)) { $retryAfter = @($values)[0] }
                }
                catch { $retryAfter = $null }
            }
        }
        $exception = $exception.InnerException
    }
    if ($null -eq $status -and $ErrorRecord.Exception.Message -match '\b(429|503|504)\b') {
        $status = [int]$Matches[1]
    }
    [pscustomobject]@{ StatusCode = $status; RetryAfter = $retryAfter }
}

function Get-HeaderValue {
    param($Headers, [Parameter(Mandatory)][string]$Name)

    if ($null -eq $Headers) { return $null }
    if ($Headers -is [System.Collections.IDictionary]) {
        foreach ($key in $Headers.Keys) {
            if ([string]$key -ieq $Name) {
                $value = $Headers[$key]
                if ($value -is [System.Collections.IEnumerable] -and $value -isnot [string]) { return [string](@($value)[0]) }
                return [string]$value
            }
        }
        return $null
    }
    $values = $null
    try {
        if ($Headers.TryGetValues($Name, [ref]$values)) { return [string](@($values)[0]) }
    }
    catch { return $null }
    return $null
}

function Get-RetryDelaySecond {
    param($RetryAfter, [Parameter(Mandatory)][int]$Attempt)

    if (-not [string]::IsNullOrWhiteSpace([string]$RetryAfter)) {
        $seconds = 0
        if ([int]::TryParse(([string]$RetryAfter).Trim(), [ref]$seconds) -and $seconds -ge 0) {
            return [Math]::Min($seconds, 300)
        }
        $date = [datetimeoffset]::MinValue
        if ([datetimeoffset]::TryParse([string]$RetryAfter, [ref]$date)) {
            $delta = ($date - [datetimeoffset]::UtcNow).TotalSeconds
            if ($delta -gt 0) { return [Math]::Min([Math]::Ceiling($delta), 300) }
            return 0
        }
    }
    # Exponential backoff: 2, 4, 8, ... seconds, capped at 60.
    return [Math]::Min([Math]::Pow(2, $Attempt), 60)
}

function Invoke-GraphRequestWithRetry {
    <#
        Sends a GET request to Microsoft Graph and retries HTTP 429, 503 and 504,
        honouring Retry-After when present and otherwise using exponential backoff.
    #>
    param(
        [Parameter(Mandatory)][string]$Uri,
        [ValidateRange(0, 10)][int]$MaxRetries = 3
    )

    $attempt = 0
    while ($true) {
        $status = $null
        $retryAfter = $null
        $failure = $null
        $response = $null
        try {
            if ($supportsSkipHttpErrorCheck) {
                $statusCode = 0
                $responseHeaders = $null
                $response = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType HashTable -SkipHttpErrorCheck -StatusCodeVariable statusCode -ResponseHeadersVariable responseHeaders -ErrorAction Stop
                $status = [int]$statusCode
                if ($status -ge 400) {
                    $retryAfter = Get-HeaderValue -Headers $responseHeaders -Name 'Retry-After'
                    $failure = "Microsoft Graph returned HTTP $status."
                    if ($response -is [System.Collections.IDictionary] -and $response.Contains('error') -and
                        $response['error'] -is [System.Collections.IDictionary] -and $response['error'].Contains('message')) {
                        $failure += ' ' + [string]$response['error']['message']
                    }
                }
            }
            else {
                $response = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType HashTable -ErrorAction Stop
                $status = 200
            }
        }
        catch {
            $failure = $_.Exception.Message
            $info = Get-GraphErrorInfo -ErrorRecord $_
            $status = $info.StatusCode
            $retryAfter = $info.RetryAfter
            if ($null -eq $status -or $retryableStatusCodes -notcontains $status) { throw }
        }

        if ($null -eq $failure) { return $response }

        if ($retryableStatusCodes -notcontains $status -or $attempt -ge $MaxRetries) {
            throw [System.Net.Http.HttpRequestException]::new($failure)
        }
        $attempt++
        $delay = Get-RetryDelaySecond -RetryAfter $retryAfter -Attempt $attempt
        Write-Verbose "Microsoft Graph returned HTTP $status for '$Uri'. Retry $attempt of $MaxRetries in $delay second(s)."
        if ($delay -gt 0) { Start-Sleep -Seconds $delay }
    }
}

function ConvertTo-RelativeGraphUri {
    # Turns an absolute @odata.nextLink into a relative URI so sovereign cloud hosts are preserved.
    param([Parameter(Mandatory)][string]$Uri)

    if ($Uri -notmatch '^https?://') { return $Uri.TrimStart('/') }
    $parsed = [uri]$Uri
    $path = $parsed.AbsolutePath.TrimStart('/')
    return $path + $parsed.Query
}

function Invoke-GraphPagedRequest {
    # Follows @odata.nextLink and returns the combined items of the 'value' arrays.
    param(
        [Parameter(Mandatory)][string]$Uri,
        [ValidateRange(0, 10)][int]$MaxRetries = 3
    )

    $items = [System.Collections.Generic.List[object]]::new()
    $next = $Uri
    $pages = 0
    while (-not [string]::IsNullOrWhiteSpace($next)) {
        $page = Invoke-GraphRequestWithRetry -Uri $next -MaxRetries $MaxRetries
        $pages++
        if ($page -isnot [System.Collections.IDictionary] -or -not $page.Contains('value') -or
            $page['value'] -isnot [System.Collections.IList]) {
            throw 'Microsoft Graph returned a partner page without a value array.'
        }
        foreach ($item in $page['value']) { $items.Add($item) }
        $next = $null
        if ($page.Contains('@odata.nextLink') -and -not [string]::IsNullOrWhiteSpace([string]$page['@odata.nextLink'])) {
            $next = ConvertTo-RelativeGraphUri -Uri ([string]$page['@odata.nextLink'])
        }
        if ($pages -gt 10000) { throw 'Microsoft Graph paging did not finish after 10000 pages.' }
    }
    $items.ToArray()
}

function Get-EnvironmentSecret {
    param([Parameter(Mandatory)][string]$Name)

    $value = [Environment]::GetEnvironmentVariable($Name)
    if ([string]::IsNullOrEmpty($value)) {
        throw "Environment variable '$Name' is not set or is empty."
    }
    $secure = [securestring]::new()
    foreach ($character in $value.ToCharArray()) { $secure.AppendChar($character) }
    $secure.MakeReadOnly()
    return $secure
}

function Import-PfxCertificate {
    param(
        [Parameter(Mandatory)][string]$Path,
        [securestring]$Password
    )

    $resolved = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    if (-not (Test-Path -LiteralPath $resolved -PathType Leaf)) {
        throw "Certificate file '$Path' was not found."
    }
    $bytes = [System.IO.File]::ReadAllBytes($resolved)
    $flags = [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::EphemeralKeySet
    try {
        if ($null -ne $Password) {
            $certificate = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($bytes, $Password, $flags)
        }
        else {
            $certificate = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($bytes, [string]$null, $flags)
        }
    }
    catch {
        throw [System.InvalidOperationException]::new("Could not load the certificate from '$Path'. Check the file and its password. $($_.Exception.Message)", $_.Exception)
    }
    if (-not $certificate.HasPrivateKey) {
        $certificate.Dispose()
        throw "Certificate file '$Path' does not contain a private key."
    }
    return $certificate
}

function Test-GraphSessionTenant {
    # Returns $true when the existing session belongs to the requested tenant.
    param(
        [Parameter(Mandatory)]$Context,
        [string]$RequestedTenantId,
        [ValidateRange(0, 10)][int]$MaxRetries = 3,
        # A guest account's domain does not identify the tenant it is signed in to.
        [switch]$IgnoreAccount
    )

    if ([string]::IsNullOrWhiteSpace($RequestedTenantId)) { return $true }
    $requestedGuid = [guid]::Empty
    if ([guid]::TryParseExact($RequestedTenantId, 'D', [ref]$requestedGuid)) {
        $sessionGuid = [guid]::Empty
        return ([guid]::TryParse([string]$Context.TenantId, [ref]$sessionGuid) -and $sessionGuid -eq $requestedGuid)
    }

    $account = [string]$Context.Account
    if (-not $IgnoreAccount -and -not [string]::IsNullOrWhiteSpace($account) -and
        $account.EndsWith('@' + $RequestedTenantId, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $true
    }

    try {
        $organization = Invoke-GraphRequestWithRetry -Uri 'v1.0/organization?$select=id,verifiedDomains' -MaxRetries $MaxRetries
        if ($organization -is [System.Collections.IDictionary] -and $organization.Contains('value')) {
            foreach ($org in @($organization['value'])) {
                if ($org -isnot [System.Collections.IDictionary] -or -not $org.Contains('verifiedDomains')) { continue }
                foreach ($domain in @($org['verifiedDomains'])) {
                    if ($domain -is [System.Collections.IDictionary] -and $domain.Contains('name') -and
                        [string]$domain['name'] -ieq $RequestedTenantId) {
                        return $true
                    }
                }
            }
        }
        Write-Verbose "The Microsoft Graph session is not in tenant '$RequestedTenantId'."
    }
    catch {
        Write-Verbose "Could not confirm whether the Microsoft Graph session is in tenant '$RequestedTenantId': $($_.Exception.Message)"
    }
    return $false
}

function Get-PartnerName {
    param(
        [Parameter(Mandatory)][guid]$PartnerTenantId,
        [ValidateRange(0, 10)][int]$MaxRetries = 3
    )

    $uri = "v1.0/tenantRelationships/findTenantInformationByTenantId(tenantId='$PartnerTenantId')"
    $info = Invoke-GraphRequestWithRetry -Uri $uri -MaxRetries $MaxRetries
    if ($info -isnot [System.Collections.IDictionary] -or -not $info.Contains('displayName') -or
        $info['displayName'] -isnot [string] -or [string]::IsNullOrWhiteSpace($info['displayName'])) {
        throw 'Microsoft Graph did not return a display name for this tenant.'
    }
    return $info['displayName']
}

# --- Main logic ---
$openedSession = $false
$showProgress = $false
$loadedCertificate = $null
$nameLookupsSkipped = 0
$nameLookupsUnavailable = 0
$nameLookupsFailed = 0
$outlierCount = 0
$partnerNameCache = @{}
$results = @()
try {
    # Validate the authentication options.
    $certificateOptions = @('CertificateThumbprint', 'Certificate', 'CertificatePath') | Where-Object { $PSBoundParameters.ContainsKey($_) }
    $secretOptions = @('ClientSecret', 'ClientSecretEnvironmentVariable', 'ClientSecretCredential') | Where-Object { $PSBoundParameters.ContainsKey($_) }
    $authMethods = @()
    if (@($certificateOptions).Count -gt 0) { $authMethods += 'certificate' }
    if (@($secretOptions).Count -gt 0) { $authMethods += 'client secret' }
    if ($PSBoundParameters.ContainsKey('AccessToken')) { $authMethods += 'access token' }
    if ($UseDeviceCode) { $authMethods += 'device code' }
    if (@($certificateOptions).Count -gt 1) {
        throw 'Specify only one of -CertificateThumbprint, -Certificate and -CertificatePath.'
    }
    if (@($secretOptions).Count -gt 1) {
        throw 'Specify only one of -ClientSecret, -ClientSecretEnvironmentVariable and -ClientSecretCredential.'
    }
    if ($authMethods.Count -gt 1) {
        throw "Specify only one authentication method. Received: $($authMethods -join ', ')."
    }
    if (($PSBoundParameters.ContainsKey('CertificatePassword') -or $PSBoundParameters.ContainsKey('CertificatePasswordEnvironmentVariable')) -and
        -not $PSBoundParameters.ContainsKey('CertificatePath')) {
        throw '-CertificatePassword and -CertificatePasswordEnvironmentVariable can only be used with -CertificatePath.'
    }
    if ($PSBoundParameters.ContainsKey('CertificatePassword') -and $PSBoundParameters.ContainsKey('CertificatePasswordEnvironmentVariable')) {
        throw 'Specify only one of -CertificatePassword and -CertificatePasswordEnvironmentVariable.'
    }
    $usesAppOnlyAuth = @($certificateOptions).Count -gt 0 -or @($secretOptions).Count -gt 0
    $usesExplicitAuth = $usesAppOnlyAuth -or $PSBoundParameters.ContainsKey('AccessToken')
    if ($usesAppOnlyAuth) {
        if ([string]::IsNullOrWhiteSpace($TenantId)) {
            throw 'Certificate and client secret sign-in require -TenantId.'
        }
        if (-not $PSBoundParameters.ContainsKey('ClientSecretCredential') -and [string]::IsNullOrWhiteSpace($ClientId)) {
            throw 'Certificate and client secret sign-in require -ClientId.'
        }
    }

    $existingContext = $null
    try {
        $existingContext = Get-MgContext -ErrorAction SilentlyContinue
    }
    catch {
        $existingContext = $null
    }

    $reuseExistingSession = $false
    if ($null -ne $existingContext -and -not [string]::IsNullOrWhiteSpace([string]$existingContext.TenantId) -and
        -not $usesExplicitAuth -and -not $ForceReconnect) {
        $existingScopes = @($existingContext.Scopes)
        $isAppOnlySession = $existingContext.PSObject.Properties['AuthType'] -and [string]$existingContext.AuthType -eq 'AppOnly'
        $hasAllScopes = $true
        if (-not $isAppOnlySession) {
            foreach ($scope in $scopes) {
                if ($existingScopes -notcontains $scope) {
                    $hasAllScopes = $false
                    break
                }
            }
        }
        if ($hasAllScopes -and (Test-GraphSessionTenant -Context $existingContext -RequestedTenantId $TenantId -MaxRetries $MaxRetries)) {
            $reuseExistingSession = $true
        }
    }

    if ($reuseExistingSession) {
        $context = $existingContext
        Write-Verbose "Reusing the existing Microsoft Graph session for tenant '$($context.TenantId)'."
    }
    else {
        if ($Headless -and -not $usesExplicitAuth) {
            throw 'Headless mode needs an existing Microsoft Graph session with the required scopes, or non-interactive authentication (-CertificateThumbprint, -Certificate, -CertificatePath, -ClientSecret, -ClientSecretEnvironmentVariable, -ClientSecretCredential or -AccessToken).'
        }

        $connectParameters = @{ NoWelcome = $true; ErrorAction = 'Stop' }
        if (-not [string]::IsNullOrWhiteSpace($TenantId)) { $connectParameters['TenantId'] = $TenantId }
        if (-not [string]::IsNullOrWhiteSpace($ClientId)) { $connectParameters['ClientId'] = $ClientId }

        if ($PSBoundParameters.ContainsKey('AccessToken')) {
            $connectParameters.Remove('TenantId')
            $connectParameters.Remove('ClientId')
            $connectParameters['AccessToken'] = $AccessToken
        }
        elseif (@($certificateOptions).Count -gt 0) {
            if ($PSBoundParameters.ContainsKey('CertificateThumbprint')) {
                $connectParameters['CertificateThumbprint'] = $CertificateThumbprint
            }
            elseif ($PSBoundParameters.ContainsKey('Certificate')) {
                $connectParameters['Certificate'] = $Certificate
            }
            else {
                $pfxPassword = $null
                if ($PSBoundParameters.ContainsKey('CertificatePassword')) { $pfxPassword = $CertificatePassword }
                elseif ($PSBoundParameters.ContainsKey('CertificatePasswordEnvironmentVariable')) {
                    $pfxPassword = Get-EnvironmentSecret -Name $CertificatePasswordEnvironmentVariable
                }
                $loadedCertificate = Import-PfxCertificate -Path $CertificatePath -Password $pfxPassword
                $connectParameters['Certificate'] = $loadedCertificate
            }
        }
        elseif (@($secretOptions).Count -gt 0) {
            if ($PSBoundParameters.ContainsKey('ClientSecretCredential')) {
                $connectParameters.Remove('ClientId')
                $connectParameters['ClientSecretCredential'] = $ClientSecretCredential
            }
            else {
                $secret = if ($PSBoundParameters.ContainsKey('ClientSecret')) { $ClientSecret } else { Get-EnvironmentSecret -Name $ClientSecretEnvironmentVariable }
                $connectParameters.Remove('ClientId')
                $connectParameters['ClientSecretCredential'] = [pscredential]::new($ClientId, $secret)
            }
        }
        else {
            $connectParameters['Scopes'] = $scopes
            if ($UseDeviceCode) { $connectParameters['UseDeviceCode'] = $true }
        }

        Write-Verbose 'Connecting to Microsoft Graph.'
        try {
            if ($UseDeviceCode) {
                # The sign-in prompt is pipeline output; show it without adding it to the report.
                Connect-MgGraph @connectParameters | Out-Host
            }
            else {
                Connect-MgGraph @connectParameters | Out-Null
            }
            $openedSession = $true
            $context = Get-MgContext
            if ($null -eq $context -or [string]::IsNullOrWhiteSpace([string]$context.TenantId)) {
                throw 'Microsoft Graph did not return a signed-in tenant.'
            }
        }
        catch {
            throw [InvalidOperationException]::new("Microsoft Graph sign-in failed. Check the tenant and sign-in permissions: $($_.Exception.Message)", $_.Exception)
        }

        # A token fixes the tenant, so -TenantId cannot be passed to Connect-MgGraph.
        if ($PSBoundParameters.ContainsKey('AccessToken') -and
            -not (Test-GraphSessionTenant -Context $context -RequestedTenantId $TenantId -MaxRetries $MaxRetries -IgnoreAccount)) {
            throw "Could not confirm that the access token is for tenant '$TenantId' (token tenant: '$($context.TenantId)'). Use a token for that tenant, or specify -TenantId as the tenant GUID."
        }
    }

    Write-Verbose "Reading cross-tenant partner entries from tenant '$($context.TenantId)'."
    try {
        $partners = @(Invoke-GraphPagedRequest -Uri $partnersUri -MaxRetries $MaxRetries)
    }
    catch {
        throw [InvalidOperationException]::new("Could not read partner entries for tenant '$($context.TenantId)'. Verify the account's Entra role and Policy.Read.All consent. $($_.Exception.Message)", $_.Exception)
    }

    $showProgress = -not $Headless -and -not $SkipNameLookup -and $partners.Count -gt 1
    $processed = 0
    $rows = foreach ($entry in $partners) {
        $processed++
        if ($showProgress) {
            Write-Progress -Activity $progressActivity -Status "Partner $processed of $($partners.Count)" -PercentComplete (100 * $processed / $partners.Count)
        }

        $partnerId = ''
        $serviceProvider = $null
        if ($entry -is [System.Collections.IDictionary]) {
            $partnerId = [string]$entry['tenantId']
            $serviceProvider = $entry['isServiceProvider']
        }
        $parsedId = [guid]::Empty
        $hasPartnerId = [guid]::TryParseExact($partnerId, 'D', [ref]$parsedId) -and $parsedId -ne [guid]::Empty
        $hasServiceProvider = $serviceProvider -is [bool]
        $isServiceProvider = if ($hasServiceProvider) { $serviceProvider } else { 'Unknown' }
        $isMyPartner = if ($hasPartnerId) { $expectedPartnerIds -contains $parsedId } else { 'Unknown' }

        $flag = ''
        if (-not $hasPartnerId -or -not $hasServiceProvider -or ($serviceProvider -and -not $isMyPartner)) {
            $flag = 'OUTLIER'
            $outlierCount++
        }

        $partnerName = ''
        if (-not $hasPartnerId) {
            $nameLookupsUnavailable++
        }
        elseif ($SkipNameLookup) {
            $nameLookupsSkipped++
        }
        else {
            $cacheKey = $parsedId.ToString('D')
            if ($partnerNameCache.ContainsKey($cacheKey)) {
                $partnerName = $partnerNameCache[$cacheKey]
            }
            else {
                try {
                    $partnerName = Get-PartnerName -PartnerTenantId $parsedId -MaxRetries $MaxRetries
                    $partnerNameCache[$cacheKey] = $partnerName
                }
                catch {
                    $nameLookupsFailed++
                    $partnerName = '(name lookup failed)'
                    Write-Warning "Could not resolve the name of partner '$partnerId'. Verify CrossTenantInformation.ReadBasic.All consent and the partner tenant ID. $($_.Exception.Message)"
                }
            }
        }

        [pscustomobject]@{
            PartnerName       = $partnerName
            PartnerTenantId   = $partnerId
            IsServiceProvider = $isServiceProvider
            IsMyPartnerTenant = $isMyPartner
            Flag              = $flag
            ReviewedTenantId  = [string]$context.TenantId
        }
    }

    $results = @($rows | Sort-Object -Property @{ Expression = 'Flag'; Descending = $true }, PartnerName, PartnerTenantId)
    if ($CsvPath -and $PSCmdlet.ShouldProcess($CsvPath, 'Write or overwrite the partner report CSV')) {
        try {
            $results | Export-Csv -LiteralPath $CsvPath -NoTypeInformation -Encoding UTF8 -Confirm:$false
            Write-Verbose "Saved the partner report to '$CsvPath'."
        }
        catch {
            throw [InvalidOperationException]::new("Could not write the partner report to '$CsvPath'. Check permissions and whether another program has the file open. $($_.Exception.Message)", $_.Exception)
        }
    }
}
finally {
    # --- Cleanup ---
    if ($showProgress) { Write-Progress -Activity $progressActivity -Completed }
    if ($openedSession) {
        try { Disconnect-MgGraph -ErrorAction Stop | Out-Null }
        catch { Write-Verbose "Could not disconnect Microsoft Graph: $($_.Exception.Message)" }
    }
    if ($null -ne $loadedCertificate) { $loadedCertificate.Dispose() }
}

$results
if ($outlierCount -gt 0) {
    Write-Warning 'Verify outliers in Microsoft 365 admin center > Settings > Partner relationships.'
}
$summary = 'Processed {0} partner entries in tenant {5}: {1} outlier(s); name lookups skipped: {2}, failed: {3}; rows without a readable tenant ID: {4}.' -f $results.Count, $outlierCount, $nameLookupsSkipped, $nameLookupsFailed, $nameLookupsUnavailable, $context.TenantId
# Keep the summary visible by default without putting it into the object stream.
$summaryAction = if ($PSBoundParameters.ContainsKey('InformationAction')) { $InformationPreference } else { 'Continue' }
Write-Information -MessageData $summary -InformationAction $summaryAction
