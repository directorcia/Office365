<#
.SYNOPSIS
    Audits cross-tenant service providers across an MSP's customer tenants.

.DESCRIPTION
    Multi-tenant companion to gdap-partner-check.ps1. Signs in to the partner
    (MSP) tenant, builds a customer list from Microsoft Graph, then reads each
    customer tenant's cross-tenant access policy partners and flags unexpected
    Cloud Solution Provider (CSP) configurations for review.

    Customer list:
      GET /v1.0/tenantRelationships/delegatedAdminCustomers
      (DelegatedAdminRelationship.Read.All), following every page.
      -ActiveGdapOnly keeps customers that also have a delegated admin
      relationship whose status is active
      (GET /v1.0/tenantRelationships/delegatedAdminRelationships).
      -TenantIds and -TenantCsvPath (CSV with a TenantId column) restrict the
      list. A requested tenant that is not in the Graph customer list is
      recorded as failed so it does not drop out silently.

    Sign-in modes:
      a. Delegated through GDAP. One partner technician sign-in to the partner
         tenant, then a Microsoft Graph token for each customer tenant.
         The script obtains that token with Connect-MgGraph -TenantId
         <customerTenantId>. Microsoft Authentication Library (MSAL) uses the
         technician's partner-tenant session and the GDAP role assignment to
         request a token whose audience is Microsoft Graph and whose tenant is
         the customer. A partner-tenant token cannot read a customer's
         cross-tenant access policy. Limits: the technician needs Security
         Reader or Global Reader in the customer tenant through GDAP; each
         Connect-MgGraph -TenantId replaces the current Graph context;
         Conditional Access or MFA in a customer tenant can prompt or block;
         device code is a poor fit because a tenant switch can require another
         code; the delegated flow is interactive and is not suitable for
         unattended Azure Automation.
      b. App-only. A multi-tenant app with the Policy.Read.All application
         permission, consented in the partner tenant and in each customer
         tenant, signing in with a certificate (-ClientId and
         -CertificateThumbprint, -Certificate, or -CertificatePath). Suitable
         for unattended Azure Automation. App-only access is independent of
         GDAP.

    Per customer tenant the script reuses the gdap-partner-check.ps1 rules:
      GET /v1.0/policies/crossTenantAccessPolicy/partners
      A row is flagged OUTLIER if isServiceProvider is true and the partner
      tenant ID is not one of -MyPartnerTenantId, or if the tenant ID or
      service-provider flag could not be read. Partner names are resolved with
      GET /v1.0/tenantRelationships/findTenantInformationByTenantId unless
      -SkipNameLookup is used.

    Output:
      Pipeline objects and, with -CsvPath, one CSV with columns CustomerName,
      CustomerTenantId, PartnerName, PartnerTenantId, IsServiceProvider,
      IsMyPartnerTenant, Flag, sorted with outliers first. When -IncludeAuditLog
      or -IncludeSignIns is used, extra evidence columns are appended.
      A separate CSV of unreachable or failed tenants records the reason
      (consent missing, no GDAP role, throttled, and similar) so none drop out
      silently. A console summary is written at the end.

    Optional evidence:
      -IncludeAuditLog searches directory audit logs for the
      "Add partner to company" activity.
      -IncludeSignIns looks for sign-ins whose crossTenantAccessType is
      serviceProvider over -Days (default 30).
      Both need AuditLog.Read.All. Sign-in logs need Microsoft Entra ID P1
      (or equivalent) in the customer tenant. A missing licence or permission
      is recorded on the row; the tenant is not treated as clean.

    The script is strictly read-only against Microsoft Graph (GET only).
    HTTP 429, 503 and 504 are retried with exponential backoff, honouring
    Retry-After. Progress is written with Write-Progress and concise console
    lines. Designed for hundreds of customer tenants.

    Caveat: isServiceProvider identifies a CSP configuration. It does not show
    whether a relationship is reseller, DAP or GDAP, what roles it has, or when
    it expires. Confirm flagged tenants in Microsoft 365 admin centre >
    Settings > Partner relationships. There is no supported public API for the
    Other partner relationships list.

.PARAMETER PartnerTenantId
    Partner (MSP) tenant GUID or verified DNS domain. The script signs in here
    first to read the delegated admin customer list. Required.

.PARAMETER MyPartnerTenantId
    One or more GUIDs of expected CSP partners, such as this MSP and a
    distributor. Separate them with commas. When omitted, -PartnerTenantId is
    used if it is a GUID; otherwise every service provider is flagged. Even an
    expected partner is flagged if its service-provider flag is unknown.

.PARAMETER TenantIds
    Restrict the customer list to these tenant GUIDs. Combined with
    -TenantCsvPath when both are supplied (union of the two lists).

.PARAMETER TenantCsvPath
    CSV file with a TenantId column (optional CustomerName or DisplayName).
    Restricts the customer list. The parent directory must already exist.

.PARAMETER ActiveGdapOnly
    Keep only customers that have at least one delegated admin relationship
    whose status is active.

.PARAMETER CsvPath
    File-system path for the partner report CSV. The parent directory must
    already exist. An existing file is overwritten unless WhatIf or Confirm
    prevents the write.

.PARAMETER FailedCsvPath
    File-system path for the failed-tenant CSV. When omitted and -CsvPath is
    set, the script writes <CsvPath name>-failed.csv beside the report.

.PARAMETER SkipNameLookup
    Leave PartnerName blank. Avoids one Graph request per unique partner and
    does not request CrossTenantInformation.ReadBasic.All.

.PARAMETER IncludeAuditLog
    Search each reachable customer tenant's directory audit logs for
    "Add partner to company". Requires AuditLog.Read.All.

.PARAMETER IncludeSignIns
    Search each reachable customer tenant's sign-in logs for
    crossTenantAccessType serviceProvider. Requires AuditLog.Read.All and
    Microsoft Entra ID P1 (or equivalent) in that tenant.

.PARAMETER Days
    Look-back window in days for -IncludeAuditLog and -IncludeSignIns.
    Valid range is 1 to 30; defaults to 30.

.PARAMETER MaxRetries
    Maximum retries for throttled or temporarily unavailable Graph requests
    (HTTP 429, 503, 504). Valid range is 0 to 10; defaults to 5.

.PARAMETER ClientId
    Application (client) ID of the multi-tenant app registration. Required for
    certificate and client secret sign-in. Can also be used with interactive
    or device code sign-in.

.PARAMETER CertificateThumbprint
    Thumbprint of a certificate in the current user's or local machine's
    certificate store, for app-only sign-in. Requires -ClientId.

.PARAMETER Certificate
    X509Certificate2 object with a private key, for app-only sign-in.
    Requires -ClientId.

.PARAMETER CertificatePath
    Path to a PFX certificate file with a private key, for app-only sign-in.
    Requires -ClientId. The certificate is disposed when the script finishes.
    Alias: -CertificateFilePath.

.PARAMETER CertificatePassword
    SecureString password for the PFX file in -CertificatePath. Omit for a PFX
    file without a password.

.PARAMETER CertificatePasswordEnvironmentVariable
    Name of an environment variable that holds the password for the PFX file in
    -CertificatePath.

.PARAMETER ClientSecret
    SecureString client secret for app-only sign-in. Requires -ClientId.
    Prefer a certificate for unattended runs.

.PARAMETER ClientSecretEnvironmentVariable
    Name of an environment variable that holds the client secret for app-only
    sign-in. Requires -ClientId.

.PARAMETER ClientSecretCredential
    PSCredential whose user name is the application (client) ID and whose
    password is the client secret, for app-only sign-in.

.PARAMETER UseDeviceCode
    Use device code flow for the initial delegated partner sign-in. Alias:
    -UseDeviceAuthentication. Tenant switches may still prompt.

.PARAMETER UseDeviceAuthentication
    Alias for -UseDeviceCode.

.PARAMETER ForceReconnect
    Do not reuse an existing Microsoft Graph session; sign in again.

.PARAMETER Headless
    Run unattended without browser prompts or progress bars. Requires
    non-interactive authentication (certificate or client secret) or an
    existing Microsoft Graph session.

.EXAMPLE
    .\gdap-partner-check-msp.ps1 -PartnerTenantId 11111111-2222-4333-8444-555555555555

    Delegated GDAP sweep of every delegated admin customer, flagging service
    providers other than the partner tenant.

.EXAMPLE
    .\gdap-partner-check-msp.ps1 -PartnerTenantId partner.onmicrosoft.com -ActiveGdapOnly -TenantCsvPath .\customers.csv -CsvPath .\msp-partners.csv

    Limit the sweep to CSV tenants that still have an active GDAP relationship
    and write the report plus a failed-tenant CSV.

.EXAMPLE
    .\gdap-partner-check-msp.ps1 -Headless -PartnerTenantId 11111111-2222-4333-8444-555555555555 -ClientId 99999999-8888-4777-8666-555555555555 -CertificateThumbprint ABCDEF0123456789ABCDEF0123456789ABCDEF01 -IncludeAuditLog -IncludeSignIns -Days 30 -CsvPath .\msp-partners.csv

    Unattended app-only certificate run, including audit and sign-in evidence.

.EXAMPLE
    .\gdap-partner-check-msp.ps1 -Headless -PartnerTenantId 11111111-2222-4333-8444-555555555555 -ClientId 99999999-8888-4777-8666-555555555555 -CertificatePath .\app.pfx -CertificatePasswordEnvironmentVariable APP_PFX_PASSWORD -CsvPath .\msp-partners.csv

    Unattended run with a PFX file whose password is read from an environment
    variable.

.INPUTS
    None. The script does not read pipeline input.

.OUTPUTS
    System.Management.Automation.PSCustomObject. One object per partner per
    reachable customer with CustomerName, CustomerTenantId, PartnerName,
    PartnerTenantId, IsServiceProvider, IsMyPartnerTenant and Flag.

.NOTES
    Version: 1.0.0
    Author: Robert Crane (CIAOPS)

    Requires Windows PowerShell 5.1 or PowerShell 7 and
    Microsoft.Graph.Authentication.
    Install the module with Install-Module Microsoft.Graph.Authentication -Scope CurrentUser.

    Delegated GDAP: the technician needs DelegatedAdminRelationship.Read.All in
    the partner tenant, and Security Reader or Global Reader in each customer
    tenant through GDAP, plus consent for Policy.Read.All (and
    CrossTenantInformation.ReadBasic.All unless -SkipNameLookup, and
    AuditLog.Read.All when -IncludeAuditLog or -IncludeSignIns is used).

    App-only: the multi-tenant app needs DelegatedAdminRelationship.Read.All
    (application) consented in the partner tenant, and Policy.Read.All
    (application) consented in each customer tenant. Add
    CrossTenantInformation.ReadBasic.All and AuditLog.Read.All when those
    features are used.

    Sign-in logs require Microsoft Entra ID P1 or P2 in the customer tenant.
    Directory audit retention is limited; a missing "Add partner to company"
    event does not prove that no partner was added.

    Graph requests are GET only. WhatIf and Confirm apply to the local CSV
    writes, not to sign-in or Graph reads.

    When launched with pwsh.exe or powershell.exe -File, a completed report
    exits with 0 even when outliers or failed tenants are present. A fatal
    error exits with 1.

    Changes in 1.0.0:
      - Initial MSP multi-tenant version of gdap-partner-check.ps1 2.1.0.
      - Customer list from delegatedAdminCustomers, optional active GDAP filter,
        -TenantIds and -TenantCsvPath scope limits.
      - Delegated GDAP and app-only certificate sign-in, per-tenant tokens,
        retry with Retry-After, failed-tenant CSV, optional audit and sign-in
        evidence.

.LINK
    https://github.com/directorcia/Office365/wiki/GDAP-Partner-Check-MSP

.LINK
    https://github.com/directorcia/Office365/wiki/GDAP-Partner-Check
#>

#Requires -Version 5.1
#Requires -Modules Microsoft.Graph.Authentication

# --- Parameters ---
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', 'CertificatePasswordEnvironmentVariable', Justification = 'The parameter is the name of an environment variable, not the PFX password.')]
[CmdletBinding(SupportsShouldProcess, PositionalBinding = $false)]
param(
    [Parameter(Mandatory)]
    [ValidateNotNullOrEmpty()]
    [ValidateScript({
        $id = [guid]::Empty
        if ([guid]::TryParseExact($_, 'D', [ref]$id) -and $id -ne [guid]::Empty) { return $true }
        if ($_ -eq $_.Trim() -and $_.Contains('.') -and [uri]::CheckHostName($_) -eq 'Dns') { return $true }
        throw 'Specify the partner tenant as a GUID or a verified domain such as partner.onmicrosoft.com.'
    })]
    [string]$PartnerTenantId,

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

    [ValidateScript({
        foreach ($value in $_) {
            $id = [guid]::Empty
            if (-not [guid]::TryParseExact(([string]$value).Trim(), 'D', [ref]$id) -or $id -eq [guid]::Empty) {
                throw 'Specify each -TenantIds value as a tenant GUID.'
            }
        }
        return $true
    })]
    [string[]]$TenantIds,

    [ValidateNotNullOrEmpty()]
    [ValidateScript({
        if ([string]::IsNullOrWhiteSpace($_)) { throw 'Specify a CSV file path, or omit this parameter.' }
        $provider = $null
        $drive = $null
        $filePath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($_, [ref]$provider, [ref]$drive)
        if ($provider.Name -ne 'FileSystem' -or (Test-Path -LiteralPath $_ -PathType Container)) {
            throw 'Specify a file path on the file system, not a directory or another PowerShell provider.'
        }
        if (-not (Test-Path -LiteralPath $filePath -PathType Leaf)) {
            throw "Tenant CSV '$filePath' was not found."
        }
        return $true
    })]
    [string]$TenantCsvPath,

    [switch]$ActiveGdapOnly,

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
    [string]$FailedCsvPath,

    [switch]$SkipNameLookup,
    [switch]$IncludeAuditLog,
    [switch]$IncludeSignIns,

    [ValidateRange(1, 30)]
    [int]$Days = 30,

    [ValidateRange(0, 10)]
    [int]$MaxRetries = 5,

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
    [Alias('UseDeviceAuthentication')]
    [switch]$UseDeviceCode,
    [switch]$ForceReconnect,
    [switch]$Headless
)

# --- Configuration ---
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$partnersUri = 'v1.0/policies/crossTenantAccessPolicy/partners?$select=tenantId,isServiceProvider'
$customersUri = 'v1.0/tenantRelationships/delegatedAdminCustomers?$select=id,tenantId,displayName'
$relationshipsUri = 'v1.0/tenantRelationships/delegatedAdminRelationships?$select=id,status,customer,displayName'
$progressActivity = 'Auditing customer tenant partner relationships'
$retryableStatusCodes = @(429, 503, 504)
$supportsSkipHttpErrorCheck = $false
$invokeCommand = Get-Command -Name Invoke-MgGraphRequest -ErrorAction SilentlyContinue
if ($null -ne $invokeCommand -and $invokeCommand.Parameters.ContainsKey('SkipHttpErrorCheck')) {
    $supportsSkipHttpErrorCheck = $true
}

$partnerScopes = @('DelegatedAdminRelationship.Read.All')
$customerScopes = @('Policy.Read.All')
if (-not $SkipNameLookup) { $customerScopes += 'CrossTenantInformation.ReadBasic.All' }
if ($IncludeAuditLog -or $IncludeSignIns) { $customerScopes += 'AuditLog.Read.All' }

$expectedPartnerIds = @()
if ($MyPartnerTenantId) {
    $expectedPartnerIds = @(foreach ($value in $MyPartnerTenantId) { foreach ($id in $value -split ',') { [guid]$id.Trim() } })
}
else {
    $partnerGuid = [guid]::Empty
    if ([guid]::TryParseExact($PartnerTenantId, 'D', [ref]$partnerGuid) -and $partnerGuid -ne [guid]::Empty) {
        $expectedPartnerIds = @($partnerGuid)
    }
}

# --- Helper functions ---
function Write-MspStatus {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Coloured interactive console output. Write-Host writes to the information stream (6) in PowerShell 5+, so it can still be captured or silenced.')]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Message,
        [ValidateSet('Info', 'Success', 'Warning', 'Error', 'Progress')]
        [string]$Level = 'Info'
    )

    if ($Headless -and $Level -eq 'Progress') { return }
    switch ($Level) {
        'Success' { Write-Host $Message -ForegroundColor Green }
        'Warning' { Write-Host $Message -ForegroundColor Yellow }
        'Error' { Write-Host $Message -ForegroundColor Red }
        'Progress' { Write-Host $Message -ForegroundColor Cyan }
        default { Write-Host $Message -ForegroundColor Gray }
    }
}

function Get-GraphProperty {
    param($Object, [Parameter(Mandatory)][string]$Name)

    if ($null -eq $Object) { return $null }
    if ($Object -is [System.Collections.IDictionary]) {
        if ($Object.Contains($Name)) { return $Object[$Name] }
        foreach ($key in $Object.Keys) {
            if ([string]$key -ieq $Name) { return $Object[$key] }
        }
        return $null
    }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -ne $property) { return $property.Value }
    return $null
}

function Get-GraphErrorInfo {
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
    return [Math]::Min([Math]::Pow(2, $Attempt), 60)
}

function Get-GraphFailureReason {
    param(
        [string]$Message,
        $StatusCode,
        [ValidateSet('PartnerSignIn', 'CustomerList', 'CustomerSignIn', 'PartnerPolicy', 'AuditLog', 'SignIns', 'NameLookup')]
        [string]$Stage,
        [switch]$AppOnly
    )

    $text = [string]$Message
    $status = $null
    if ($null -ne $StatusCode) { try { $status = [int]$StatusCode } catch { $status = $null } }

    if ($status -eq 429 -or $text -match '\b429\b|throttl') { return 'throttled' }
    if ($status -eq 503 -or $status -eq 504) { return 'temporarily unavailable' }
    if ($text -match 'premium|P1|P2|license|licence|Neither tenant is B2C') { return 'sign-in logs require Microsoft Entra ID P1' }
    if ($status -eq 401 -or $text -match 'unauthorized|invalid_grant|AADSTS|consent|Authorization_IdentityNotFound') {
        if ($AppOnly) { return 'consent missing' }
        if ($Stage -eq 'CustomerSignIn' -or $Stage -eq 'PartnerPolicy') { return 'no GDAP role or consent missing' }
        return 'consent missing'
    }
    if ($status -eq 403 -or $text -match 'forbidden|Insufficient privileges|Authorization_RequestDenied|Access denied') {
        if ($AppOnly) { return 'consent missing' }
        if ($Stage -eq 'CustomerSignIn' -or $Stage -eq 'PartnerPolicy') { return 'no GDAP role' }
        if ($Stage -eq 'AuditLog' -or $Stage -eq 'SignIns') { return 'AuditLog.Read.All missing or role insufficient' }
        return 'insufficient permission'
    }
    if ($status -eq 404) { return 'not found' }
    if ([string]::IsNullOrWhiteSpace($text)) { return 'request failed' }
    return $text
}

function Invoke-GraphRequestWithRetry {
    <#
        Sends a GET request to Microsoft Graph and retries HTTP 429, 503 and 504,
        honouring Retry-After when present and otherwise using exponential backoff.
    #>
    param(
        [Parameter(Mandatory)][string]$Uri,
        [ValidateRange(0, 10)][int]$MaxRetries = 5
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
            $exception = [System.Net.Http.HttpRequestException]::new($failure)
            if ($null -ne $status) {
                $exception | Add-Member -NotePropertyName StatusCode -NotePropertyValue $status -Force
            }
            throw $exception
        }
        $attempt++
        $delay = Get-RetryDelaySecond -RetryAfter $retryAfter -Attempt $attempt
        Write-Verbose "Microsoft Graph returned HTTP $status for '$Uri'. Retry $attempt of $MaxRetries in $delay second(s)."
        if ($delay -gt 0) { Start-Sleep -Seconds $delay }
    }
}

function ConvertTo-RelativeGraphUri {
    param([Parameter(Mandatory)][string]$Uri)

    if ($Uri -notmatch '^https?://') { return $Uri.TrimStart('/') }
    $parsed = [uri]$Uri
    $path = $parsed.AbsolutePath.TrimStart('/')
    return $path + $parsed.Query
}

function Invoke-GraphPagedRequest {
    param(
        [Parameter(Mandatory)][string]$Uri,
        [ValidateRange(0, 10)][int]$MaxRetries = 5
    )

    $items = [System.Collections.Generic.List[object]]::new()
    $next = $Uri
    $pages = 0
    while (-not [string]::IsNullOrWhiteSpace($next)) {
        $page = Invoke-GraphRequestWithRetry -Uri $next -MaxRetries $MaxRetries
        $pages++
        $value = Get-GraphProperty -Object $page -Name 'value'
        if ($null -eq $value) {
            throw 'Microsoft Graph returned a page without a value array.'
        }
        # A single-item page can unwrap to one object instead of a one-element list.
        $pageItems = @($value)
        foreach ($item in $pageItems) { $items.Add($item) }
        $next = $null
        $nextLink = Get-GraphProperty -Object $page -Name '@odata.nextLink'
        if (-not [string]::IsNullOrWhiteSpace([string]$nextLink)) {
            $next = ConvertTo-RelativeGraphUri -Uri ([string]$nextLink)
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

function Get-PartnerName {
    param(
        [Parameter(Mandatory)][guid]$PartnerTenantId,
        [ValidateRange(0, 10)][int]$MaxRetries = 5
    )

    $uri = "v1.0/tenantRelationships/findTenantInformationByTenantId(tenantId='$PartnerTenantId')"
    $info = Invoke-GraphRequestWithRetry -Uri $uri -MaxRetries $MaxRetries
    $displayName = Get-GraphProperty -Object $info -Name 'displayName'
    if ($displayName -isnot [string] -or [string]::IsNullOrWhiteSpace($displayName)) {
        throw 'Microsoft Graph did not return a display name for this tenant.'
    }
    return $displayName
}

function Get-RestrictedTenantScope {
    $ids = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $names = @{}
    if ($TenantIds) {
        foreach ($value in $TenantIds) {
            [void]$ids.Add(([guid]$value.Trim()).ToString('D'))
        }
    }
    if ($TenantCsvPath) {
        $rows = @(Import-Csv -LiteralPath $TenantCsvPath)
        if ($rows.Count -eq 0) { throw "Tenant CSV '$TenantCsvPath' contains no rows." }
        $columns = @($rows[0].PSObject.Properties.Name)
        $tenantColumn = @($columns | Where-Object { $_ -ieq 'TenantId' })
        if ($tenantColumn.Count -eq 0) { throw "Tenant CSV '$TenantCsvPath' must contain a TenantId column." }
        $nameColumn = @($columns | Where-Object { $_ -ieq 'CustomerName' -or $_ -ieq 'DisplayName' } | Select-Object -First 1)
        foreach ($row in $rows) {
            $raw = [string]$row.($tenantColumn[0])
            $parsed = [guid]::Empty
            if (-not [guid]::TryParseExact($raw.Trim(), 'D', [ref]$parsed) -or $parsed -eq [guid]::Empty) {
                throw "Tenant CSV '$TenantCsvPath' contains an invalid TenantId '$raw'."
            }
            $key = $parsed.ToString('D')
            [void]$ids.Add($key)
            if ($nameColumn.Count -gt 0) {
                $label = [string]$row.($nameColumn[0])
                if (-not [string]::IsNullOrWhiteSpace($label)) { $names[$key] = $label }
            }
        }
    }
    [pscustomobject]@{ Ids = $ids; Names = $names; HasFilter = ($ids.Count -gt 0) }
}

function Connect-MspGraphTenant {
    param(
        [Parameter(Mandatory)][string]$TenantId,
        [string[]]$Scopes,
        [switch]$Initial
    )

    $connectParameters = @{ NoWelcome = $true; ErrorAction = 'Stop'; TenantId = $TenantId }
    if (-not [string]::IsNullOrWhiteSpace($ClientId)) { $connectParameters['ClientId'] = $ClientId }

    if ($script:usesAppOnlyAuth) {
        if ($null -ne $script:loadedCertificate) {
            $connectParameters['Certificate'] = $script:loadedCertificate
        }
        elseif (-not [string]::IsNullOrWhiteSpace($CertificateThumbprint)) {
            $connectParameters['CertificateThumbprint'] = $CertificateThumbprint
        }
        elseif ($null -ne $script:loadedCertificate) {
            $connectParameters['Certificate'] = $script:loadedCertificate
        }
        elseif ($null -ne $script:clientSecretCredential) {
            $connectParameters.Remove('ClientId')
            $connectParameters['ClientSecretCredential'] = $script:clientSecretCredential
        }
    }
    else {
        $connectParameters['Scopes'] = $Scopes
        if ($Initial -and $UseDeviceCode) { $connectParameters['UseDeviceCode'] = $true }
    }

    if ($Initial -and $UseDeviceCode -and -not $script:usesAppOnlyAuth) {
        Connect-MgGraph @connectParameters | Out-Host
    }
    else {
        Connect-MgGraph @connectParameters | Out-Null
    }

    $context = Get-MgContext
    if ($null -eq $context -or [string]::IsNullOrWhiteSpace([string]$context.TenantId)) {
        throw 'Microsoft Graph did not return a signed-in tenant.'
    }
    return $context
}

function ConvertTo-PartnerRow {
    param(
        [Parameter(Mandatory)]$Entry,
        [Parameter(Mandatory)][string]$CustomerName,
        [Parameter(Mandatory)][string]$CustomerTenantId,
        [hashtable]$NameCache,
        [hashtable]$Evidence
    )

    $partnerId = [string](Get-GraphProperty -Object $Entry -Name 'tenantId')
    $serviceProvider = Get-GraphProperty -Object $Entry -Name 'isServiceProvider'
    $parsedId = [guid]::Empty
    $hasPartnerId = [guid]::TryParseExact($partnerId, 'D', [ref]$parsedId) -and $parsedId -ne [guid]::Empty
    $hasServiceProvider = $serviceProvider -is [bool]
    $isServiceProvider = if ($hasServiceProvider) { $serviceProvider } else { 'Unknown' }
    $isMyPartner = if ($hasPartnerId) { $expectedPartnerIds -contains $parsedId } else { 'Unknown' }

    $flag = ''
    if (-not $hasPartnerId -or -not $hasServiceProvider -or ($serviceProvider -and -not $isMyPartner)) {
        $flag = 'OUTLIER'
        $script:outlierCount++
    }

    $partnerName = ''
    if (-not $hasPartnerId) {
        $script:nameLookupsUnavailable++
    }
    elseif ($SkipNameLookup) {
        $script:nameLookupsSkipped++
    }
    else {
        $cacheKey = $parsedId.ToString('D')
        if ($NameCache.ContainsKey($cacheKey)) {
            $partnerName = $NameCache[$cacheKey]
        }
        else {
            try {
                $partnerName = Get-PartnerName -PartnerTenantId $parsedId -MaxRetries $MaxRetries
                $NameCache[$cacheKey] = $partnerName
            }
            catch {
                $script:nameLookupsFailed++
                $partnerName = '(name lookup failed)'
                Write-Warning "Could not resolve the name of partner '$partnerId'. Verify CrossTenantInformation.ReadBasic.All consent and the partner tenant ID. $($_.Exception.Message)"
            }
        }
    }

    $row = [ordered]@{
        CustomerName       = $CustomerName
        CustomerTenantId   = $CustomerTenantId
        PartnerName        = $partnerName
        PartnerTenantId    = $partnerId
        IsServiceProvider  = $isServiceProvider
        IsMyPartnerTenant  = $isMyPartner
        Flag               = $flag
    }
    if ($IncludeAuditLog) {
        $row['AddPartnerAuditCount'] = $Evidence.AddPartnerAuditCount
        $row['AddPartnerAuditLatestUtc'] = $Evidence.AddPartnerAuditLatestUtc
        $row['AddPartnerAuditStatus'] = $Evidence.AddPartnerAuditStatus
    }
    if ($IncludeSignIns) {
        $row['ServiceProviderSignInCount'] = $Evidence.ServiceProviderSignInCount
        $row['ServiceProviderHomeTenantIds'] = $Evidence.ServiceProviderHomeTenantIds
        $row['ServiceProviderSignInStatus'] = $Evidence.ServiceProviderSignInStatus
    }
    [pscustomobject]$row
}

function Get-CustomerEvidence {
    param([Parameter(Mandatory)][string]$CustomerTenantId)

    $evidence = @{
        AddPartnerAuditCount         = ''
        AddPartnerAuditLatestUtc     = ''
        AddPartnerAuditStatus        = ''
        ServiceProviderSignInCount   = ''
        ServiceProviderHomeTenantIds = ''
        ServiceProviderSignInStatus  = ''
    }
    $since = [datetime]::UtcNow.AddDays(-$Days).ToString('yyyy-MM-ddTHH:mm:ssZ')

    if ($IncludeAuditLog) {
        try {
            $filter = "activityDisplayName eq 'Add partner to company' and activityDateTime ge $since"
            $uri = 'v1.0/auditLogs/directoryAudits?$filter=' + [uri]::EscapeDataString($filter) + '&$select=activityDateTime,activityDisplayName,targetResources'
            $events = @(Invoke-GraphPagedRequest -Uri $uri -MaxRetries $MaxRetries)
            $evidence.AddPartnerAuditCount = $events.Count
            $latest = $null
            foreach ($auditRecord in $events) {
                $when = [string](Get-GraphProperty -Object $auditRecord -Name 'activityDateTime')
                if (-not [string]::IsNullOrWhiteSpace($when) -and ($null -eq $latest -or $when -gt $latest)) { $latest = $when }
            }
            $evidence.AddPartnerAuditLatestUtc = [string]$latest
            $evidence.AddPartnerAuditStatus = 'ok'
        }
        catch {
            $info = Get-GraphErrorInfo -ErrorRecord $_
            $evidence.AddPartnerAuditStatus = Get-GraphFailureReason -Message $_.Exception.Message -StatusCode $info.StatusCode -Stage AuditLog -AppOnly:$script:usesAppOnlyAuth
            Write-MspStatus -Level Warning -Message "Audit log unavailable for $CustomerTenantId : $($evidence.AddPartnerAuditStatus)"
        }
    }

    if ($IncludeSignIns) {
        try {
            $filter = "createdDateTime ge $since and crossTenantAccessType eq 'serviceProvider'"
            $uri = 'v1.0/auditLogs/signIns?$filter=' + [uri]::EscapeDataString($filter) + '&$select=createdDateTime,homeTenantId,crossTenantAccessType,userPrincipalName'
            $events = @(Invoke-GraphPagedRequest -Uri $uri -MaxRetries $MaxRetries)
            $homes = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            foreach ($signInRecord in $events) {
                $homeTenant = [string](Get-GraphProperty -Object $signInRecord -Name 'homeTenantId')
                if (-not [string]::IsNullOrWhiteSpace($homeTenant)) { [void]$homes.Add($homeTenant) }
            }
            $evidence.ServiceProviderSignInCount = $events.Count
            $evidence.ServiceProviderHomeTenantIds = (@($homes) | Sort-Object) -join ';'
            $evidence.ServiceProviderSignInStatus = 'ok'
        }
        catch {
            $info = Get-GraphErrorInfo -ErrorRecord $_
            $evidence.ServiceProviderSignInStatus = Get-GraphFailureReason -Message $_.Exception.Message -StatusCode $info.StatusCode -Stage SignIns -AppOnly:$script:usesAppOnlyAuth
            Write-MspStatus -Level Warning -Message "Sign-in logs unavailable for $CustomerTenantId : $($evidence.ServiceProviderSignInStatus)"
        }
    }

    return $evidence
}

function Add-FailedTenant {
    param(
        [string]$CustomerName,
        [string]$CustomerTenantId,
        [string]$Reason,
        [string]$Stage,
        $StatusCode
    )

    $script:failedTenants.Add([pscustomobject]@{
            CustomerName     = $CustomerName
            CustomerTenantId = $CustomerTenantId
            Reason           = $Reason
            Stage            = $Stage
            StatusCode       = $StatusCode
        })
}

# --- Main logic ---
$openedSession = $false
$showProgress = $false
$script:loadedCertificate = $null
$script:clientSecretCredential = $null
$script:usesAppOnlyAuth = $false
$script:nameLookupsSkipped = 0
$script:nameLookupsUnavailable = 0
$script:nameLookupsFailed = 0
$script:outlierCount = 0
$script:failedTenants = [System.Collections.Generic.List[object]]::new()
$partnerNameCache = @{}
$results = @()
$customersProcessed = 0
$customersReached = 0

try {
    $certificateOptions = @('CertificateThumbprint', 'Certificate', 'CertificatePath') | Where-Object { $PSBoundParameters.ContainsKey($_) }
    $secretOptions = @('ClientSecret', 'ClientSecretEnvironmentVariable', 'ClientSecretCredential') | Where-Object { $PSBoundParameters.ContainsKey($_) }
    $authMethods = @()
    if (@($certificateOptions).Count -gt 0) { $authMethods += 'certificate' }
    if (@($secretOptions).Count -gt 0) { $authMethods += 'client secret' }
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
    $script:usesAppOnlyAuth = @($certificateOptions).Count -gt 0 -or @($secretOptions).Count -gt 0
    if ($script:usesAppOnlyAuth -and -not $PSBoundParameters.ContainsKey('ClientSecretCredential') -and [string]::IsNullOrWhiteSpace($ClientId)) {
        throw 'Certificate and client secret sign-in require -ClientId.'
    }
    if ($Headless -and -not $script:usesAppOnlyAuth) {
        $existingHeadless = $null
        try { $existingHeadless = Get-MgContext -ErrorAction SilentlyContinue } catch { $existingHeadless = $null }
        if ($null -eq $existingHeadless -or [string]::IsNullOrWhiteSpace([string]$existingHeadless.TenantId)) {
            throw 'Headless mode needs an existing Microsoft Graph session or non-interactive authentication (-CertificateThumbprint, -Certificate, -CertificatePath, -ClientSecret, -ClientSecretEnvironmentVariable or -ClientSecretCredential). Delegated GDAP sign-in is interactive.'
        }
    }

    if ($PSBoundParameters.ContainsKey('CertificatePath')) {
        $pfxPassword = $null
        if ($PSBoundParameters.ContainsKey('CertificatePassword')) { $pfxPassword = $CertificatePassword }
        elseif ($PSBoundParameters.ContainsKey('CertificatePasswordEnvironmentVariable')) {
            $pfxPassword = Get-EnvironmentSecret -Name $CertificatePasswordEnvironmentVariable
        }
        $script:loadedCertificate = Import-PfxCertificate -Path $CertificatePath -Password $pfxPassword
    }
    elseif ($PSBoundParameters.ContainsKey('Certificate')) {
        $script:loadedCertificate = $Certificate
    }

    if (@($secretOptions).Count -gt 0) {
        if ($PSBoundParameters.ContainsKey('ClientSecretCredential')) {
            $script:clientSecretCredential = $ClientSecretCredential
        }
        else {
            $secret = if ($PSBoundParameters.ContainsKey('ClientSecret')) { $ClientSecret } else { Get-EnvironmentSecret -Name $ClientSecretEnvironmentVariable }
            $script:clientSecretCredential = [pscredential]::new($ClientId, $secret)
        }
    }

    $restrict = Get-RestrictedTenantScope

    if ($ForceReconnect) {
        try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { Write-Verbose $_.Exception.Message }
    }

    Write-MspStatus -Level Progress -Message "Connecting to partner tenant $PartnerTenantId."
    try {
        $null = Connect-MspGraphTenant -TenantId $PartnerTenantId -Scopes $partnerScopes -Initial
        $openedSession = $true
    }
    catch {
        throw [InvalidOperationException]::new("Microsoft Graph sign-in to the partner tenant failed. $($_.Exception.Message)", $_.Exception)
    }

    Write-MspStatus -Level Progress -Message 'Reading delegated admin customers from the partner tenant.'
    try {
        $customerItems = @(Invoke-GraphPagedRequest -Uri $customersUri -MaxRetries $MaxRetries)
    }
    catch {
        $info = Get-GraphErrorInfo -ErrorRecord $_
        $reason = Get-GraphFailureReason -Message $_.Exception.Message -StatusCode $info.StatusCode -Stage CustomerList -AppOnly:$script:usesAppOnlyAuth
        throw [InvalidOperationException]::new("Could not read delegated admin customers. Verify DelegatedAdminRelationship.Read.All consent in the partner tenant. $reason. $($_.Exception.Message)", $_.Exception)
    }

    $customers = [System.Collections.Generic.List[object]]::new()
    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($item in $customerItems) {
        $tenantId = [string](Get-GraphProperty -Object $item -Name 'tenantId')
        $parsed = [guid]::Empty
        if (-not [guid]::TryParseExact($tenantId, 'D', [ref]$parsed) -or $parsed -eq [guid]::Empty) { continue }
        $key = $parsed.ToString('D')
        $name = [string](Get-GraphProperty -Object $item -Name 'displayName')
        if ($restrict.Names.ContainsKey($key) -and [string]::IsNullOrWhiteSpace($name)) { $name = $restrict.Names[$key] }
        $customers.Add([pscustomobject]@{ TenantId = $key; DisplayName = $name })
        [void]$seen.Add($key)
    }

    if ($ActiveGdapOnly) {
        Write-MspStatus -Level Progress -Message 'Reading delegated admin relationships to keep active GDAP customers.'
        try {
            $relationships = @(Invoke-GraphPagedRequest -Uri $relationshipsUri -MaxRetries $MaxRetries)
        }
        catch {
            throw [InvalidOperationException]::new("Could not read delegated admin relationships. $($_.Exception.Message)", $_.Exception)
        }
        $activeIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($relationship in $relationships) {
            $status = [string](Get-GraphProperty -Object $relationship -Name 'status')
            if ($status -ine 'active') { continue }
            $customer = Get-GraphProperty -Object $relationship -Name 'customer'
            $relTenant = [string](Get-GraphProperty -Object $customer -Name 'tenantId')
            $parsed = [guid]::Empty
            if ([guid]::TryParseExact($relTenant, 'D', [ref]$parsed) -and $parsed -ne [guid]::Empty) {
                [void]$activeIds.Add($parsed.ToString('D'))
            }
        }
        $activeCustomers = [System.Collections.Generic.List[object]]::new()
        foreach ($customer in $customers) {
            if ($activeIds.Contains($customer.TenantId)) { $activeCustomers.Add($customer) }
        }
        $customers = $activeCustomers
    }

    if ($restrict.HasFilter) {
        foreach ($requested in $restrict.Ids) {
            if (-not $seen.Contains($requested)) {
                $label = ''
                if ($restrict.Names.ContainsKey($requested)) { $label = $restrict.Names[$requested] }
                Add-FailedTenant -CustomerName $label -CustomerTenantId $requested -Reason 'not in delegated admin customer list' -Stage CustomerList -StatusCode $null
            }
        }
        $scopedCustomers = [System.Collections.Generic.List[object]]::new()
        foreach ($customer in $customers) {
            if ($restrict.Ids.Contains($customer.TenantId)) { $scopedCustomers.Add($customer) }
        }
        $customers = $scopedCustomers
        if ($ActiveGdapOnly) {
            foreach ($requested in $restrict.Ids) {
                $stillPresent = @($customers | Where-Object { $_.TenantId -eq $requested }).Count -gt 0
                $alreadyFailed = @($script:failedTenants | Where-Object { $_.CustomerTenantId -eq $requested }).Count -gt 0
                if ($seen.Contains($requested) -and -not $stillPresent -and -not $alreadyFailed) {
                    $label = ''
                    $match = @($customerItems | Where-Object { [string](Get-GraphProperty -Object $_ -Name 'tenantId') -eq $requested })
                    if ($match.Count -gt 0) { $label = [string](Get-GraphProperty -Object $match[0] -Name 'displayName') }
                    Add-FailedTenant -CustomerName $label -CustomerTenantId $requested -Reason 'no active GDAP relationship' -Stage CustomerList -StatusCode $null
                }
            }
        }
    }

    Write-MspStatus -Level Info -Message ("Customer tenants to audit: {0}." -f $customers.Count)
    $showProgress = -not $Headless -and $customers.Count -gt 0
    $rows = [System.Collections.Generic.List[object]]::new()

    foreach ($customer in $customers) {
        $customersProcessed++
        $customerName = [string]$customer.DisplayName
        $customerTenantId = [string]$customer.TenantId
        if ($showProgress) {
            Write-Progress -Activity $progressActivity -Status "$customerName ($customerTenantId) - $customersProcessed of $($customers.Count)" -PercentComplete (100 * $customersProcessed / $customers.Count)
        }
        Write-MspStatus -Level Progress -Message ("[{0}/{1}] {2} ({3})" -f $customersProcessed, $customers.Count, $customerName, $customerTenantId)

        try {
            # Per-tenant token: Connect-MgGraph -TenantId asks MSAL for a Graph token
            # issued for this customer tenant. Delegated GDAP uses the technician's
            # partner session plus the GDAP role; app-only uses the consented app.
            $customerContext = Connect-MspGraphTenant -TenantId $customerTenantId -Scopes $customerScopes
            $sessionTenant = [guid]::Empty
            $expectedTenant = [guid]$customerTenantId
            if (-not [guid]::TryParse([string]$customerContext.TenantId, [ref]$sessionTenant) -or $sessionTenant -ne $expectedTenant) {
                throw "Signed-in tenant '$($customerContext.TenantId)' does not match customer '$customerTenantId'."
            }
        }
        catch {
            $info = Get-GraphErrorInfo -ErrorRecord $_
            $reason = Get-GraphFailureReason -Message $_.Exception.Message -StatusCode $info.StatusCode -Stage CustomerSignIn -AppOnly:$script:usesAppOnlyAuth
            Add-FailedTenant -CustomerName $customerName -CustomerTenantId $customerTenantId -Reason $reason -Stage CustomerSignIn -StatusCode $info.StatusCode
            Write-MspStatus -Level Warning -Message "Skipped $customerTenantId : $reason"
            continue
        }

        try {
            $partners = @(Invoke-GraphPagedRequest -Uri $partnersUri -MaxRetries $MaxRetries)
        }
        catch {
            $info = Get-GraphErrorInfo -ErrorRecord $_
            $reason = Get-GraphFailureReason -Message $_.Exception.Message -StatusCode $info.StatusCode -Stage PartnerPolicy -AppOnly:$script:usesAppOnlyAuth
            Add-FailedTenant -CustomerName $customerName -CustomerTenantId $customerTenantId -Reason $reason -Stage PartnerPolicy -StatusCode $info.StatusCode
            Write-MspStatus -Level Warning -Message "Could not read partners for $customerTenantId : $reason"
            continue
        }

        $customersReached++
        $evidence = Get-CustomerEvidence -CustomerTenantId $customerTenantId
        if ($partners.Count -eq 0) {
            Write-Verbose "Customer '$customerTenantId' returned no cross-tenant partner entries."
        }
        foreach ($entry in $partners) {
            $rows.Add((ConvertTo-PartnerRow -Entry $entry -CustomerName $customerName -CustomerTenantId $customerTenantId -NameCache $partnerNameCache -Evidence $evidence))
        }
    }

    $results = @($rows | Sort-Object -Property @{ Expression = 'Flag'; Descending = $true }, CustomerName, PartnerName, PartnerTenantId)

    $failedPath = $FailedCsvPath
    if ([string]::IsNullOrWhiteSpace($failedPath) -and -not [string]::IsNullOrWhiteSpace($CsvPath)) {
        $directory = Split-Path -Path $CsvPath -Parent
        $baseName = [System.IO.Path]::GetFileNameWithoutExtension($CsvPath)
        $failedPath = Join-Path $directory ($baseName + '-failed.csv')
    }

    if ($CsvPath -and $PSCmdlet.ShouldProcess($CsvPath, 'Write or overwrite the MSP partner report CSV')) {
        try {
            $results | Export-Csv -LiteralPath $CsvPath -NoTypeInformation -Encoding UTF8 -Confirm:$false
            Write-Verbose "Saved the partner report to '$CsvPath'."
        }
        catch {
            throw [InvalidOperationException]::new("Could not write the partner report to '$CsvPath'. $($_.Exception.Message)", $_.Exception)
        }
    }
    if ($failedPath -and $PSCmdlet.ShouldProcess($failedPath, 'Write or overwrite the failed-tenant CSV')) {
        try {
            @($script:failedTenants) | Export-Csv -LiteralPath $failedPath -NoTypeInformation -Encoding UTF8 -Confirm:$false
            Write-Verbose "Saved the failed-tenant report to '$failedPath'."
        }
        catch {
            throw [InvalidOperationException]::new("Could not write the failed-tenant report to '$failedPath'. $($_.Exception.Message)", $_.Exception)
        }
    }
}
finally {
    if ($showProgress) { Write-Progress -Activity $progressActivity -Completed }
    if ($openedSession) {
        try { Disconnect-MgGraph -ErrorAction Stop | Out-Null }
        catch { Write-Verbose "Could not disconnect Microsoft Graph: $($_.Exception.Message)" }
    }
    if ($null -ne $script:loadedCertificate -and $PSBoundParameters.ContainsKey('CertificatePath')) {
        $script:loadedCertificate.Dispose()
    }
}

$results
if ($outlierCount -gt 0) {
    Write-Warning 'Confirm flagged tenants in Microsoft 365 admin centre > Settings > Partner relationships. isServiceProvider identifies a CSP configuration; it does not show reseller, DAP or GDAP type, roles, or expiry. There is no supported public API for the Other partner relationships list.'
}
if ($script:failedTenants.Count -gt 0) {
    Write-Warning ("{0} customer tenant(s) could not be checked. Review the failed-tenant CSV; none were treated as clean." -f $script:failedTenants.Count)
}
$summary = 'Processed {0} customer tenant(s): {1} reachable, {2} failed; {3} partner row(s), {4} outlier(s); name lookups skipped: {5}, failed: {6}; rows without a readable tenant ID: {7}.' -f $customersProcessed, $customersReached, $script:failedTenants.Count, $results.Count, $outlierCount, $nameLookupsSkipped, $nameLookupsFailed, $nameLookupsUnavailable
$summaryAction = if ($PSBoundParameters.ContainsKey('InformationAction')) { $InformationPreference } else { 'Continue' }
Write-Information -MessageData $summary -InformationAction $summaryAction
Write-MspStatus -Level Success -Message $summary
