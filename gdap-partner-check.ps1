#Requires -Version 5.1
#Requires -Modules Microsoft.Graph.Authentication

<#
.SYNOPSIS
    Flags unexpected Microsoft Entra cross-tenant service providers for GDAP review.

.DESCRIPTION
    Connects to Microsoft Graph through Connect-PatronMgGraph (interactive
    delegated sign-in by default, or app-only and -Headless authentication via
    graph-connect-helper.ps1) and reads every page of cross-tenant partner
    entries with automatic retry on throttling (HTTP 429, 503, 504). A row is
    flagged OUTLIER if its service-provider flag is true and it is not the
    expected partner, or if its tenant ID or service-provider flag could not be
    read. Unreadable values are marked Unknown in the corresponding check
    columns. Outliers are returned first.

    The isServiceProvider flag identifies a Cloud Solution Provider (CSP)
    configuration. It does not confirm active granular delegated admin privileges
    (GDAP), roles, expiry dates or older delegated admin privileges (DAP).
    Verify these in Microsoft 365 admin center > Settings > Partner relationships.

    Graph requests are read-only. WhatIf and Confirm apply to the optional
    local CSV write, not to sign-in or Graph reads.

.PARAMETER TenantId
    Entra tenant GUID or verified DNS domain to sign in to. Omit to use the
    tenant selected during interactive sign-in, a Graph profile, or
    PATRON_GRAPH_TENANT_ID when -Headless is used.

.PARAMETER MyPartnerTenantId
    GUID of your expected CSP partner. Omit to flag every service provider.
    Even the expected partner is flagged if its service-provider flag is unknown.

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
    Application (client) ID forwarded to Connect-PatronMgGraph.

.PARAMETER CertificateThumbprint
    Certificate thumbprint forwarded to Connect-PatronMgGraph for app-only sign-in.

.PARAMETER Certificate
    X509Certificate2 object forwarded to Connect-PatronMgGraph for app-only sign-in.

.PARAMETER CertificatePath
    Path to a PFX certificate file forwarded to Connect-PatronMgGraph.

.PARAMETER CertificatePassword
    SecureString password for CertificatePath forwarded to Connect-PatronMgGraph.

.PARAMETER CertificatePasswordEnvironmentVariable
    Name of the environment variable holding the PFX password, forwarded to
    Connect-PatronMgGraph.

.PARAMETER ClientSecret
    SecureString client secret forwarded to Connect-PatronMgGraph.

.PARAMETER ClientSecretEnvironmentVariable
    Name of the environment variable holding the client secret, forwarded to
    Connect-PatronMgGraph.

.PARAMETER ClientSecretCredential
    PSCredential holding client ID and secret, forwarded to Connect-PatronMgGraph.

.PARAMETER AccessToken
    SecureString access token forwarded to Connect-PatronMgGraph.

.PARAMETER UseDeviceCode
    Use device code flow for interactive sign-in, forwarded to Connect-PatronMgGraph.

.PARAMETER UseDeviceAuthentication
    Alias-style switch for device authentication, forwarded to Connect-PatronMgGraph.

.PARAMETER ForceReconnect
    Force a fresh Microsoft Graph connection even if a matching context exists.

.PARAMETER ProfilePath
    Path to a Patron Graph connection profile JSON file, forwarded to
    Connect-PatronMgGraph.

.PARAMETER ProfileName
    Named profile within ProfilePath, forwarded to Connect-PatronMgGraph.

.PARAMETER Headless
    Run unattended without browser prompts or progress bars. Forwarded to
    Connect-PatronMgGraph for certificate, secret, token, profile, or
    environment-variable sign-in.

.EXAMPLE
    .\gdap-partner-check.ps1 -TenantId contoso.onmicrosoft.com -Verbose

    Review all service providers and show the Graph and processing steps.

.EXAMPLE
    .\gdap-partner-check.ps1 -MyPartnerTenantId 11111111-2222-4333-8444-555555555555 |
        Where-Object Flag -eq 'OUTLIER'

    Return only the rows that need review, excluding a known service provider
    when both check values are readable.

.EXAMPLE
    .\gdap-partner-check.ps1 -Headless -TenantId contoso.onmicrosoft.com -ClientId 11111111-2222-3333-4444-555555555555 -CertificateThumbprint ABCDEF0123456789ABCDEF0123456789ABCDEF01 -SkipNameLookup -CsvPath '.\GDAP partners [review].csv' -WhatIf

    Run unattended with app-only certificate authentication, produce an ID-only
    report, and preview the CSV write without changing a file.

.INPUTS
    None. The script does not read pipeline input.

.OUTPUTS
    System.Management.Automation.PSCustomObject. One object per partner with
    PartnerName, PartnerTenantId, IsServiceProvider, IsMyPartnerTenant and Flag.

.NOTES
    Requires Windows PowerShell 5.1 or PowerShell 7, Microsoft.Graph.Authentication,
    and graph-connect-helper.ps1 beside this script.
    Install the module with Install-Module Microsoft.Graph.Authentication -Scope CurrentUser.
    Use a work or school account with a role such as Global Reader or Security
    Reader (or an app registration with Policy.Read.All and optionally
    CrossTenantInformation.ReadBasic.All for -Headless runs). Ask a tenant admin
    to consent to Policy.Read.All before use.
    If a matching Microsoft Graph session is already open and neither
    -ForceReconnect nor explicit app-only authentication is passed, the script
    reuses that session and leaves it connected when done.

    When launched with pwsh.exe or powershell.exe -File, a completed report
    exits with 0 (even with outliers or name lookup warnings). A fatal error exits
    with 1. The information stream carries the summary; use
    -InformationAction SilentlyContinue to hide it.

    Changes:
      - Integrate Patron.Common.ps1 and graph-connect-helper.ps1 loaders,
        Connect-PatronMgGraph (-Headless/app-only auth), Invoke-PatronGraphPagedRequest,
        Invoke-PatronGraphRequestRetry, relative sovereign-cloud URIs, and name caching.
      - Use Graph v1.0, expose report parameters and return pipeline objects.
#>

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
        if ($_ -eq [guid]::Empty) { throw 'Specify the GUID of the expected CSP partner tenant, or omit this parameter.' }
        return $true
    })]
    [guid]$MyPartnerTenantId,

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

    # Forwarded to Connect-PatronMgGraph. Omitted values keep interactive delegated sign-in.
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
    [switch]$UseDeviceCode,
    [switch]$UseDeviceAuthentication,
    [switch]$ForceReconnect,
    [string]$ProfilePath,
    [string]$ProfileName,
    [switch]$Headless
)

$commonPath = $PSScriptRoot; while ($commonPath -and -not (Test-Path -LiteralPath (Join-Path $commonPath 'Patron.Common.ps1'))) { $commonPath = [System.IO.Path]::GetDirectoryName($commonPath) }
if ($commonPath) { . (Join-Path $commonPath 'Patron.Common.ps1'); Initialize-PatronScript -ScriptName (Split-Path -Leaf $PSCommandPath) } else { Set-StrictMode -Version Latest; $ErrorActionPreference = 'Stop'; Write-Warning 'Patron.Common.ps1 was not found beside this script or in a parent folder, so shared Patron functions are not loaded. Strict mode and stop-on-error are on. Get Patron.Common.ps1 from https://github.com/directorcia/patron and save it beside this script.' }

if (-not (Get-Command -Name Get-PatronMgGraphConnectParameter -ErrorAction SilentlyContinue)) {
    $patronGraphHelper = Join-Path -Path $PSScriptRoot -ChildPath 'graph-connect-helper.ps1'
    if (-not (Test-Path -LiteralPath $patronGraphHelper)) { throw 'This script needs graph-connect-helper.ps1 and has stopped before connecting to anything or making any change. Get graph-connect-helper.ps1 from https://github.com/directorcia/patron, save it beside this script, and run the script again.' }
    . $patronGraphHelper
}

# --- Configuration ---
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$partnersUri = 'v1.0/policies/crossTenantAccessPolicy/partners?$select=tenantId,isServiceProvider'
$progressActivity = 'Resolving cross-tenant partner names'
$scopes = @('Policy.Read.All')
if (-not $SkipNameLookup) { $scopes += 'CrossTenantInformation.ReadBasic.All' }

# --- Helper functions ---
function Get-PartnerName {
    param(
        [Parameter(Mandatory)][guid]$PartnerTenantId,
        [ValidateRange(0, 10)][int]$MaxRetries = 3
    )

    $uri = "v1.0/tenantRelationships/findTenantInformationByTenantId(tenantId='$PartnerTenantId')"
    $info = Invoke-PatronGraphRequestRetry -MaxRetries $MaxRetries -Request {
        Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType HashTable -ErrorAction Stop
    } -ErrorAction Stop
    if ($info -isnot [System.Collections.IDictionary] -or -not $info.Contains('displayName') -or
        $info['displayName'] -isnot [string] -or [string]::IsNullOrWhiteSpace($info['displayName'])) {
        throw 'Microsoft Graph did not return a display name for this tenant.'
    }
    return $info['displayName']
}

function Get-PartnerEntry {
    param(
        [ValidateRange(0, 10)][int]$MaxRetries = 3
    )

    $response = Invoke-PatronGraphPagedRequest -Uri $partnersUri -OutputType HashTable -MaxRetries $MaxRetries -ErrorAction Stop
    if ($response -isnot [System.Collections.IDictionary] -or -not $response.Contains('value') -or
        $response['value'] -isnot [System.Collections.IList]) {
        throw 'Microsoft Graph returned a partner page without a value array.'
    }
    # Preserve malformed entries as single rows so the report flags them.
    foreach ($entry in $response['value']) { ,$entry }
}

# --- Main logic ---
$connected = $false
$reusedExistingSession = $false
$showProgress = $false
$nameLookupsSkipped = 0
$nameLookupsFailed = 0
$outlierCount = 0
$partnerNameCache = @{}
try {
    $existingContext = $null
    try {
        $existingContext = Get-MgContext -ErrorAction SilentlyContinue
    }
    catch {
        $existingContext = $null
    }

    $usesExplicitAuth = (Test-PatronGraphExplicitAppAuth -BoundParameters $PSBoundParameters) -or
        $PSBoundParameters.ContainsKey('AccessToken') -or
        $PSBoundParameters.ContainsKey('ClientSecretCredential') -or
        $ForceReconnect
    if ($null -ne $existingContext -and -not $usesExplicitAuth) {
        $existingScopes = @($existingContext.Scopes)
        $hasAllScopes = $true
        foreach ($scope in $scopes) {
            if ($existingScopes -notcontains $scope) {
                $hasAllScopes = $false
                break
            }
        }
        $tenantMatches = [string]::IsNullOrWhiteSpace($TenantId) -or ($existingContext.TenantId -eq $TenantId)
        $reusedExistingSession = $hasAllScopes -and $tenantMatches
    }

    $graphConnection = Get-PatronMgGraphConnectParameter -BoundParameters $PSBoundParameters
    Write-Verbose 'Connecting to Microsoft Graph.'
    try {
        if ($PSBoundParameters.ContainsKey('AccessToken')) {
            Connect-PatronMgGraph @graphConnection
        }
        else {
            Connect-PatronMgGraph -Scopes $scopes @graphConnection
        }
        $connected = $true
        $context = Get-MgContext
        if ($null -eq $context -or [string]::IsNullOrWhiteSpace($context.TenantId)) {
            throw 'Microsoft Graph did not return a signed-in tenant.'
        }
    }
    catch {
        throw [InvalidOperationException]::new("Microsoft Graph sign-in failed. Check the tenant and sign-in permissions: $($_.Exception.Message)", $_.Exception)
    }

    Write-Verbose "Reading cross-tenant partner entries from tenant '$($context.TenantId)'."
    try {
        $partners = @(Get-PartnerEntry -MaxRetries $MaxRetries)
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
        $isMyPartner = if ($hasPartnerId) { $parsedId -eq $MyPartnerTenantId } else { 'Unknown' }

        $flag = ''
        if (-not $hasPartnerId -or -not $hasServiceProvider -or ($serviceProvider -and -not $isMyPartner)) {
            $flag = 'OUTLIER'
            $outlierCount++
        }

        $partnerName = ''
        if ($SkipNameLookup -or -not $hasPartnerId) {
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
    if ($connected -and -not $reusedExistingSession) {
        Disconnect-PatronMgGraphSafe
    }
}

$results
if ($outlierCount -gt 0) {
    Write-Warning 'Verify outliers in Microsoft 365 admin center > Settings > Partner relationships.'
}
$summary = 'Processed {0} partner entries: {1} outlier(s); name lookups skipped: {2}, failed: {3}.' -f $results.Count, $outlierCount, $nameLookupsSkipped, $nameLookupsFailed
# Keep the summary visible by default without putting it into the object stream.
$summaryAction = if ($PSBoundParameters.ContainsKey('InformationAction')) { $InformationPreference } else { 'Continue' }
Write-Information -MessageData $summary -InformationAction $summaryAction
