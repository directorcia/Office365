#requires -Version 5.1
<#
================================================================================
Script      : o365-secure-score-extract.ps1
Purpose     : Extracts Microsoft 365 Secure Score history, control profiles
              joined to the latest control scores, Conditional Access policies,
              Security Defaults, and MFA registration activity events for one
              or more tenants to UTF-8 JSON, emitting a summary result object
              per processed tenant.
Requirements: - Windows PowerShell 5.1 or PowerShell 7+
              - Microsoft.Graph.Authentication module
              - Microsoft Graph permissions: SecurityEvents.Read.All,
                Policy.Read.All, Reports.Read.All, Directory.Read.All,
                AuditLog.Read.All (delegated scopes, or the same as
                application permissions for certificate authentication)
Documentation: https://github.com/directorcia/Office365/wiki/Extract-Microsoft-365-Secure-Score-information
Change Log  : - 2026-11-22: Added Set-StrictMode, SupportsShouldProcess
                (-WhatIf/-Confirm), pipeline input, transcript logging,
                parameter validation, sovereign GraphBaseUri support,
                all-verified-domain/GUID tenant matching, singular-noun helper
                names with aliases, List/HashSet optimisations, Write-Information
                messaging, Write-Progress feedback, and structured output objects.
              - 2026-11-22: Open controls are scored controls from the latest
                secureScore.controlScores (controlName = profile id) that still
                have points available and are not addressed. Added
                ScoredControlCount, OpenControlCount, FullyAchievedCount,
                AddressedWithPointsRemaining, NotApplicableCount, and
                TotalPointsAvailable. Top open controls sort by points available,
                then rank (0/null last). App-only sessions without Account use
                '<AppName> (<ClientId>) [AppOnly]'. Compact output normalises
                implementationCost and userImpact. MFA stage text describes
                registration activity events.
              - 2026-11-22: Compact implementationCost and userImpact treat
                Medium (any casing, trimmed) as Moderate. Other unrecognised
                non-empty values stay title-cased (first character upper,
                remainder lower). Null and whitespace stay null.
              - 2026-12-17: Control state uses the latest controlStateUpdates entry
                (by updatedDateTime) and Microsoft's state names (Default,
                Ignored, ThirdParty, Reviewed); reverted controls are open again.
                Scored controls without a maximum are counted as unknown
                (UnknownMaxCount) instead of fully achieved. History is sorted
                client-side so Latest is always the newest snapshot. Added
                per-user MFA adoption (userRegistrationDetails, needs
                AuditLog.Read.All), StageStatus, -UseDeviceCode, certificate
                authentication (-ClientId with -CertificateThumbprint or
                -CertificateName), -CompactConditionalAccessLimit,
                tilde-expanded paths, per-tenant failure isolation, and
                degraded (not fatal) Conditional Access and MFA stages. All
                existing JSON and summary property names are unchanged.
              - 2026-12-17 (second pass): MfaAdoptionSummary adds members-only
                figures (guests are reported separately). An empty Secure Score
                response is StageStatus NoData, not Succeeded. New DataQuality,
                Redacted and ExportOptions properties. The compact file no longer
                repeats the per-control description. Conditional Access policies
                gain ResolvedRoles (built-in Entra role names). New opt-in
                switches: -ExcludeNotApplicable, -Redact, -FailOnDegraded and
                -Environment (national clouds; -GraphBaseUri is limited to known
                Microsoft Graph hosts). Retry-After accepts an HTTP date.
                Default exports only gain properties; none were renamed or removed.
================================================================================
#>

<#
.SYNOPSIS
    Extracts Microsoft 365 Secure Score, control profiles, Conditional Access
    policies, Security Defaults, and MFA registration activity to JSON.

.DESCRIPTION
    Connects to Microsoft Graph (reusing an active session when any verified
    domain or tenant GUID matches and required scopes are already consented) and
    collects six security posture datasets:
      1. Secure Score latest snapshot and recent history
      2. Secure Score control profiles joined to the latest secureScore
         controlScores (controlName equals profile id). A control is open only
         when it was scored, pointsAvailable (profile maxScore minus current
         score, floored at 0) is greater than zero, and it is not addressed.
         The latest controlStateUpdates entry (by updatedDateTime) decides:
         Ignored, ThirdParty and Reviewed are addressed; Default is open, so a
         control reverted to Default reappears. The legacy names completed,
         riskAccepted and alternativeMitigation are still treated as addressed.
         State names are compared ignoring case, spaces and punctuation. Each
         scored profile gains effectiveState and effectiveStateUpdatedDateTime.
         Scored controls with no known maximum score (neither the profile nor
         the score entry has one, for example a scored control with no
         matching profile) are reported separately (UnknownMaxCount, Unknown)
         and are neither open nor fully achieved.
         Fully achieved controls are scored items already at full marks.
         Addressed controls that still have a points gap are counted separately.
         Catalog profiles absent from controlScores are not applicable.
         The top 25 open controls are ordered by pointsAvailable descending,
         then by rank, with rank 0 or null last.
      3. Conditional Access policies
      4. Identity Security Defaults enforcement status
      5. Authentication methods user registration activity events for the last
         30 days (Graph userRegistrationActivity). This is event activity, not
         a point-in-time MFA registration status. The JSON property remains
         MfaRegistrationSummary; MfaRegistrationSummaryDescription explains it.
         The endpoint is delegated-only, so it is skipped (and recorded in
         StageStatus) for app-only certificate sign-ins, and a failure such as
         HTTP 403 marks the stage degraded instead of being hidden.
      6. Per-user MFA adoption aggregated from userRegistrationDetails
         (MfaAdoptionSummary: registered/capable/passwordless/SSPR counts,
         admin coverage, method counts). Member* figures (for example
         MemberMfaRegisteredPercent, MemberAdminWithoutMfaCount) exclude
         guests, who are counted in GuestUserCount; the all-users percentages
         include guests. Needs AuditLog.Read.All and works with delegated and
         application permissions. Only counts are stored.

    Secure Score and control profiles are core stages: a failure stops that
    tenant and keeps the *_partial.json checkpoint. Conditional Access,
    Security Defaults and both MFA stages degrade instead: the export is still
    written, StageStatus records Succeeded, Degraded, Skipped or NoData with
    the error or reason, and StagesDegraded counts the degraded ones. When
    Graph returns no Secure Score snapshots (for example a new tenant), the
    SecureScore stage is NoData rather than Succeeded and no control is
    scored. DataQuality summarises the run: Complete (false when any stage is
    Degraded or NoData), DegradedStages, NoDataStages, SkippedStages and Note.

    Existing JSON property names are unchanged; new properties are additive
    (StageStatus, DataQuality, Redacted, ExportOptions, MfaAdoptionSummary,
    UnknownMaxCount, Unknown, TotalProfileCount, effectiveState,
    HistoryOrdering, Conditional Access ResolvedRoles and, in the compact file,
    ConditionalAccessTotalCount and ConditionalAccessTruncated). The compact file keeps the first
    -CompactConditionalAccessLimit (default 50) Conditional Access policies and
    always states the total and whether it was truncated; the full file has
    them all. The export adds
    ScoredControlCount, OpenControlCount, FullyAchievedCount,
    AddressedWithPointsRemaining, NotApplicableCount, TotalPointsAvailable
    (sum of pointsAvailable across scored controls, including addressed gaps),
    per-control currentScore and pointsAvailable, and
    MfaRegistrationSummaryDescription. The compact file normalises
    implementationCost and userImpact: Low, Moderate, High, and Unknown keep
    those labels regardless of casing. Medium (any casing, after trim) maps to
    Moderate. Any other non-empty value is kept title-cased (first character
    upper-invariant, remainder lower-invariant). Null and whitespace stay null.
    TotalProfileCount (TotalCount in the compact file) is the full
    control-profile catalog, not the scored set. All is the full catalog too
    unless -ExcludeNotApplicable is used.
    ExportOptions records Redacted, ExcludeNotApplicable and GraphEnvironment;
    the compact copy adds CompactTrimmedFields. Each Conditional Access policy
    gains ResolvedRoles (IncludeRoles and ExcludeRoles as Id and Name pairs)
    from a built-in table of 139 Entra role template IDs; any other ID is named
    'Unknown or custom role'.

    Writes a progressive *_partial.json recovery checkpoint after each stage,
    saves the finalized UTF-8 JSON export (plus an optional *_compact.json file
    sized for AI analysis), cleans up the partial file on success, and emits a
    structured PSCustomObject summary to the pipeline. When several tenants are
    piped in, a failing tenant does not stop the others; the run summary and
    transcript stop still happen and a terminating error listing the failed
    tenants is raised at the end.

.PARAMETER TenantDomain
    Primary or verified domain name (e.g. contoso.onmicrosoft.com, contoso.com)
    or Entra tenant GUID of the target Microsoft 365 tenant. Accepts pipeline
    input for multi-tenant batch runs.

.PARAMETER DataFile
    Optional output path for the full JSON export. A leading ~ is expanded to
    the home folder and relative paths resolve against the current PowerShell
    location. When omitted or when multiple tenants are piped in, a timestamped
    file name is generated automatically in the current directory (or inside
    DataFile when DataFile is an existing directory or ends with a separator).

.PARAMETER ScoreHistoryCount
    Number of historical Secure Score snapshots to retrieve (1 to 90). Defaults
    to 5.

.PARAMETER Compact
    Also generates a smaller *_compact.json summary file tailored for AI tools
    and upload-constrained workflows. It keeps the latest score, a history
    summary (count, oldest and newest date), control counts, the top 25 open
    controls, Unknown controls, Conditional Access policies (see
    -CompactConditionalAccessLimit), Security Defaults, both MFA summaries,
    StageStatus, DataQuality, Redacted and ExportOptions. It drops the generic
    per-control description from SecureScore.Latest.controlScores and lists
    that field in ExportOptions.CompactTrimmedFields.

.PARAMETER GraphBaseUri
    Base URI for Microsoft Graph as a bare https://<host> address (no path, API
    version, port, user information, query or fragment; a trailing slash is
    ignored). Only Microsoft Graph hosts are accepted: graph.microsoft.com,
    graph.microsoft.us, dod-graph.microsoft.us,
    microsoftgraph.chinacloudapi.cn and graph.microsoft.de. Defaults to
    https://graph.microsoft.com, or to the -Environment host. Prefer
    -Environment for national clouds.

.PARAMETER MaxRetries
    Maximum retry attempts for transient Microsoft Graph HTTP errors (408, 429,
    500, 502, 503, 504), 0 to 10. Defaults to 3.

.PARAMETER InitialBackoffMs
    Initial exponential-backoff delay in milliseconds (100 to 60000) when no
    Retry-After header is supplied. Retry-After is honoured as delta-seconds or
    an HTTP date. Defaults to 1000.

.PARAMETER TranscriptPath
    Optional file path for Start-Transcript session logging during unattended
    runs. Also activated automatically when -Debug is specified.

.PARAMETER ForceReconnect
    Forces Disconnect-MgGraph and a fresh Connect-MgGraph authentication prompt
    even when an active session already matches the target tenant and scopes.

.PARAMETER UseDeviceCode
    Signs in with the device-code flow (delegated), for headless, SSH, Linux
    and container sessions. Cannot be combined with certificate parameters.

.PARAMETER ClientId
    Application (client) ID of an app registration. Required with
    -CertificateThumbprint or -CertificateName; optional with interactive or
    device-code sign-in to use your own app registration.

.PARAMETER CertificateThumbprint
    Thumbprint of a certificate in the certificate store. Selects app-only
    certificate authentication (requires -ClientId). The app registration needs
    the Graph application permissions SecurityEvents.Read.All, Policy.Read.All,
    Reports.Read.All, Directory.Read.All and AuditLog.Read.All with admin
    consent. The delegated-only MFA activity report is skipped for app-only
    sign-ins.

.PARAMETER CertificateName
    Subject name of a certificate in the certificate store, as an alternative
    to -CertificateThumbprint (requires -ClientId).

.PARAMETER CompactConditionalAccessLimit
    Maximum number of Conditional Access policies written to the compact file
    (default 50, 0 = no limit). The compact file records
    ConditionalAccessTotalCount and ConditionalAccessTruncated.

.PARAMETER ExcludeNotApplicable
    Leaves control profiles that do not apply to the tenant (no matching entry
    in the latest Secure Score controlScores) out of SecureScoreControls.All in
    the full JSON file. Counts such as NotApplicableCount and TotalProfileCount
    are unchanged. Off by default; the export is then identical to earlier
    versions. Typically makes the full file around 45% smaller.

.PARAMETER Redact
    Redacts personal identifiers before anything is written to disk: user GUIDs
    in Conditional Access includeUsers and excludeUsers become stable
    placeholders such as [redacted-user-1], controlStateUpdates updatedBy and
    comment values become [redacted], and the user name part of CollectedBy is
    replaced. The exports record Redacted = true. Group, role, application and
    location identifiers are not changed, and neither are the tenant domain,
    tenant ID, output file names, Conditional Access policy names or console
    and transcript output (which can show the signed-in account). The MFA
    adoption summary only ever holds counts. Off by default.

.PARAMETER Environment
    National cloud passed to Connect-MgGraph: Global, USGov, USGovDoD, China or
    Germany. Unless -GraphBaseUri is also given, the matching Graph host is
    used (graph.microsoft.com, graph.microsoft.us, dod-graph.microsoft.us,
    microsoftgraph.chinacloudapi.cn, graph.microsoft.de). When -GraphBaseUri
    names one of those hosts, the environment is inferred from it.

.PARAMETER FailOnDegraded
    Sets $LASTEXITCODE to 2 when every tenant was extracted but at least one
    stage was degraded or returned no data (StageStatus Degraded or NoData).
    A skipped stage does not count. Off by default (exit code 0).

.EXAMPLE
    .\o365-secure-score-extract.ps1 -TenantDomain 'contoso.onmicrosoft.com'
    Connects to contoso.onmicrosoft.com, writes the full JSON export to a
    timestamped file in the current folder, and returns a summary object.

.EXAMPLE
    .\o365-secure-score-extract.ps1 -TenantDomain 'contoso.com' -DataFile 'C:\Reports\Secure Score\contoso.json' -Compact -Verbose
    Writes both contoso.json and contoso_compact.json (creating parent folders
    if needed) with detailed verbose diagnostics.

.EXAMPLE
    'tenant1.onmicrosoft.com', 'tenant2.onmicrosoft.com' | .\o365-secure-score-extract.ps1 -Compact -TranscriptPath 'C:\Logs\extract.log'
    Extracts full and compact JSON files for multiple tenants over the pipeline
    while recording a session transcript.

.EXAMPLE
    ./o365-secure-score-extract.ps1 -TenantDomain 'contoso.onmicrosoft.com' -UseDeviceCode -DataFile '~/reports/contoso.json'
    Signs in with a device code (no browser on this machine needed) and writes
    the export under the home folder.

.EXAMPLE
    ./o365-secure-score-extract.ps1 -TenantDomain 'contoso.onmicrosoft.com' -ClientId '00000000-0000-0000-0000-000000000000' -CertificateThumbprint 'A1B2C3D4E5F60718293A4B5C6D7E8F9012345678' -Compact
    Runs unattended with app-only certificate authentication.

.EXAMPLE
    .\o365-secure-score-extract.ps1 -TenantDomain 'contoso.onmicrosoft.com' -WhatIf
    Previews the Microsoft Graph connection and target JSON file writes without
    connecting or creating files on disk.

.EXAMPLE
    ./o365-secure-score-extract.ps1 -TenantDomain 'contoso.onmicrosoft.com' -UseDeviceCode -Compact -Redact -ExcludeNotApplicable -DataFile '~/reports/contoso.json'
    Writes a smaller full export and a compact export with user identifiers
    redacted, suitable for sharing with an external reviewer or an AI tool.

.EXAMPLE
    .\o365-secure-score-extract.ps1 -TenantDomain 'contoso.us' -Environment USGov -FailOnDegraded
    Signs in to the US Government cloud and exits with code 2 when a stage was
    degraded or returned no data.

.INPUTS
    System.String. You can pipe one or more tenant domains or tenant GUIDs to
    TenantDomain.

.OUTPUTS
    PSCustomObject. Emits one extraction summary object per processed tenant
    containing Tenant, TenantId, CollectedBy, CollectionDate, FullDataFile,
    FullSizeKB, CompactDataFile, CompactSizeKB, LatestScore, MaxScore,
    OpenControlCount, ScoredControlCount, FullyAchievedCount,
    AddressedWithPointsRemaining, NotApplicableCount, TotalPointsAvailable,
    ConditionalAccessCount, SecurityDefaultsEnabled, MfaRecordCount,
    StagesSucceeded, StagesDegraded, and ElapsedSeconds, plus the additive
    UnknownMaxCount, StagesSkipped, MfaAdoptionUserCount, MfaRegisteredCount,
    MfaCapableCount and StageErrors, plus StagesNoData, Redacted and the
    members-only MfaMemberUserCount, MfaMemberRegisteredCount,
    MfaMemberRegisteredPercent, MfaMemberCapableCount,
    MfaMemberCapablePercent, MfaMemberAdminWithoutMfaCount and
    MfaGuestUserCount. CollectedBy falls back to
    '<AppName> (<ClientId>) [AppOnly]' when the Graph account is empty.

.NOTES
    Requires PowerShell 5.1+ and Microsoft.Graph.Authentication. Sets
    $LASTEXITCODE to 0 when all requested tenants succeed, or 1 if any tenant
    extraction fails (after every piped tenant has been attempted). With
    -FailOnDegraded it is 2 when all tenants succeeded but a stage was degraded
    or returned no data.
    Disabled accounts are counted in the MFA adoption figures because the
    userRegistrationDetails report does not expose accountEnabled; the Member
    figures only exclude guests.
    Microsoft.Graph.Authentication 2.x retries 429/5xx inside
    Invoke-MgGraphRequest and that cannot be disabled; the script's own
    -MaxRetries handling adds capped, jittered backoff on top of it.
    Beta Graph endpoints are used for Secure Score, control profiles and the
    MFA reports, so their shape can change.
    Offline Pester 5 tests (all Graph calls mocked):
    tests/o365-secure-score-extract.Tests.ps1.

.LINK
    https://github.com/directorcia/Office365/wiki/Extract-Microsoft-365-Secure-Score-information
#>

#region Parameters
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
[OutputType([pscustomobject])]
param(
    [Parameter(
        Mandatory = $true,
        Position = 0,
        ValueFromPipeline = $true,
        ValueFromPipelineByPropertyName = $true,
        HelpMessage = 'Enter a verified Microsoft 365 tenant domain (e.g. contoso.onmicrosoft.com) or tenant GUID.'
    )]
    [ValidateNotNullOrEmpty()]
    [ValidateScript({
            $candidate = $_.Trim()
            $parsedGuid = [guid]::Empty
            if ([guid]::TryParse($candidate, [ref]$parsedGuid)) {
                return $true
            }
            if ($candidate -match '^(?=.{3,253}$)([a-zA-Z0-9]([a-zA-Z0-9\-]{0,61}[a-zA-Z0-9])?\.)+[a-zA-Z]{2,63}$') {
                return $true
            }
            throw "TenantDomain '$_' must be a valid domain name (e.g. contoso.onmicrosoft.com) or tenant GUID."
        })]
    [Alias('Tenant', 'Domain', 'TenantId')]
    [string]$TenantDomain,

    [Parameter(HelpMessage = 'Optional output JSON file path (or target directory when piping multiple tenants).')]
    [AllowEmptyString()]
    [Alias('OutputPath', 'OutFile')]
    [string]$DataFile = '',

    [Parameter(HelpMessage = 'Number of historical Secure Score records to retrieve (1-90).')]
    [ValidateRange(1, 90)]
    [int]$ScoreHistoryCount = 5,

    [Parameter(HelpMessage = 'Also write an AI-optimised *_compact.json file alongside the full JSON file.')]
    [switch]$Compact,

    [Parameter(HelpMessage = 'Base HTTPS URI for Microsoft Graph. Only Microsoft Graph hosts are accepted (see -Environment for national clouds).')]
    [ValidateNotNullOrEmpty()]
    [ValidateScript({
            $uri = $null
            if (-not [uri]::TryCreate($_.TrimEnd('/'), [System.UriKind]::Absolute, [ref]$uri)) {
                throw "GraphBaseUri '$_' is not a valid absolute URI."
            }
            if ($uri.Scheme -ne 'https') {
                throw "GraphBaseUri '$_' must use the https scheme."
            }
            if (-not [string]::IsNullOrEmpty($uri.Query) -or -not [string]::IsNullOrEmpty($uri.Fragment)) {
                throw "GraphBaseUri '$_' must not contain a query string or fragment."
            }
            $allowedGraphHosts = @('graph.microsoft.com', 'graph.microsoft.us', 'dod-graph.microsoft.us', 'microsoftgraph.chinacloudapi.cn', 'graph.microsoft.de')
            if ($allowedGraphHosts -notcontains $uri.Host.ToLowerInvariant()) {
                throw "GraphBaseUri host '$($uri.Host)' is not a Microsoft Graph endpoint. Allowed hosts: $($allowedGraphHosts -join ', ')."
            }
            if (-not $uri.IsDefaultPort -or -not [string]::IsNullOrEmpty($uri.UserInfo) -or $uri.AbsolutePath -ne '/') {
                throw "GraphBaseUri '$_' must be a bare https://<host> address without a port, user information or path."
            }
            $true
        })]
    [string]$GraphBaseUri = 'https://graph.microsoft.com',

    [Parameter(HelpMessage = 'Maximum retry attempts for transient Graph HTTP errors.')]
    [ValidateRange(0, 10)]
    [int]$MaxRetries = 3,

    [Parameter(HelpMessage = 'Initial backoff in milliseconds for exponential retry delays.')]
    [ValidateRange(100, 60000)]
    [int]$InitialBackoffMs = 1000,

    [Parameter(HelpMessage = 'Optional file path to record a PowerShell session transcript.')]
    [ValidateNotNullOrEmpty()]
    [Alias('LogPath')]
    [string]$TranscriptPath,

    [Parameter(HelpMessage = 'Force a fresh Microsoft Graph sign-in even if already connected to the tenant.')]
    [switch]$ForceReconnect,

    [Parameter(HelpMessage = 'Sign in with the device-code flow (headless, SSH, Linux, containers).')]
    [switch]$UseDeviceCode,

    [Parameter(HelpMessage = 'Application (client) ID of an app registration. Required for certificate authentication.')]
    [ValidateScript({
            $parsedClientId = [guid]::Empty
            if (-not [guid]::TryParse($_, [ref]$parsedClientId)) {
                throw "ClientId '$_' must be a GUID."
            }
            $true
        })]
    [string]$ClientId,

    [Parameter(HelpMessage = 'Thumbprint of a certificate in the certificate store for app-only authentication (requires -ClientId).')]
    [ValidatePattern('^[0-9A-Fa-f]{40}$')]
    [string]$CertificateThumbprint,

    [Parameter(HelpMessage = 'Subject name of a certificate in the certificate store for app-only authentication (requires -ClientId).')]
    [ValidateNotNullOrEmpty()]
    [string]$CertificateName,

    [Parameter(HelpMessage = 'Maximum Conditional Access policies written to the compact file (0 = no limit).')]
    [ValidateRange(0, 1000)]
    [int]$CompactConditionalAccessLimit = 50,

    [Parameter(HelpMessage = 'Leave control profiles that do not apply to the tenant out of SecureScoreControls.All in the full JSON file.')]
    [switch]$ExcludeNotApplicable,

    [Parameter(HelpMessage = 'Redact user identifiers (Conditional Access user GUIDs, control-state UPNs and comments, CollectedBy account) in the exports.')]
    [switch]$Redact,

    [Parameter(HelpMessage = 'National cloud passed to Connect-MgGraph: Global, USGov, USGovDoD, China or Germany. Selects the default GraphBaseUri.')]
    [ValidateSet('Global', 'USGov', 'USGovDoD', 'China', 'Germany')]
    [string]$Environment,

    [Parameter(HelpMessage = 'Exit with code 2 when any stage is degraded or returned no data (default: exit 0).')]
    [switch]$FailOnDegraded
)
#endregion Parameters

begin {
    #region Configuration
    Set-StrictMode -Version Latest
    $ErrorActionPreference = 'Stop'

    # Windows PowerShell 5.1 turns -Debug into $DebugPreference = 'Inquire', which prompts at every Write-Debug and
    # hangs unattended runs. Keep the debug output but never prompt.
    if ($PSBoundParameters.ContainsKey('Debug') -and $DebugPreference -eq [System.Management.Automation.ActionPreference]::Inquire) {
        $DebugPreference = [System.Management.Automation.ActionPreference]::Continue
    }

    $RequiredModuleName = 'Microsoft.Graph.Authentication'
    $RequiredScopes = @(
        'SecurityEvents.Read.All',
        'Policy.Read.All',
        'Reports.Read.All',
        'Directory.Read.All',
        'AuditLog.Read.All'
    )
    $TransientStatusCodes = @(408, 429, 500, 502, 503, 504)
    $MaxBackoffMs = 60000
    $MaxRetryAfterMs = 120000
    # Control states reported by Microsoft Graph (secureScoreControlStateUpdate.state): Default, Ignored,
    # ThirdParty, Reviewed. Default means open. Matching ignores case, spaces and punctuation.
    $AddressedControlStates = @(
        'Ignored',
        'ThirdParty',
        'Reviewed'
    )
    # Names used by earlier versions of this script. Graph does not document them; they are still honoured so
    # exports from tenants or tools that use them keep their meaning.
    $LegacyAddressedControlStateAliases = @(
        'completed',
        'riskAccepted',
        'alternativeMitigation'
    )
    # National cloud selection. The hosts are an allowlist; -GraphBaseUri is validated against the same list.
    $GraphEnvironmentHosts = [ordered]@{
        Global   = 'graph.microsoft.com'
        USGov    = 'graph.microsoft.us'
        USGovDoD = 'dod-graph.microsoft.us'
        China    = 'microsoftgraph.chinacloudapi.cn'
        Germany  = 'graph.microsoft.de'
    }
    $resolvedGraphBaseUri = $GraphBaseUri
    $graphEnvironmentName = $null
    $hostEnvironmentName = $null
    $requestedGraphHost = ([System.Uri]$GraphBaseUri.TrimEnd('/')).Host.ToLowerInvariant()
    foreach ($environmentKey in $GraphEnvironmentHosts.Keys) {
        if ($GraphEnvironmentHosts[$environmentKey] -eq $requestedGraphHost) {
            $hostEnvironmentName = $environmentKey
        }
    }
    if ($PSBoundParameters.ContainsKey('Environment')) {
        if ($PSBoundParameters.ContainsKey('GraphBaseUri')) {
            if ($hostEnvironmentName -ne $Environment) {
                throw [System.ArgumentException]::new(("-Environment '{0}' does not match the -GraphBaseUri host '{1}' (expected '{2}')." -f $Environment, $requestedGraphHost, $GraphEnvironmentHosts[$Environment]))
            }
        }
        else {
            $resolvedGraphBaseUri = 'https://{0}' -f $GraphEnvironmentHosts[$Environment]
        }
        $graphEnvironmentName = $Environment
    }
    elseif ($null -ne $hostEnvironmentName -and $hostEnvironmentName -ne 'Global') {
        $graphEnvironmentName = $hostEnvironmentName
    }
    $NormalizedGraphBaseUri = $resolvedGraphBaseUri.TrimEnd('/')
    $ReportedGraphEnvironment = if ($null -ne $graphEnvironmentName) { $graphEnvironmentName } else { 'Global' }
    $ProgressActivity = 'M365 Secure Score Extraction'
    $MaxPaginationPages = 500
    # Kept beside MfaRegistrationSummary. The endpoint returns activity events,
    # not a point-in-time registration-status snapshot.
    $MfaRegistrationActivityDescription = 'Authentication methods user registration activity events for period d30 (Graph reports/authenticationMethods/userRegistrationActivity). This is event activity, not a point-in-time MFA registration status.'
    $MfaAdoptionDescription = 'Per-user MFA adoption aggregated from Graph reports/authenticationMethods/userRegistrationDetails (current snapshot; counts only, no per-user data is stored). The Member* figures exclude guest accounts and are the ones to use for adoption rates; the unprefixed figures include guests. Disabled accounts are still counted because the report does not expose accountEnabled.'
    $SecureScoreNoDataReason = 'Microsoft Graph returned no Secure Score snapshots (for example a new tenant, or Secure Score has not been calculated yet). No control could be scored, so empty open-control lists do not mean the tenant is clean.'
    $DataQualityNote = 'A Degraded, NoData or Skipped stage means that data set is missing or incomplete: treat it as unknown, not as empty, none configured or clean.'
    $RedactedText = '[redacted]'
    $MfaActivityAppOnlySkipReason = 'The userRegistrationActivity report supports delegated permissions only, so it is skipped for application (app-only) sign-ins. Per-user MFA adoption is still collected in MfaAdoptionSummary.'

    # Built-in Microsoft Entra directory roles (name|roleTemplateId), from the Microsoft Entra built-in roles reference
    # (learn.microsoft.com/entra/identity/role-based-access-control/permissions-reference, December 2026). Conditional
    # Access policies reference roles by template ID only. The lookup is local, so no extra Graph permission is needed.
    # Custom roles and roles added later resolve to 'Unknown or custom role'.
    $BuiltInDirectoryRoleTable = @'
Agent ID Administrator|db506228-d27e-4b7d-95e5-295956d6615f
Agent ID Developer|adb2368d-a9be-41b5-8667-d96778e081b0
Agent Registry Administrator|6b942400-691f-4bf0-9d12-d8a254a2baf5
AI Administrator|d2562ede-74db-457e-a7b6-544e236ebb61
AI Reader|1fe13547-53f6-408d-ac04-7f8eed167b38
Application Administrator|9b895d92-2cd3-44c7-9d02-a6ac2d5ea5c3
Application Developer|cf1c38e5-3621-4004-a7cb-879624dced7c
Attack Payload Author|9c6df0f2-1e7c-4dc3-b195-66dfbd24aa8f
Attack Simulation Administrator|c430b396-e693-46cc-96f3-db01bf8bb62a
Attribute Assignment Administrator|58a13ea3-c632-46ae-9ee0-9c0d43cd7f3d
Attribute Assignment Reader|ffd52fa5-98dc-465c-991d-fc073eb59f8f
Attribute Definition Administrator|8424c6f0-a189-499e-bbd0-26c1753c96d4
Attribute Definition Reader|1d336d2c-4ae8-42ef-9711-b3604ce3fc2c
Attribute Log Administrator|5b784334-f94b-471a-a387-e7219fc49ca2
Attribute Log Reader|9c99539d-8186-4804-835f-fd51ef9e2dcd
Attribute Provisioning Administrator|ecb2c6bf-0ab6-418e-bd87-7986f8d63bbe
Attribute Provisioning Reader|422218e4-db15-4ef9-bbe0-8afb41546d79
Authentication Administrator|c4e39bd9-1100-46d3-8c65-fb160da0071f
Authentication Extensibility Administrator|25a516ed-2fa0-40ea-a2d0-12923a21473a
Authentication Extensibility Password Administrator|0b00bede-4072-4d22-b441-e7df02a1ef63
Authentication Policy Administrator|0526716b-113d-4c15-b2c8-68e3c22b9f80
Azure DevOps Administrator|e3973bdf-4987-49ae-837a-ba8e231c7286
Azure Information Protection Administrator|7495fdc4-34c4-4d15-a289-98788ce399fd
B2C IEF Keyset Administrator|aaf43236-0c0d-4d5f-883a-6955382ac081
B2C IEF Policy Administrator|3edaf663-341e-4475-9f94-5c398ef6c070
Billing Administrator|b0f54661-2d74-4c50-afa3-1ec803f12efe
Cloud App Security Administrator|892c5842-a9a6-463a-8041-72aa08ca3cf6
Cloud Application Administrator|158c047a-c907-4556-b7ef-446551a6b5f7
Cloud Device Administrator|7698a772-787b-4ac8-901f-60d6b08affd2
Compliance Administrator|17315797-102d-40b4-93e0-432062caca18
Compliance Data Administrator|e6d1a23a-da11-4be4-9570-befc86d067a7
Conditional Access Administrator|b1be1c3e-b65d-4f19-8427-f6fa0d97feb9
Customer Delegated Admin Relationship Administrator|fc8ad4e2-40e4-4724-8317-bcda7503ecbf
Customer Lockbox Access Approver|5c4f9dcd-47dc-4cf7-8c9a-9e4207cbfc91
Desktop Analytics Administrator|38a96431-2bdf-4b4c-8b6e-5d3d8abac1a4
Directory Readers|88d8e3e3-8f55-4a1e-953a-9b9898b8876b
Directory Synchronization Accounts|d29b2b05-8046-44ba-8758-1e26182fcf32
Directory Writers|9360feb5-f418-4baa-8175-e2a00bac4301
Domain Name Administrator|8329153b-31d0-4727-b945-745eb3bc5f31
Dragon Administrator|e93e3737-fa85-474a-aee4-7d3fb86510f3
Dynamics 365 Administrator|44367163-eba1-44c3-98af-f5787879f96a
Dynamics 365 Business Central Administrator|963797fb-eb3b-4cde-8ce3-5878b3f32a3f
Edge Administrator|3f1acade-1e04-4fbc-9b69-f0302cd84aef
Entra Backup Administrator|b6a27b2b-f905-4b2e-81b5-0d90e0ef1fdb
Entra Backup Reader|f42252d9-5400-4d7b-b9ef-cc582dbb8577
Entra SOC Identity Responder|58f930cc-fcf4-4152-852c-1d7dbf502139
Exchange Administrator|29232cdf-9323-42fd-ade2-1d097af3e4de
Exchange Backup Administrator|49eb8f75-97e9-4e37-9b2b-6c3ebfcffa31
Exchange Recipient Administrator|31392ffb-586c-42d1-9346-e59415a2cc4e
Extended Directory User Administrator|dd13091a-6207-4fc0-82ba-3641e056ab95
External ID User Flow Administrator|6e591065-9bad-43ed-90f3-e9424366d2f0
External ID User Flow Attribute Administrator|0f971eea-41eb-4569-a71e-57bb8a3eff1e
External Identity Provider Administrator|be2f45a1-457d-42af-a067-6ec1fa63bc45
Fabric Administrator|a9ea8996-122f-4c74-9520-8edcd192826c
Global Administrator|62e90394-69f5-4237-9190-012177145e10
Global Reader|f2ef992c-3afb-46b9-b7cf-a126ee74c451
Global Secure Access Administrator|ac434307-12b9-4fa1-a708-88bf58caabc1
Global Secure Access Log Reader|843318fb-79a6-4168-9e6f-aa9a07481cc4
Groups Administrator|fdd7a751-b60b-444a-984c-02652fe8fa1c
Guest Inviter|95e79109-95c0-4d8e-aee3-d01accf2d47b
Helpdesk Administrator|729827e3-9c14-49f7-bb1b-9608f156bbb8
Hybrid Identity Administrator|8ac3fc64-6eca-42ea-9e69-59f4c7b60eb2
Identity Governance Administrator|45d8d3c5-c802-45c6-b32a-1d70b5e1e86e
Insights Administrator|eb1f4a8d-243a-41f0-9fbd-c7cdf6c5ef7c
Insights Analyst|25df335f-86eb-4119-b717-0ff02de207e9
Insights Business Leader|31e939ad-9672-4796-9c2e-873181342d2d
Intune Administrator|3a2c62db-5318-420d-8d74-23affee5d9d5
IoT Device Administrator|2ea5ce4c-b2d8-4668-bd81-3680bd2d227a
Kaizala Administrator|74ef975b-6605-40af-a5d2-b9539d836353
Knowledge Administrator|b5a8dcf3-09d5-43a9-a639-8e29ef291470
Knowledge Manager|744ec460-397e-42ad-a462-8b3f9747a02c
License Administrator|4d6ac14f-3453-41d0-bef9-a3e0c569773a
Lifecycle Workflows Administrator|59d46f88-662b-457b-bceb-5c3809e5908f
Message Center Privacy Reader|ac16e43d-7b2d-40e0-ac05-243ff356ab5b
Message Center Reader|790c1fb9-7f7d-4f88-86a1-ef1f95c05c1b
Microsoft 365 Backup Administrator|1707125e-0aa2-4d4d-8655-a7c786c76a25
Microsoft 365 Migration Administrator|8c8b803f-96e1-4129-9349-20738d9f9652
Microsoft Entra Joined Device Local Administrator|9f06204d-73c1-4d4c-880a-6edb90606fd8
Microsoft Graph Data Connect Administrator|ee67aa9c-e510-4759-b906-227085a7fd4d
Microsoft Hardware Warranty Administrator|1501b917-7653-4ff9-a4b5-203eaf33784f
Microsoft Hardware Warranty Specialist|281fe777-fb20-4fbb-b7a3-ccebce5b0d96
Network Administrator|d37c8bed-0711-4417-ba38-b4abe66ce4c2
Office Apps Administrator|2b745bdf-0803-4d80-aa65-822c4493daac
Organizational Branding Administrator|92ed04bf-c94a-4b82-9729-b799a7a4c178
Organizational Data Source Administrator|9d70768a-0cbc-4b4c-aea3-2e124b2477f4
Organizational Messages Approver|e48398e2-f4bb-4074-8f31-4586725e205b
Organizational Messages Writer|507f53e4-4e52-4077-abd3-d2e1558b6ea2
Partner Tier1 Support|4ba39ca4-527c-499a-b93d-d9b492c50246
Partner Tier2 Support|e00e864a-17c5-4a4b-9c06-f5b95a8d5bd8
Password Administrator|966707d0-3269-4727-9be2-8c3a10f19b9d
People Administrator|024906de-61e5-49c8-8572-40335f1e0e10
Permissions Management Administrator|af78dc32-cf4d-46f9-ba4e-4428526346b5
Places Administrator|78b0ccd1-afc2-4f92-9116-b41aedd09592
Power Platform Administrator|11648597-926c-4cf3-9c36-bcebb0ba8dcc
Printer Administrator|644ef478-e28f-4e28-b9dc-3fdde9aa0b1f
Printer Technician|e8cef6f1-e4bd-4ea8-bc07-4b8d950f4477
Privileged Authentication Administrator|7be44c8a-adaf-4e2a-84d6-ab2649e08a13
Privileged Role Administrator|e8611ab8-c189-46e8-94e1-60213ab1f814
Purview Workload Content Administrator|3f04f91a-4ad7-4bd3-bcfa-49882ea1a88a
Purview Workload Content Reader|e07494ad-1654-4dd2-922e-6f81a71bf00f
Purview Workload Content Writer|02d5655b-c1cf-4e5f-98da-5fb919085bf6
Reports Reader|4a5d8f65-41da-4de4-8968-e035b65339cf
Resource Policy Administrator|c0c46a03-c257-4f91-ab71-3c7e59c89d97
Resource Policy Evaluator|1dae4b79-8aea-40ab-9ad0-30d3ab1fa9c1
Resource Policy Reader|311877b7-9a2e-4337-81c2-068a250eaa22
Search Administrator|0964bb5e-9bdb-4d7b-ac29-58e794862a40
Search Editor|8835291a-918c-4fd7-a9ce-faa49f0cf7d9
Security Administrator|194ae4cb-b126-40b2-bd5b-6091b380977d
Security Operator|5f2222b1-57c3-48ba-8ad5-d4759f1fde6f
Security Reader|5d6b6bb7-de71-4623-b4af-96380a352509
Service Support Administrator|f023fd81-a637-4b56-95fd-791ac0226033
SharePoint Administrator|f28a1f50-f6e7-4571-818b-6a12f2af6b6c
SharePoint Advanced Management Administrator|99009c4a-3b3f-4957-82a9-9d35e12db77e
SharePoint Backup Administrator|9d3e04ba-3ee4-4d1b-a3a7-9aef423a09be
SharePoint Embedded Administrator|1a7d78b6-429f-476b-b8eb-35fb715fffd4
Skype for Business Administrator|75941009-915a-4869-abe7-691bff18279e
Teams Administrator|69091246-20e8-4a56-aa4d-066075b2a7a8
Teams Communications Administrator|baf37b3a-610e-45da-9e62-d9d1e5e8914b
Teams Communications Support Engineer|f70938a0-fc10-4177-9e90-2178f8765737
Teams Communications Support Specialist|fcf91098-03e3-41a9-b5ba-6f0ec8188a12
Teams Devices Administrator|3d762c5a-1b6c-493f-843e-55a3b42923d4
Teams External Collaboration Administrator|2fe872fb-daa8-4afc-8f6c-53c4565cfef4
Teams Reader|1076ac91-f3d9-41a7-a339-dcdf5f480acc
Teams Telephony Administrator|aa38014f-0993-46e9-9b45-30501a20909d
Tenant Creator|112ca1a2-15ad-4102-995e-45b0bc479a6a
Tenant Governance Administrator|1981f584-96e9-4a6f-95b0-f522373f8fae
Tenant Governance Reader|e0a4caa6-fe82-443f-b92f-d87341d17b2e
Tenant Governance Relationship Administrator|b8e31d83-1534-480f-9b10-0338ded51b7e
Tenant Governance Relationship Reader|124577f8-48ed-456a-839f-13b419002e33
Usage Summary Reports Reader|75934031-6c7e-415a-99d7-48dbd49e875e
User Administrator|fe930be7-5e62-47db-91af-98c3a49a38b1
User Experience Success Manager|27460883-1df1-4691-b032-3b79643e5e63
Virtual Visits Administrator|e300d9e7-4a2b-4295-9eff-f1c78b36cc98
Viva Glint Tenant Administrator|0ec3f692-38d6-4d14-9e69-0377ca7797ad
Viva Goals Administrator|92b086b3-e367-4ef2-b869-1de128fb986e
Viva Pulse Administrator|87761b17-1ed2-4af3-9acd-92a150038160
Windows 365 Administrator|11451d60-acb2-45eb-a7d6-43d0f0125c13
Windows Update Deployment Administrator|32696413-001a-46ae-978c-ce0f6b3620d2
Yammer Administrator|810a2642-a034-447f-a5e8-41beaa378541
'@
    $BuiltInDirectoryRoleNames = @{}
    foreach ($roleLine in ($BuiltInDirectoryRoleTable -split '[\r\n]+')) {
        $roleParts = $roleLine.Split('|')
        if ($roleParts.Count -eq 2) {
            $BuiltInDirectoryRoleNames[$roleParts[1].Trim().ToLowerInvariant()] = $roleParts[0].Trim()
        }
    }

    # Authentication option checks run once, before any tenant is touched.
    $useCertificateAuth = (-not [string]::IsNullOrWhiteSpace($CertificateThumbprint)) -or (-not [string]::IsNullOrWhiteSpace($CertificateName))
    if ($useCertificateAuth -and $UseDeviceCode) {
        throw [System.ArgumentException]::new('-UseDeviceCode cannot be combined with -CertificateThumbprint or -CertificateName.')
    }
    if (-not [string]::IsNullOrWhiteSpace($CertificateThumbprint) -and -not [string]::IsNullOrWhiteSpace($CertificateName)) {
        throw [System.ArgumentException]::new('Specify either -CertificateThumbprint or -CertificateName, not both.')
    }
    if ($useCertificateAuth -and [string]::IsNullOrWhiteSpace($ClientId)) {
        throw [System.ArgumentException]::new('Certificate authentication requires -ClientId (the application registration).')
    }

    $transcriptStarted = $false
    $moduleChecked = $false
    $processedTenants = 0
    $skippedTenants = 0
    $failedTenants = 0
    $tenantFailures = [System.Collections.Generic.List[string]]::new()
    $degradedTenants = [System.Collections.Generic.List[string]]::new()
    $totalStopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    #endregion Configuration

    #region Helper functions
    function Write-StatusMessage {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [AllowEmptyString()]
            [string]$Message,

            [Parameter()]
            [ValidateSet('Info', 'Detail', 'Section')]
            [string]$Level = 'Info'
        )

        $prefix = switch ($Level) {
            'Info'    { '[INFO] ' }
            'Section' { '' }
            default   { '  ' }
        }
        Write-Information -MessageData ('{0}{1}' -f $prefix, $Message) -InformationAction Continue
    }

    function Get-SafePropertyValue {
        # Plain helper (no [CmdletBinding()]) avoids advanced-function overhead inside
        # tight loops while safely reading properties from both Hashtables and
        # PSCustomObjects under Set-StrictMode -Version Latest.
        param(
            [object]$InputObject,
            [string]$Name
        )

        if ($null -eq $InputObject) {
            return $null
        }

        if ($InputObject -is [System.Collections.IDictionary]) {
            if ($InputObject.Contains($Name)) {
                return $InputObject[$Name]
            }
            foreach ($key in $InputObject.Keys) {
                if ([string]::Equals([string]$key, $Name, [System.StringComparison]::OrdinalIgnoreCase)) {
                    return $InputObject[$key]
                }
            }
            return $null
        }

        $prop = $InputObject.PSObject.Properties[$Name]
        if ($null -ne $prop) {
            return $prop.Value
        }

        return $null
    }

    function Get-OutputPathWithSuffix {
        [CmdletBinding()]
        [OutputType([string])]
        param(
            [Parameter(Mandatory = $true)]
            [ValidateNotNullOrEmpty()]
            [string]$Path,

            [Parameter(Mandatory = $true)]
            [ValidateNotNullOrEmpty()]
            [string]$Suffix
        )

        # Build sibling path safely even when extension is missing or path has spaces.
        $parent = [System.IO.Path]::GetDirectoryName($Path)
        if ([string]::IsNullOrWhiteSpace($parent)) {
            $parent = (Get-Location).Path
        }
        $baseName = [System.IO.Path]::GetFileNameWithoutExtension($Path)
        if ([string]::IsNullOrWhiteSpace($baseName)) {
            $baseName = 'security-data'
        }
        $ext = [System.IO.Path]::GetExtension($Path)
        if ([string]::IsNullOrWhiteSpace($ext)) {
            $ext = '.json'
        }
        return (Join-Path -Path $parent -ChildPath ('{0}{1}{2}' -f $baseName, $Suffix, $ext))
    }

    function Resolve-UserPath {
        # Expands a leading ~ and resolves relative paths against the PowerShell location (not the process working
        # directory) so System.IO calls and PowerShell cmdlets agree. Does not require the path to exist.
        [CmdletBinding()]
        [OutputType([string])]
        param(
            [Parameter(Mandatory = $true)]
            [AllowEmptyString()]
            [string]$Path
        )

        if ([string]::IsNullOrWhiteSpace($Path)) {
            return $Path
        }

        $expanded = $Path.Trim()
        if ($expanded -eq '~' -or $expanded.StartsWith('~/') -or $expanded.StartsWith('~\')) {
            $homeDir = [System.Environment]::GetFolderPath([System.Environment+SpecialFolder]::UserProfile)
            if ([string]::IsNullOrWhiteSpace($homeDir)) {
                $homeDir = $HOME
            }
            $expanded = $homeDir.TrimEnd('/', '\') + $expanded.Substring(1)
        }

        $provider = $null
        $drive = $null
        $resolved = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($expanded, [ref]$provider, [ref]$drive)
        if ($null -ne $provider -and $provider.Name -ne 'FileSystem') {
            # The current location is on a non-file-system drive (for example HKLM:). Anchor relative paths to the
            # file-system location instead.
            if ($expanded -match '^[^\\/:]+:') {
                throw [System.ArgumentException]::new("Path '$Path' must be a file system path.")
            }
            $fileSystemRoot = (Get-Location -PSProvider FileSystem).Path
            $resolved = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath((Join-Path -Path $fileSystemRoot -ChildPath $expanded))
        }
        return $resolved
    }

    function Resolve-TenantDataFilePath {
        [CmdletBinding()]
        [OutputType([string])]
        param(
            [Parameter(Mandatory = $true)]
            [string]$TargetTenant,

            [Parameter()]
            [AllowEmptyString()]
            [string]$RequestedPath,

            [Parameter()]
            [int]$TenantSequence = 1
        )

        $timestamp = (Get-Date).ToString('yyyyMMdd_HHmmss')
        $sanitizedTenant = $TargetTenant -replace '[^a-zA-Z0-9]', '-'
        $defaultLeaf = '{0}_ss_{1}.json' -f $sanitizedTenant, $timestamp

        if ([string]::IsNullOrWhiteSpace($RequestedPath)) {
            $baseDir = (Get-Location -PSProvider FileSystem).Path
            if ([string]::IsNullOrWhiteSpace($baseDir)) {
                $baseDir = $PSScriptRoot
            }
            return (Join-Path -Path $baseDir -ChildPath $defaultLeaf)
        }

        $resolvedPath = Resolve-UserPath -Path $RequestedPath

        # An existing directory, or a path that ends in a directory separator, receives the generated file name.
        if ((Test-Path -LiteralPath $resolvedPath -PathType Container) -or $RequestedPath.TrimEnd().EndsWith('/') -or $RequestedPath.TrimEnd().EndsWith('\')) {
            return (Join-Path -Path $resolvedPath -ChildPath $defaultLeaf)
        }

        # Subsequent tenants in a pipeline run must not overwrite the first tenant's file.
        if ($TenantSequence -gt 1) {
            return (Get-OutputPathWithSuffix -Path $resolvedPath -Suffix ('_{0}' -f $sanitizedTenant))
        }

        return $resolvedPath
    }

    function Write-JsonFile {
        [CmdletBinding()]
        [OutputType([long])]
        param(
            [Parameter(Mandatory = $true)]
            [object]$InputObject,

            [Parameter(Mandatory = $true)]
            [ValidateNotNullOrEmpty()]
            [string]$FilePath,

            [Parameter()]
            [int]$Depth = 12
        )

        $resolvedTarget = Resolve-UserPath -Path $FilePath
        $parentDir = [System.IO.Path]::GetDirectoryName($resolvedTarget)
        if (-not [string]::IsNullOrWhiteSpace($parentDir) -and -not (Test-Path -LiteralPath $parentDir -PathType Container)) {
            New-Item -ItemType Directory -Path $parentDir -Force -ErrorAction Stop | Out-Null
            Write-Verbose "Created output directory '$parentDir'."
        }

        # PowerShell 5.1 and 7 differ on BOM defaults, so write UTF-8 without BOM explicitly.
        $jsonText = $InputObject | ConvertTo-Json -Depth $Depth
        $utf8NoBom = [System.Text.UTF8Encoding]::new($false)
        [System.IO.File]::WriteAllText($resolvedTarget, $jsonText, $utf8NoBom)
        return ([System.IO.FileInfo]::new($resolvedTarget)).Length
    }

    function Save-PartialData {
        [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
        param(
            [Parameter(Mandatory = $true)]
            [object]$SecurityData,

            [Parameter(Mandatory = $true)]
            [ValidateNotNullOrEmpty()]
            [string]$OutputPath,

            [Parameter(Mandatory = $true)]
            [ValidateNotNullOrEmpty()]
            [string]$Stage
        )

        try {
            $checkpointFile = Get-OutputPathWithSuffix -Path $OutputPath -Suffix '_partial'
            if ($PSCmdlet.ShouldProcess($checkpointFile, "Save recovery checkpoint for stage '$Stage'")) {
                $bytes = Write-JsonFile -InputObject $SecurityData -FilePath $checkpointFile -Depth 12
                $sizeKB = [math]::Round($bytes / 1KB, 2)
                Write-Debug "[Save-PartialData] Recovery checkpoint updated at stage '$Stage': $checkpointFile ($sizeKB KB)"
                Write-Verbose "Saved recovery checkpoint ($sizeKB KB) after stage '$Stage': $checkpointFile"
            }
        }
        catch {
            Write-Warning "Could not save partial recovery checkpoint at stage '$Stage': $($_.Exception.Message)"
        }
    }

    function ConvertTo-RetryAfterDelay {
        # Retry-After is either delta-seconds or an HTTP date (RFC 9110). Returns whole seconds to wait, or $null.
        [CmdletBinding()]
        [OutputType([int])]
        param(
            [Parameter()]
            [AllowNull()]
            [object]$Value,

            [Parameter()]
            [System.DateTimeOffset]$Now = [System.DateTimeOffset]::UtcNow
        )

        $text = ([string]$Value).Trim()
        if ([string]::IsNullOrWhiteSpace($text)) {
            return $null
        }
        $culture = [System.Globalization.CultureInfo]::InvariantCulture
        $seconds = 0
        if ([int]::TryParse($text, [System.Globalization.NumberStyles]::None, $culture, [ref]$seconds)) {
            return $seconds
        }
        $when = [System.DateTimeOffset]::MinValue
        $styles = [System.Globalization.DateTimeStyles]::AssumeUniversal -bor [System.Globalization.DateTimeStyles]::AllowWhiteSpaces
        if ([System.DateTimeOffset]::TryParse($text, $culture, $styles, [ref]$when)) {
            $delta = [math]::Ceiling(($when - $Now).TotalSeconds)
            return [int][math]::Max(0, [math]::Min($delta, [double][int]::MaxValue))
        }
        return $null
    }

    function Get-GraphErrorSummary {
        param([System.Management.Automation.ErrorRecord]$ErrorRecord)

        $httpStatus = $null
        $graphCode = $null
        $graphMessage = $null
        $retryAfterSeconds = $null

        $exception = $ErrorRecord.Exception
        $respProp = if ($null -ne $exception) { $exception.PSObject.Properties['Response'] } else { $null }
        $response = if ($null -ne $respProp) { $respProp.Value } else { $null }

        if ($null -ne $response) {
            $statusProp = $response.PSObject.Properties['StatusCode']
            if ($null -ne $statusProp -and $null -ne $statusProp.Value) {
                try {
                    $httpStatus = [int]$statusProp.Value
                }
                catch {
                    Write-Debug "Could not cast HTTP StatusCode '$($statusProp.Value)' to integer: $($_.Exception.Message)"
                }
            }

            $headersProp = $response.PSObject.Properties['Headers']
            if ($null -ne $headersProp -and $null -ne $headersProp.Value) {
                try {
                    $headers = $headersProp.Value
                    $rawRetry = $null
                    if ($headers -is [System.Collections.IDictionary] -and $headers.Contains('Retry-After')) {
                        $rawRetry = $headers['Retry-After']
                    }
                    elseif ($null -ne $headers.PSObject.Methods['TryGetValues']) {
                        $values = $null
                        if ($headers.TryGetValues('Retry-After', [ref]$values)) {
                            $rawRetry = $values | Select-Object -First 1
                        }
                    }
                    if ($null -ne $rawRetry) {
                        $retryAfterSeconds = ConvertTo-RetryAfterDelay -Value (@($rawRetry)[0])
                    }
                }
                catch {
                    Write-Debug "Could not inspect Retry-After header: $($_.Exception.Message)"
                }
            }
        }

        $detailsMessage = if ($null -ne $ErrorRecord.ErrorDetails) { $ErrorRecord.ErrorDetails.Message } else { $null }
        if (-not [string]::IsNullOrWhiteSpace($detailsMessage)) {
            try {
                $parsedErr = $detailsMessage | ConvertFrom-Json
                $errNode = Get-SafePropertyValue -InputObject $parsedErr -Name 'error'
                if ($null -ne $errNode) {
                    $graphCode = [string](Get-SafePropertyValue -InputObject $errNode -Name 'code')
                    $graphMessage = [string](Get-SafePropertyValue -InputObject $errNode -Name 'message')
                    if ($null -eq $httpStatus) {
                        switch ($graphCode) {
                            'TooManyRequests'    { $httpStatus = 429 }
                            'ServiceUnavailable' { $httpStatus = 503 }
                            'GatewayTimeout'     { $httpStatus = 504 }
                        }
                    }
                }
            }
            catch {
                Write-Debug "ErrorDetails payload was not JSON: $($_.Exception.Message)"
            }
        }

        if ($null -eq $httpStatus -and $null -ne $exception) {
            if ($exception.Message -match '\b(408|429|500|502|503|504)\b') {
                $httpStatus = [int]$Matches[1]
            }
        }

        return [pscustomobject]@{
            HttpStatusCode    = $httpStatus
            GraphErrorCode    = $graphCode
            GraphErrorMessage = $graphMessage
            RetryAfterSeconds = $retryAfterSeconds
            ExceptionMessage  = if ($null -ne $exception) { $exception.Message } else { [string]$ErrorRecord }
        }
    }

    function Invoke-MgGraphRequestWithRetry {
        # Microsoft.Graph.Authentication 2.x already retries 429/5xx inside Invoke-MgGraphRequest and that handler
        # cannot be switched off, so the attempts below only apply after the SDK has given up. Delays are capped and
        # jittered so several runs do not retry in lock-step.
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [ValidateNotNullOrEmpty()]
            [string]$Uri,

            [Parameter()]
            [ValidateRange(0, 10)]
            [int]$RetryLimit = $MaxRetries,

            [Parameter()]
            [ValidateRange(100, 60000)]
            [int]$BaseBackoffMs = $InitialBackoffMs
        )

        $attempt = 0
        while ($true) {
            try {
                Write-Debug "[Invoke-MgGraphRequestWithRetry] GET $Uri (attempt $($attempt + 1)/$($RetryLimit + 1))"
                $requestParams = @{
                    Uri         = $Uri
                    Method      = 'GET'
                    ErrorAction = 'Stop'
                }
                return (Invoke-MgGraphRequest @requestParams)
            }
            catch {
                $errInfo = Get-GraphErrorSummary -ErrorRecord $_
                $isTransient = ($null -ne $errInfo.HttpStatusCode) -and ($TransientStatusCodes -contains $errInfo.HttpStatusCode)

                if ($isTransient -and $attempt -lt $RetryLimit) {
                    $attempt++
                    if ($null -ne $errInfo.RetryAfterSeconds) {
                        $delayMs = [int][Math]::Min([double]$errInfo.RetryAfterSeconds * 1000, [double]$MaxRetryAfterMs)
                        $delayLabel = '{0:N1}s (from Retry-After header)' -f ($delayMs / 1000.0)
                    }
                    else {
                        $baseDelayMs = [Math]::Min([double]$BaseBackoffMs * [Math]::Pow(2, $attempt - 1), [double]$MaxBackoffMs)
                        $jitterMs = Get-Random -Minimum 0 -Maximum ([int]($baseDelayMs * 0.25) + 1)
                        $delayMs = [int]($baseDelayMs + $jitterMs)
                        $delayLabel = '{0:N1}s' -f ($delayMs / 1000.0)
                    }

                    Write-Warning "Transient Microsoft Graph HTTP $($errInfo.HttpStatusCode) on '$Uri'. Retrying in $delayLabel (attempt $attempt of $RetryLimit)."
                    Start-Sleep -Milliseconds $delayMs
                    continue
                }

                $guidance = ''
                if ($errInfo.GraphErrorCode -in @('Authorization_RequestDenied', 'Forbidden') -or $errInfo.HttpStatusCode -eq 403) {
                    $guidance = " Ensure the signed-in principal has admin consent for: $($RequiredScopes -join ', ')."
                }
                $detailSuffix = if (-not [string]::IsNullOrWhiteSpace($errInfo.GraphErrorCode)) {
                    " [$($errInfo.GraphErrorCode): $($errInfo.GraphErrorMessage)]"
                }
                else {
                    ''
                }

                throw [System.InvalidOperationException]::new(
                    "Microsoft Graph GET '$Uri' failed: $($errInfo.ExceptionMessage)$detailSuffix.$guidance",
                    $_.Exception
                )
            }
        }
    }

    function Invoke-GraphCollection {
        [CmdletBinding()]
        [OutputType([object[]])]
        param(
            [Parameter(Mandatory = $true)]
            [ValidateNotNullOrEmpty()]
            [string]$Uri,

            [Parameter()]
            [ValidateRange(0, 10)]
            [int]$RetryLimit = $MaxRetries,

            [Parameter()]
            [ValidateRange(100, 60000)]
            [int]$BaseBackoffMs = $InitialBackoffMs,

            [Parameter()]
            [switch]$AllowPartialResults,

            [Parameter()]
            [System.Collections.IDictionary]$CollectionState
        )

        # Generic List avoids O(n^2) array reallocation across multi-page endpoints
        # (benchmarked at 28 ms vs 657 ms for array += across 500 pages / 50k items).
        $collected = [System.Collections.Generic.List[object]]::new()
        $nextUri = $Uri
        $pageCount = 0

        Write-Verbose "Requesting Graph collection: $Uri"

        while (-not [string]::IsNullOrWhiteSpace($nextUri)) {
            $pageCount++
            if ($pageCount -gt $MaxPaginationPages) {
                throw [System.IO.InvalidDataException]::new(
                    "Aborted pagination on '$Uri' after $MaxPaginationPages pages to guard against a cyclic '@odata.nextLink'."
                )
            }

            try {
                $pageTimer = [System.Diagnostics.Stopwatch]::StartNew()
                $resp = Invoke-MgGraphRequestWithRetry -Uri $nextUri -RetryLimit $RetryLimit -BaseBackoffMs $BaseBackoffMs
                $pageTimer.Stop()

                $pageValues = Get-SafePropertyValue -InputObject $resp -Name 'value'
                $pageItemCount = 0
                if ($null -ne $pageValues) {
                    if ($pageValues -is [System.Collections.IDictionary] -or $pageValues -is [string] -or $pageValues -isnot [System.Collections.IEnumerable]) {
                        $collected.Add($pageValues)
                        $pageItemCount = 1
                    }
                    else {
                        foreach ($entry in $pageValues) {
                            $collected.Add($entry)
                            $pageItemCount++
                        }
                    }
                }

                Write-Verbose ("Page {0} retrieved {1} items in {2:N1}s (running total: {3})." -f $pageCount, $pageItemCount, $pageTimer.Elapsed.TotalSeconds, $collected.Count)
                $rawNext = Get-SafePropertyValue -InputObject $resp -Name '@odata.nextLink'
                $nextUri = if (-not [string]::IsNullOrWhiteSpace([string]$rawNext)) { [string]$rawNext } else { $null }
            }
            catch {
                # A failure on the first page means nothing was collected, so it is never swallowed.
                if ($AllowPartialResults -and $pageCount -gt 1) {
                    Write-Warning "Collection interrupted on page $pageCount ('$nextUri'); returning $($collected.Count) partial items: $($_.Exception.Message)"
                    if ($null -ne $CollectionState) {
                        $CollectionState['Partial'] = $true
                        $CollectionState['Error'] = "Interrupted on page $pageCount after $($collected.Count) items: $($_.Exception.Message)"
                    }
                    break
                }
                throw
            }
        }

        $finalArray = $collected.ToArray()
        Write-Output -InputObject $finalArray -NoEnumerate
    }

    function Test-TenantSessionMatch {
        [CmdletBinding()]
        [OutputType([pscustomobject])]
        param(
            [Parameter(Mandatory = $true)]
            [object]$Context,

            [Parameter(Mandatory = $true)]
            [string]$TargetTenant,

            [Parameter(Mandatory = $true)]
            [string[]]$NeededScopes,

            [Parameter(Mandatory = $true)]
            [string]$BaseUri
        )

        $ctxTenantId = [string](Get-SafePropertyValue -InputObject $Context -Name 'TenantId')
        if ([string]::IsNullOrWhiteSpace($ctxTenantId)) {
            return [pscustomobject]@{ Matches = $false; Reason = 'Active Graph context has no TenantId.' }
        }

        # Verify all required delegated scopes are present when Scopes is populated.
        # App-only contexts expose AuthType = 'AppOnly' and may leave Scopes empty.
        $authType = [string](Get-SafePropertyValue -InputObject $Context -Name 'AuthType')
        $ctxScopes = @(Get-SafePropertyValue -InputObject $Context -Name 'Scopes')
        if ($authType -ne 'AppOnly' -and $ctxScopes.Count -gt 0) {
            $scopeSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            foreach ($s in $ctxScopes) {
                if (-not [string]::IsNullOrWhiteSpace([string]$s)) {
                    $null = $scopeSet.Add([string]$s)
                }
            }

            foreach ($req in $NeededScopes) {
                $rwEquivalent = $req -replace '\.Read\.All$', '.ReadWrite.All'
                if (-not ($scopeSet.Contains($req) -or $scopeSet.Contains($rwEquivalent))) {
                    return [pscustomobject]@{
                        Matches = $false
                        Reason  = "Active session is missing required permission scope '$req'."
                    }
                }
            }
        }

        # Check GUID match directly first to avoid an unnecessary call when a GUID was supplied;
        # still call /organization once below to verify Graph API health in a single round-trip.
        $orgUri = '{0}/v1.0/organization?$select=id,displayName,verifiedDomains' -f $BaseUri
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $orgResp = Invoke-MgGraphRequestWithRetry -Uri $orgUri
        $sw.Stop()

        $orgs = @(Get-SafePropertyValue -InputObject $orgResp -Name 'value')
        $firstOrg = if ($orgs.Count -gt 0) { $orgs[0] } else { $null }
        $orgId = [string](Get-SafePropertyValue -InputObject $firstOrg -Name 'id')

        $domainSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        $defaultDomain = $null
        $verifiedDomains = @(Get-SafePropertyValue -InputObject $firstOrg -Name 'verifiedDomains')
        foreach ($dom in $verifiedDomains) {
            $domName = [string](Get-SafePropertyValue -InputObject $dom -Name 'name')
            if (-not [string]::IsNullOrWhiteSpace($domName)) {
                $null = $domainSet.Add($domName)
                if ([bool](Get-SafePropertyValue -InputObject $dom -Name 'isDefault')) {
                    $defaultDomain = $domName
                }
            }
        }

        $trimmedTarget = $TargetTenant.Trim()
        $tenantMatches = (
            [string]::Equals($ctxTenantId, $trimmedTarget, [System.StringComparison]::OrdinalIgnoreCase) -or
            [string]::Equals($orgId, $trimmedTarget, [System.StringComparison]::OrdinalIgnoreCase) -or
            $domainSet.Contains($trimmedTarget)
        )

        if (-not $tenantMatches) {
            $connectedLabel = if ($defaultDomain) { $defaultDomain } else { $ctxTenantId }
            return [pscustomobject]@{
                Matches   = $false
                Reason    = "Currently connected to '$connectedLabel' instead of '$trimmedTarget'."
                LatencyMs = [math]::Round($sw.Elapsed.TotalMilliseconds, 0)
            }
        }

        return [pscustomobject]@{
            Matches       = $true
            DefaultDomain = $defaultDomain
            LatencyMs     = [math]::Round($sw.Elapsed.TotalMilliseconds, 0)
        }
    }

    function Get-GraphPrincipalLabel {
        # Delegated sessions expose Account. App-only certificate sessions leave
        # Account empty; AppName and ClientId still identify the principal.
        param(
            [object]$Context
        )

        $account = [string](Get-SafePropertyValue -InputObject $Context -Name 'Account')
        if (-not [string]::IsNullOrWhiteSpace($account)) {
            return $account.Trim()
        }

        # A user-provided access token (or any other non-app-only session type) has no Account to show.
        $authType = [string](Get-SafePropertyValue -InputObject $Context -Name 'AuthType')
        if (-not [string]::IsNullOrWhiteSpace($authType) -and $authType -ne 'AppOnly') {
            return ('Signed-in session [{0}]' -f $authType.Trim())
        }

        $appName = [string](Get-SafePropertyValue -InputObject $Context -Name 'AppName')
        if ([string]::IsNullOrWhiteSpace($appName)) {
            $appName = 'Unknown application'
        }
        $clientId = [string](Get-SafePropertyValue -InputObject $Context -Name 'ClientId')
        if ([string]::IsNullOrWhiteSpace($clientId)) {
            $clientId = 'unknown-client-id'
        }

        return ('{0} ({1}) [AppOnly]' -f $appName.Trim(), $clientId.Trim())
    }

    function Connect-TargetTenantGraph {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [string]$TargetTenant,

            [Parameter(Mandatory = $true)]
            [string[]]$Scopes,

            [Parameter(Mandatory = $true)]
            [string]$BaseUri,

            [Parameter()]
            [switch]$Force,

            [Parameter()]
            [switch]$DeviceCode,

            [Parameter()]
            [string]$AppClientId,

            [Parameter()]
            [string]$Thumbprint,

            [Parameter()]
            [string]$CertName,

            [Parameter()]
            [string]$EnvironmentName
        )

        $wantCertificate = (-not [string]::IsNullOrWhiteSpace($Thumbprint)) -or (-not [string]::IsNullOrWhiteSpace($CertName))

        if (-not (Get-Module -Name $RequiredModuleName)) {
            Write-Verbose "Loading module '$RequiredModuleName'."
            try {
                Import-Module -Name $RequiredModuleName -ErrorAction Stop | Out-Null
            }
            catch {
                throw [System.InvalidOperationException]::new(
                    "Could not load '$RequiredModuleName'. Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser",
                    $_.Exception
                )
            }
        }

        $context = Get-MgContext -ErrorAction SilentlyContinue
        $needsConnect = $true

        if ($Force -and $null -ne $context) {
            Write-Verbose 'ForceReconnect specified; disconnecting existing Microsoft Graph session.'
            Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
            $context = $null
        }
        elseif ($null -ne $context) {
            try {
                $matchResult = Test-TenantSessionMatch -Context $context -TargetTenant $TargetTenant -NeededScopes $Scopes -BaseUri $BaseUri
                $sessionMatches = [bool]$matchResult.Matches
                $mismatchReason = if ($sessionMatches) { $null } else { [string]$matchResult.Reason }

                # An existing session must also agree with the requested authentication method.
                if ($sessionMatches -and $wantCertificate -and ([string](Get-SafePropertyValue -InputObject $context -Name 'AuthType') -ne 'AppOnly')) {
                    $sessionMatches = $false
                    $mismatchReason = 'Active session is not an app-only session but certificate authentication was requested.'
                }
                if ($sessionMatches -and -not [string]::IsNullOrWhiteSpace($AppClientId)) {
                    $activeClientId = [string](Get-SafePropertyValue -InputObject $context -Name 'ClientId')
                    if (-not [string]::IsNullOrWhiteSpace($activeClientId) -and -not [string]::Equals($activeClientId, $AppClientId, [System.StringComparison]::OrdinalIgnoreCase)) {
                        $sessionMatches = $false
                        $mismatchReason = "Active session uses application '$activeClientId' instead of '$AppClientId'."
                    }
                }

                if ($sessionMatches -and -not [string]::IsNullOrWhiteSpace($EnvironmentName)) {
                    $activeEnvironment = [string](Get-SafePropertyValue -InputObject $context -Name 'Environment')
                    if (-not [string]::IsNullOrWhiteSpace($activeEnvironment) -and -not [string]::Equals($activeEnvironment, $EnvironmentName, [System.StringComparison]::OrdinalIgnoreCase)) {
                        $sessionMatches = $false
                        $mismatchReason = "Active session is in the '$activeEnvironment' cloud instead of '$EnvironmentName'."
                    }
                }
                if ($sessionMatches) {
                    $sessionLabel = Get-GraphPrincipalLabel -Context $context
                    Write-StatusMessage -Message "Reusing active Microsoft Graph session ($sessionLabel, API health check $($matchResult.LatencyMs) ms)."
                    $needsConnect = $false
                }
                else {
                    Write-Warning "$mismatchReason Reconnecting to '$TargetTenant'."
                    Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
                }
            }
            catch {
                Write-Verbose "Could not validate existing Graph session ($($_.Exception.Message)); reconnecting."
                Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
            }
        }

        if ($needsConnect) {
            $connectParams = @{
                TenantId    = $TargetTenant
                NoWelcome   = $true
                ErrorAction = 'Stop'
            }
            if (-not [string]::IsNullOrWhiteSpace($EnvironmentName)) {
                $connectParams['Environment'] = $EnvironmentName
            }
            if ($wantCertificate) {
                # Application permissions come from the app registration, so no -Scopes here.
                $connectParams['ClientId'] = $AppClientId
                if (-not [string]::IsNullOrWhiteSpace($Thumbprint)) {
                    $connectParams['CertificateThumbprint'] = $Thumbprint
                }
                else {
                    $connectParams['CertificateName'] = $CertName
                }
                Write-StatusMessage -Message "Connecting to Microsoft Graph for '$TargetTenant' with certificate authentication (application $AppClientId)..."
            }
            else {
                $connectParams['Scopes'] = $Scopes
                if (-not [string]::IsNullOrWhiteSpace($AppClientId)) {
                    $connectParams['ClientId'] = $AppClientId
                }
                if ($DeviceCode) {
                    $connectParams['UseDeviceCode'] = $true
                    Write-StatusMessage -Message "Connecting to Microsoft Graph for '$TargetTenant' with device-code sign-in. Follow the instructions shown below..."
                }
                else {
                    Write-StatusMessage -Message "Connecting to Microsoft Graph for '$TargetTenant'. Complete any sign-in prompt..."
                }
            }
            Connect-MgGraph @connectParams | Out-Null
            $context = Get-MgContext -ErrorAction Stop
            if ($null -eq $context -or [string]::IsNullOrWhiteSpace([string]$context.TenantId)) {
                throw [System.InvalidOperationException]::new(
                    "Microsoft Graph sign-in completed without returning a valid tenant context for '$TargetTenant'."
                )
            }

            $healthTimer = [System.Diagnostics.Stopwatch]::StartNew()
            $null = Invoke-MgGraphRequestWithRetry -Uri ('{0}/v1.0/organization?$select=id' -f $BaseUri)
            $healthTimer.Stop()
            $latencyMs = [math]::Round($healthTimer.Elapsed.TotalMilliseconds, 0)
            $sessionLabel = Get-GraphPrincipalLabel -Context $context
            Write-StatusMessage -Message "Connected as '$sessionLabel' (Graph API responded in $latencyMs ms)."
            if ($latencyMs -gt 5000) {
                Write-Warning "Slow Microsoft Graph response ($latencyMs ms); extraction may take longer than usual."
            }
        }

        return $context
    }

    function Get-SecureScoreData {
        # The server is asked for newest-first, but the result is always sorted client-side by createdDateTime so
        # Latest is the newest snapshot even when $orderby is ignored. When the first response is not newest-first
        # the full set (up to 90 days) is fetched so the trimmed history cannot be the oldest records.
        [CmdletBinding()]
        [OutputType([pscustomobject])]
        param(
            [Parameter()]
            [ValidateRange(1, 90)]
            [int]$HistoryCount = 5,

            [Parameter()]
            [string]$BaseUri = $NormalizedGraphBaseUri
        )

        $requestTop = [Math]::Max($HistoryCount, 3)
        $uri = '{0}/beta/security/secureScores?$top={1}&$orderby=createdDateTime%20desc' -f $BaseUri, $requestTop
        $reqResp = Invoke-MgGraphRequestWithRetry -Uri $uri
        $rawScores = @(@(Get-SafePropertyValue -InputObject $reqResp -Name 'value') | Where-Object { $null -ne $_ })
        if ($rawScores.Count -eq 0) {
            Write-Warning 'No Secure Score data was returned by Microsoft Graph.'
            return [pscustomobject]@{
                Latest          = $null
                History         = @()
                HistoryOrdering = 'None'
            }
        }

        $ordering = 'ServerOrdered'
        $keyed = [System.Collections.Generic.List[object]]::new()
        $index = 0
        foreach ($entry in $rawScores) {
            $stamp = ConvertTo-UtcDateTimeOffset -Value (Get-SafePropertyValue -InputObject $entry -Name 'createdDateTime')
            $keyed.Add([pscustomobject]@{
                    Entry = $entry
                    Date  = if ($null -ne $stamp) { $stamp } else { [System.DateTimeOffset]::MinValue }
                    Index = $index
                })
            $index++
        }

        $newestFirst = $true
        for ($i = 1; $i -lt $keyed.Count; $i++) {
            if ($keyed[$i].Date -gt $keyed[$i - 1].Date) {
                $newestFirst = $false
                break
            }
        }

        if (-not $newestFirst) {
            Write-Verbose 'Secure Score response was not newest-first; fetching up to 90 snapshots and sorting client-side.'
            $ordering = 'ClientSorted'
            $fullUri = '{0}/beta/security/secureScores?$top=90' -f $BaseUri
            try {
                $collected = Invoke-GraphCollection -Uri $fullUri
                $fullScores = @($collected | Where-Object { $null -ne $_ })
                if ($fullScores.Count -gt 0) {
                    $keyed = [System.Collections.Generic.List[object]]::new()
                    $index = 0
                    foreach ($entry in $fullScores) {
                        $stamp = ConvertTo-UtcDateTimeOffset -Value (Get-SafePropertyValue -InputObject $entry -Name 'createdDateTime')
                        $keyed.Add([pscustomobject]@{
                                Entry = $entry
                                Date  = if ($null -ne $stamp) { $stamp } else { [System.DateTimeOffset]::MinValue }
                                Index = $index
                            })
                        $index++
                    }
                    $ordering = 'ClientSortedFullFetch'
                }
            }
            catch {
                Write-Warning "Could not fetch the full Secure Score history; sorting the first response only: $($_.Exception.Message)"
            }
        }

        $sortedEntries = @(
            $keyed |
                Sort-Object -Property @{ Expression = { $_.Date }; Descending = $true }, @{ Expression = { $_.Index }; Descending = $false } |
                ForEach-Object { $_.Entry }
        )
        $trimmedScores = @(
            if ($sortedEntries.Count -gt $HistoryCount) {
                $sortedEntries[0..($HistoryCount - 1)]
            }
            else {
                $sortedEntries
            }
        )

        return [pscustomobject]@{
            Latest          = $trimmedScores[0]
            History         = $trimmedScores
            HistoryOrdering = $ordering
        }
    }

    function ConvertTo-InvariantDouble {
        # Plain helper so [ref] parsing stays reliable on Windows PowerShell 5.1 and PowerShell 7.
        param(
            [object]$Value
        )

        if ($null -eq $Value) {
            return $null
        }
        if ($Value -is [double] -or $Value -is [float] -or $Value -is [decimal] -or $Value -is [int] -or $Value -is [long]) {
            return [double]$Value
        }

        $text = [string]$Value
        if ([string]::IsNullOrWhiteSpace($text)) {
            return $null
        }

        $parsed = [double]0
        $styles = [System.Globalization.NumberStyles]::Float -bor [System.Globalization.NumberStyles]::AllowThousands
        if ([double]::TryParse($text, $styles, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$parsed)) {
            return $parsed
        }
        return $null
    }

    function Add-ControlAssessmentProperty {
        param(
            [object]$InputObject,
            [string]$Name,
            [object]$Value
        )

        if ($null -eq $InputObject -or [string]::IsNullOrWhiteSpace($Name)) {
            return
        }

        if ($InputObject -is [System.Collections.IDictionary]) {
            $InputObject[$Name] = $Value
            return
        }

        $existing = $InputObject.PSObject.Properties[$Name]
        if ($null -ne $existing) {
            $existing.Value = $Value
            return
        }

        $InputObject | Add-Member -MemberType NoteProperty -Name $Name -Value $Value -Force
    }

    function ConvertTo-NormalizedCostImpact {
        # Compact output only. Graph returns mixed casing ("low", "MODERATE") and
        # sometimes "Medium" for the same band as Moderate. Known labels become
        # Low, Moderate, High, or Unknown. "Medium" (any casing, trimmed) maps to
        # Moderate. Any other non-empty value is kept title-cased: first character
        # upper-invariant, remainder lower-invariant ("CUSTOM" becomes "Custom").
        # Null and whitespace stay null.
        param(
            [object]$Value
        )

        if ($null -eq $Value) {
            return $null
        }

        $text = ([string]$Value).Trim()
        if ([string]::IsNullOrWhiteSpace($text)) {
            return $null
        }

        switch ($text.ToLowerInvariant()) {
            'low' { return 'Low' }
            'medium' { return 'Moderate' }
            'moderate' { return 'Moderate' }
            'high' { return 'High' }
            'unknown' { return 'Unknown' }
            default {
                if ($text.Length -eq 1) {
                    return $text.ToUpperInvariant()
                }
                return ($text.Substring(0, 1).ToUpperInvariant() + $text.Substring(1).ToLowerInvariant())
            }
        }
    }

    function ConvertTo-UtcDateTimeOffset {
        # Parses ISO strings, DateTime and DateTimeOffset values. Returns $null when the value is empty or unparseable.
        param(
            [object]$Value
        )

        if ($null -eq $Value) {
            return $null
        }
        if ($Value -is [System.DateTimeOffset]) {
            return $Value.ToUniversalTime()
        }
        if ($Value -is [datetime]) {
            $dateValue = $Value
            if ($dateValue.Kind -eq [System.DateTimeKind]::Unspecified) {
                $dateValue = [datetime]::SpecifyKind($dateValue, [System.DateTimeKind]::Utc)
            }
            return ([System.DateTimeOffset]$dateValue).ToUniversalTime()
        }

        $text = ([string]$Value).Trim()
        if ($text.Length -eq 0) {
            return $null
        }
        $parsed = [System.DateTimeOffset]::MinValue
        $styles = [System.Globalization.DateTimeStyles]::AssumeUniversal -bor [System.Globalization.DateTimeStyles]::AdjustToUniversal
        if ([System.DateTimeOffset]::TryParse($text, [System.Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$parsed)) {
            return $parsed
        }
        return $null
    }

    function ConvertTo-ControlStateKey {
        # Case-, spacing- and punctuation-insensitive key: 'Third Party', 'third-party' and 'ThirdParty' all map to 'thirdparty'.
        param(
            [object]$State
        )

        if ($null -eq $State) {
            return ''
        }
        return (([string]$State).Trim().ToLowerInvariant() -replace '[^a-z0-9]', '')
    }

    function Get-SecureScoreControlLatestState {
        # Returns the newest controlStateUpdates entry (by updatedDateTime; later array position breaks ties and
        # orders entries that have no timestamp). Graph keeps the whole history, so older entries must not count.
        param(
            [object]$Control
        )

        $updates = Get-SafePropertyValue -InputObject $Control -Name 'controlStateUpdates'
        $latestState = $null
        $latestStamp = $null
        if ($null -ne $updates -and $updates -isnot [string]) {
            $bestDate = [System.DateTimeOffset]::MinValue
            $bestIndex = -1
            $index = -1
            foreach ($update in @($updates)) {
                $index++
                if ($null -eq $update) {
                    continue
                }
                $updateState = [string](Get-SafePropertyValue -InputObject $update -Name 'state')
                if ([string]::IsNullOrWhiteSpace($updateState)) {
                    continue
                }
                $rawStamp = Get-SafePropertyValue -InputObject $update -Name 'updatedDateTime'
                $stamp = ConvertTo-UtcDateTimeOffset -Value $rawStamp
                $candidateDate = if ($null -ne $stamp) { $stamp } else { [System.DateTimeOffset]::MinValue }
                if ($bestIndex -lt 0 -or $candidateDate -ge $bestDate) {
                    $bestDate = $candidateDate
                    $bestIndex = $index
                    $latestState = $updateState.Trim()
                    $latestStamp = if ($null -ne $rawStamp) { [string]$rawStamp } else { $null }
                }
            }
        }

        return [pscustomobject]@{
            State           = $latestState
            UpdatedDateTime = $latestStamp
        }
    }

    function Test-SecureScoreControlAddressed {
        # A control is addressed only when its latest state is an addressed state (Ignored, ThirdParty, Reviewed or a
        # legacy alias). A control set back to Default is open again.
        param(
            [object]$Control,
            [System.Collections.Generic.HashSet[string]]$AddressedStates
        )

        $latest = Get-SecureScoreControlLatestState -Control $Control
        $key = ConvertTo-ControlStateKey -State $latest.State
        if ($key.Length -eq 0) {
            return $false
        }
        return $AddressedStates.Contains($key)
    }

    function Get-SecureScoreRankSortKey {
        # Microsoft leaves rank at 0 or null for some unscored Device controls.
        # Those must sort after a real rank so they do not crowd out higher-value gaps.
        param(
            [object]$Control
        )

        $rankValue = Get-SafePropertyValue -InputObject $Control -Name 'rank'
        if ($null -eq $rankValue) {
            return [int]::MaxValue
        }
        if ($rankValue -is [int] -or $rankValue -is [long] -or $rankValue -is [double] -or $rankValue -is [decimal] -or $rankValue -is [float]) {
            $numericRank = [double]$rankValue
            if ($numericRank -le 0) {
                return [int]::MaxValue
            }
            return [int][math]::Truncate($numericRank)
        }

        $rankText = ([string]$rankValue).Trim()
        if ([string]::IsNullOrWhiteSpace($rankText)) {
            return [int]::MaxValue
        }

        $parsedRank = 0
        $integerStyles = [System.Globalization.NumberStyles]::Integer
        if (-not [int]::TryParse($rankText, $integerStyles, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$parsedRank)) {
            return [int]::MaxValue
        }
        if ($parsedRank -le 0) {
            return [int]::MaxValue
        }
        return $parsedRank
    }

    function Protect-ControlStateUpdate {
        # -Redact: removes who changed a control state and the free-text comment, in place. The state and its
        # timestamp are kept because they decide whether a control is open.
        [CmdletBinding()]
        [OutputType([void])]
        param(
            [Parameter()]
            [AllowNull()]
            [object]$Control
        )

        foreach ($update in @(Get-SafePropertyValue -InputObject $Control -Name 'controlStateUpdates')) {
            if ($null -eq $update) {
                continue
            }
            foreach ($fieldName in @('updatedBy', 'comment')) {
                $fieldValue = Get-SafePropertyValue -InputObject $update -Name $fieldName
                if (-not [string]::IsNullOrWhiteSpace([string]$fieldValue)) {
                    Add-ControlAssessmentProperty -InputObject $update -Name $fieldName -Value $RedactedText
                }
            }
        }
    }

    function Get-SecureScoreControlProfile {
        [CmdletBinding()]
        [Alias('Get-SecureScoreControls')]
        [OutputType([pscustomobject])]
        param(
            [Parameter()]
            [string]$BaseUri = $NormalizedGraphBaseUri,

            [Parameter()]
            [object]$LatestSecureScore,

            [Parameter()]
            [switch]$ExcludeNotApplicable,

            [Parameter()]
            [switch]$Redact
        )

        $uri = '{0}/beta/security/secureScoreControlProfiles?$top=200' -f $BaseUri
        $controls = Invoke-GraphCollection -Uri $uri
        if ($Redact) {
            foreach ($redactControl in $controls) {
                Protect-ControlStateUpdate -Control $redactControl
            }
        }

        # Addressed-state lookup keyed by the normalised state name.
        $addressedSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
        foreach ($stateName in @($AddressedControlStates) + @($LegacyAddressedControlStateAliases)) {
            $null = $addressedSet.Add((ConvertTo-ControlStateKey -State $stateName))
        }

        # secureScore.controlScores[].controlName equals secureScoreControlProfile.id.
        $scoreByControlName = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
        $rawControlScores = $null
        if ($null -ne $LatestSecureScore) {
            $rawControlScores = Get-SafePropertyValue -InputObject $LatestSecureScore -Name 'controlScores'
        }
        foreach ($scoreEntry in @($rawControlScores)) {
            if ($null -eq $scoreEntry) {
                continue
            }
            $scoredName = ([string](Get-SafePropertyValue -InputObject $scoreEntry -Name 'controlName')).Trim()
            if ([string]::IsNullOrWhiteSpace($scoredName)) {
                continue
            }
            if (-not $scoreByControlName.ContainsKey($scoredName)) {
                $scoreByControlName[$scoredName] = $scoreEntry
            }
        }

        # Catalog profiles absent from the latest controlScores are not applicable.
        $profileById = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
        $applicableControls = [System.Collections.Generic.List[object]]::new()
        $notApplicableCount = 0
        foreach ($control in $controls) {
            $profileId = ([string](Get-SafePropertyValue -InputObject $control -Name 'id')).Trim()
            if ([string]::IsNullOrWhiteSpace($profileId) -or -not $scoreByControlName.ContainsKey($profileId)) {
                $notApplicableCount++
                continue
            }
            $applicableControls.Add($control)
            if (-not $profileById.ContainsKey($profileId)) {
                $profileById[$profileId] = $control
            }
        }

        $openList = [System.Collections.Generic.List[object]]::new()
        $unknownList = [System.Collections.Generic.List[object]]::new()
        $fullyAchievedCount = 0
        $addressedWithPointsRemaining = 0
        $totalPoints = [double]0

        foreach ($controlName in @($scoreByControlName.Keys)) {
            $scoreEntry = $scoreByControlName[$controlName]
            $matchedProfile = $null
            if ($profileById.ContainsKey($controlName)) {
                $matchedProfile = $profileById[$controlName]
            }

            $currentScore = ConvertTo-InvariantDouble -Value (Get-SafePropertyValue -InputObject $scoreEntry -Name 'score')
            if ($null -eq $currentScore) {
                $currentScore = ConvertTo-InvariantDouble -Value (Get-SafePropertyValue -InputObject $scoreEntry -Name 'currentScore')
            }
            if ($null -eq $currentScore) {
                $currentScore = [double]0
            }

            $maxScore = $null
            if ($null -ne $matchedProfile) {
                $maxScore = ConvertTo-InvariantDouble -Value (Get-SafePropertyValue -InputObject $matchedProfile -Name 'maxScore')
            }
            if ($null -eq $maxScore) {
                $maxScore = ConvertTo-InvariantDouble -Value (Get-SafePropertyValue -InputObject $scoreEntry -Name 'maxScore')
            }

            $latestState = $null
            $isAddressed = $false
            if ($null -ne $matchedProfile) {
                $latestState = Get-SecureScoreControlLatestState -Control $matchedProfile
                $isAddressed = Test-SecureScoreControlAddressed -Control $matchedProfile -AddressedStates $addressedSet
                Add-ControlAssessmentProperty -InputObject $matchedProfile -Name 'effectiveState' -Value $latestState.State
                Add-ControlAssessmentProperty -InputObject $matchedProfile -Name 'effectiveStateUpdatedDateTime' -Value $latestState.UpdatedDateTime
                Add-ControlAssessmentProperty -InputObject $matchedProfile -Name 'score' -Value $currentScore
                Add-ControlAssessmentProperty -InputObject $matchedProfile -Name 'currentScore' -Value $currentScore
            }

            if ($null -eq $maxScore) {
                # No maximum from the profile or the score entry: the gap cannot be computed, so the control is neither
                # open nor achieved. It is reported separately instead of being treated as 0 points available.
                if ($null -ne $matchedProfile) {
                    Add-ControlAssessmentProperty -InputObject $matchedProfile -Name 'pointsAvailable' -Value $null
                }
                $unknownList.Add([pscustomobject]@{
                        id              = $controlName
                        title           = if ($null -ne $matchedProfile) { Get-SafePropertyValue -InputObject $matchedProfile -Name 'title' } else { Get-SafePropertyValue -InputObject $scoreEntry -Name 'description' }
                        controlCategory = Get-SafePropertyValue -InputObject $scoreEntry -Name 'controlCategory'
                        score           = $currentScore
                        maxScore        = $null
                        pointsAvailable = $null
                        hasProfile      = ($null -ne $matchedProfile)
                        reason          = if ($null -ne $matchedProfile) { 'Control profile has no maxScore.' } else { 'No control profile matches this scored control.' }
                    })
                continue
            }

            $pointsAvailable = [math]::Round(($maxScore - $currentScore), 2)
            if ($pointsAvailable -lt 0) {
                $pointsAvailable = [double]0
            }
            $totalPoints += $pointsAvailable
            if ($null -ne $matchedProfile) {
                Add-ControlAssessmentProperty -InputObject $matchedProfile -Name 'pointsAvailable' -Value $pointsAvailable
            }

            $hasPointsRemaining = $pointsAvailable -gt 0
            if ($hasPointsRemaining -and -not $isAddressed) {
                if ($null -ne $matchedProfile) {
                    $openList.Add($matchedProfile)
                }
                else {
                    $openList.Add([pscustomobject]@{
                            id                 = $controlName
                            title              = Get-SafePropertyValue -InputObject $scoreEntry -Name 'description'
                            rank               = $null
                            tier               = $null
                            maxScore           = $maxScore
                            implementationCost = $null
                            userImpact         = $null
                            controlCategory    = Get-SafePropertyValue -InputObject $scoreEntry -Name 'controlCategory'
                            score              = $currentScore
                            currentScore       = $currentScore
                            pointsAvailable    = $pointsAvailable
                        })
                }
            }
            elseif ($hasPointsRemaining -and $isAddressed) {
                $addressedWithPointsRemaining++
            }
            else {
                $fullyAchievedCount++
            }
        }

        $openArray = $openList.ToArray()
        $allControls = $controls
        if ($ExcludeNotApplicable) {
            $allControls = $applicableControls.ToArray()
        }
        $topOpen = @(
            $openArray |
                Sort-Object -Property @{
                    Expression = {
                        $parsedPoints = ConvertTo-InvariantDouble -Value (Get-SafePropertyValue -InputObject $_ -Name 'pointsAvailable')
                        if ($null -eq $parsedPoints) { [double]0 } else { $parsedPoints }
                    }
                    Descending = $true
                }, @{
                    Expression = { Get-SecureScoreRankSortKey -Control $_ }
                    Descending = $false
                } |
                Select-Object -First 25
        )

        return [pscustomobject]@{
            All                          = $allControls
            TotalProfileCount            = @($controls).Count
            Open                         = $openArray
            TopOpen                      = $topOpen
            ScoredControlCount           = $scoreByControlName.Count
            OpenControlCount             = $openArray.Length
            FullyAchievedCount           = $fullyAchievedCount
            AddressedWithPointsRemaining = $addressedWithPointsRemaining
            NotApplicableCount           = $notApplicableCount
            TotalPointsAvailable         = [math]::Round($totalPoints, 2)
            UnknownMaxCount              = $unknownList.Count
            Unknown                      = $unknownList.ToArray()
        }
    }

    function Get-ConditionalAccessRoleName {
        # Resolves includeRoles/excludeRoles template IDs to built-in role names with the local lookup table.
        [CmdletBinding()]
        [OutputType([pscustomobject])]
        param(
            [Parameter()]
            [AllowNull()]
            [object]$Policy
        )

        $conditions = Get-SafePropertyValue -InputObject $Policy -Name 'conditions'
        $usersNode = Get-SafePropertyValue -InputObject $conditions -Name 'users'
        $resolved = [ordered]@{}
        foreach ($direction in @('includeRoles', 'excludeRoles')) {
            $entries = [System.Collections.Generic.List[object]]::new()
            foreach ($roleId in @(Get-SafePropertyValue -InputObject $usersNode -Name $direction)) {
                if ($null -eq $roleId -or [string]::IsNullOrWhiteSpace([string]$roleId)) {
                    continue
                }
                $roleKey = ([string]$roleId).Trim().ToLowerInvariant()
                $roleName = 'Unknown or custom role'
                if ($BuiltInDirectoryRoleNames.ContainsKey($roleKey)) {
                    $roleName = $BuiltInDirectoryRoleNames[$roleKey]
                }
                $entries.Add([pscustomobject]@{ Id = [string]$roleId; Name = $roleName })
            }
            $resolved[$direction.Substring(0, 1).ToUpperInvariant() + $direction.Substring(1)] = $entries.ToArray()
        }
        return [pscustomobject]$resolved
    }

    function Protect-ConditionalAccessUser {
        # -Redact: replaces user GUIDs in includeUsers/excludeUsers with stable placeholders so the same user can still
        # be followed across policies. Keywords such as All, None and GuestsOrExternalUsers are kept.
        [CmdletBinding()]
        [OutputType([void])]
        param(
            [Parameter()]
            [AllowNull()]
            [object]$Policy,

            [Parameter(Mandatory = $true)]
            [System.Collections.Generic.Dictionary[string, string]]$Placeholders
        )

        $conditions = Get-SafePropertyValue -InputObject $Policy -Name 'conditions'
        $usersNode = Get-SafePropertyValue -InputObject $conditions -Name 'users'
        if ($null -eq $usersNode) {
            return
        }
        foreach ($listName in @('includeUsers', 'excludeUsers')) {
            $values = @(Get-SafePropertyValue -InputObject $usersNode -Name $listName | Where-Object { $null -ne $_ })
            if ($values.Count -eq 0) {
                continue
            }
            $redactedValues = [System.Collections.Generic.List[string]]::new()
            foreach ($value in $values) {
                $parsedGuid = [guid]::Empty
                if ([guid]::TryParse([string]$value, [ref]$parsedGuid)) {
                    $guidKey = $parsedGuid.ToString()
                    if (-not $Placeholders.ContainsKey($guidKey)) {
                        $Placeholders[$guidKey] = '[redacted-user-{0}]' -f ($Placeholders.Count + 1)
                    }
                    $redactedValues.Add($Placeholders[$guidKey])
                }
                else {
                    $redactedValues.Add([string]$value)
                }
            }
            Add-ControlAssessmentProperty -InputObject $usersNode -Name $listName -Value $redactedValues.ToArray()
        }
    }

    function Get-ConditionalAccessPolicy {
        [CmdletBinding()]
        [Alias('Get-ConditionalAccessPolicies')]
        [OutputType([object[]])]
        param(
            [Parameter()]
            [string]$BaseUri = $NormalizedGraphBaseUri,

            [Parameter()]
            [switch]$Redact
        )

        $uri = '{0}/v1.0/identity/conditionalAccess/policies?$top=100&$select=id,displayName,state,createdDateTime,modifiedDateTime,conditions,grantControls,sessionControls' -f $BaseUri
        $policies = Invoke-GraphCollection -Uri $uri

        $sanitized = [System.Collections.Generic.List[object]]::new($policies.Count)
        $userPlaceholders = [System.Collections.Generic.Dictionary[string, string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($policy in $policies) {
            $resolvedRoles = Get-ConditionalAccessRoleName -Policy $policy
            if ($Redact) {
                Protect-ConditionalAccessUser -Policy $policy -Placeholders $userPlaceholders
            }
            $sanitized.Add([pscustomobject]@{
                    DisplayName     = Get-SafePropertyValue -InputObject $policy -Name 'displayName'
                    State           = Get-SafePropertyValue -InputObject $policy -Name 'state'
                    CreatedDate     = Get-SafePropertyValue -InputObject $policy -Name 'createdDateTime'
                    ModifiedDate    = Get-SafePropertyValue -InputObject $policy -Name 'modifiedDateTime'
                    Conditions      = Get-SafePropertyValue -InputObject $policy -Name 'conditions'
                    GrantControls   = Get-SafePropertyValue -InputObject $policy -Name 'grantControls'
                    SessionControls = Get-SafePropertyValue -InputObject $policy -Name 'sessionControls'
                    Id              = Get-SafePropertyValue -InputObject $policy -Name 'id'
                    ResolvedRoles   = $resolvedRoles
                })
        }

        $finalPolicies = $sanitized.ToArray()
        Write-Output -InputObject $finalPolicies -NoEnumerate
    }

    function Get-StageStatusRecord {
        [CmdletBinding()]
        [OutputType([pscustomobject])]
        param(
            [Parameter(Mandatory = $true)]
            [ValidateSet('Succeeded', 'Degraded', 'Skipped', 'NoData')]
            [string]$Status,

            [Parameter()]
            [AllowNull()]
            [string]$ErrorMessage,

            [Parameter()]
            [AllowNull()]
            [string]$Reason,

            [Parameter()]
            [AllowNull()]
            [object]$ItemCount
        )

        return [pscustomobject]@{
            Status    = $Status
            Error     = $ErrorMessage
            Reason    = $Reason
            ItemCount = $ItemCount
        }
    }

    function Get-SecurityDefaultsStatus {
        [CmdletBinding()]
        [OutputType([pscustomobject])]
        param(
            [Parameter()]
            [string]$BaseUri = $NormalizedGraphBaseUri
        )

        try {
            $uri = '{0}/v1.0/policies/identitySecurityDefaultsEnforcementPolicy' -f $BaseUri
            $policy = Invoke-MgGraphRequestWithRetry -Uri $uri
            return [pscustomobject]@{
                Policy    = $policy
                Succeeded = $true
                Error     = $null
            }
        }
        catch {
            Write-Warning "Could not retrieve Security Defaults status (continuing with null): $($_.Exception.Message)"
            return [pscustomobject]@{
                Policy    = $null
                Succeeded = $false
                Error     = $_.Exception.Message
            }
        }
    }

    function Get-MfaRegistrationSummary {
        # Delegated-only endpoint. A failure on the first page (for example HTTP 403)
        # is reported as a degraded stage instead of being swallowed. A failure on a
        # later page keeps the pages already collected and is also reported as degraded.
        [CmdletBinding()]
        [OutputType([pscustomobject])]
        param(
            [Parameter()]
            [string]$BaseUri = $NormalizedGraphBaseUri
        )

        try {
            $uri = "{0}/beta/reports/authenticationMethods/userRegistrationActivity(period='d30')" -f $BaseUri
            $collectionState = @{ Partial = $false; Error = $null }
            $records = Invoke-GraphCollection -Uri $uri -AllowPartialResults -CollectionState $collectionState
            if ($collectionState['Partial']) {
                Write-Warning "MFA registration activity is incomplete: $($collectionState['Error'])"
                return [pscustomobject]@{
                    Records   = $records
                    Succeeded = $false
                    Skipped   = $false
                    Partial   = $true
                    Error     = [string]$collectionState['Error']
                    Reason    = $null
                }
            }
            return [pscustomobject]@{
                Records   = $records
                Succeeded = $true
                Skipped   = $false
                Partial   = $false
                Error     = $null
                Reason    = $null
            }
        }
        catch {
            Write-Warning "Could not retrieve MFA registration activity events (continuing with empty collection): $($_.Exception.Message)"
            return [pscustomobject]@{
                Records   = @()
                Succeeded = $false
                Skipped   = $false
                Partial   = $false
                Error     = $_.Exception.Message
                Reason    = $null
            }
        }
    }

    function ConvertTo-BooleanValue {
        param([object]$Value)

        if ($null -eq $Value) {
            return $false
        }
        if ($Value -is [bool]) {
            return [bool]$Value
        }
        return ([string]$Value).Trim().Equals('true', [System.StringComparison]::OrdinalIgnoreCase)
    }

    function Add-CountEntry {
        param(
            [System.Collections.IDictionary]$Table,
            [string]$Key
        )

        if ([string]::IsNullOrWhiteSpace($Key)) {
            return
        }
        if ($Table.Contains($Key)) {
            $Table[$Key] = [int]$Table[$Key] + 1
        }
        else {
            $Table[$Key] = 1
        }
    }

    function ConvertTo-SortedCountTable {
        param([System.Collections.IDictionary]$Table)

        $sorted = [ordered]@{}
        foreach ($entry in @($Table.GetEnumerator() | Sort-Object -Property @{ Expression = { $_.Value }; Descending = $true }, @{ Expression = { $_.Key }; Descending = $false })) {
            $sorted[[string]$entry.Key] = $entry.Value
        }
        return $sorted
    }

    function Get-MfaAdoptionSummary {
        # Aggregates reports/authenticationMethods/userRegistrationDetails into counts.
        # No per-user data is kept in the export. Needs AuditLog.Read.All and works with
        # delegated and application permissions.
        [CmdletBinding()]
        [OutputType([pscustomobject])]
        param(
            [Parameter()]
            [string]$BaseUri = $NormalizedGraphBaseUri
        )

        try {
            $uri = '{0}/beta/reports/authenticationMethods/userRegistrationDetails?$top=999' -f $BaseUri
            $records = Invoke-GraphCollection -Uri $uri

            $total = 0
            $mfaRegistered = 0
            $mfaCapable = 0
            $passwordlessCapable = 0
            $ssprRegistered = 0
            $ssprEnabled = 0
            $ssprCapable = 0
            $adminCount = 0
            $adminMfaRegistered = 0
            $adminMfaCapable = 0
            $methodCounts = [ordered]@{}
            $defaultMethodCounts = [ordered]@{}
            $userTypeCounts = [ordered]@{}
            $memberCount = 0
            $guestCount = 0
            $memberMfaRegistered = 0
            $memberMfaCapable = 0
            $memberPasswordless = 0
            $memberAdminCount = 0
            $memberAdminWithoutMfa = 0
            $guestMfaRegistered = 0

            foreach ($record in $records) {
                if ($null -eq $record) {
                    continue
                }
                $total++
                $isRegistered = ConvertTo-BooleanValue -Value (Get-SafePropertyValue -InputObject $record -Name 'isMfaRegistered')
                $isCapable = ConvertTo-BooleanValue -Value (Get-SafePropertyValue -InputObject $record -Name 'isMfaCapable')
                $isAdmin = ConvertTo-BooleanValue -Value (Get-SafePropertyValue -InputObject $record -Name 'isAdmin')
                if ($isRegistered) { $mfaRegistered++ }
                if ($isCapable) { $mfaCapable++ }
                $isPasswordless = ConvertTo-BooleanValue -Value (Get-SafePropertyValue -InputObject $record -Name 'isPasswordlessCapable')
                if ($isPasswordless) { $passwordlessCapable++ }
                # Members are every account not reported as a guest. userRegistrationDetails has no accountEnabled
                # property, so disabled accounts are included in both the all-users and the member figures.
                $isGuest = [string]::Equals(([string](Get-SafePropertyValue -InputObject $record -Name 'userType')).Trim(), 'guest', [System.StringComparison]::OrdinalIgnoreCase)
                if ($isGuest) {
                    $guestCount++
                    if ($isRegistered) { $guestMfaRegistered++ }
                }
                else {
                    $memberCount++
                    if ($isRegistered) { $memberMfaRegistered++ }
                    if ($isCapable) { $memberMfaCapable++ }
                    if ($isPasswordless) { $memberPasswordless++ }
                    if ($isAdmin) {
                        $memberAdminCount++
                        if (-not $isRegistered) { $memberAdminWithoutMfa++ }
                    }
                }
                if (ConvertTo-BooleanValue -Value (Get-SafePropertyValue -InputObject $record -Name 'isSsprRegistered')) { $ssprRegistered++ }
                if (ConvertTo-BooleanValue -Value (Get-SafePropertyValue -InputObject $record -Name 'isSsprEnabled')) { $ssprEnabled++ }
                if (ConvertTo-BooleanValue -Value (Get-SafePropertyValue -InputObject $record -Name 'isSsprCapable')) { $ssprCapable++ }
                if ($isAdmin) {
                    $adminCount++
                    if ($isRegistered) { $adminMfaRegistered++ }
                    if ($isCapable) { $adminMfaCapable++ }
                }
                foreach ($method in @(Get-SafePropertyValue -InputObject $record -Name 'methodsRegistered')) {
                    Add-CountEntry -Table $methodCounts -Key ([string]$method)
                }
                Add-CountEntry -Table $defaultMethodCounts -Key ([string](Get-SafePropertyValue -InputObject $record -Name 'defaultMfaMethod'))
                Add-CountEntry -Table $userTypeCounts -Key ([string](Get-SafePropertyValue -InputObject $record -Name 'userType'))
            }

            $registeredPercent = $null
            $capablePercent = $null
            if ($total -gt 0) {
                $registeredPercent = [math]::Round(($mfaRegistered * 100.0) / $total, 1)
                $capablePercent = [math]::Round(($mfaCapable * 100.0) / $total, 1)
            }

            $memberRegisteredPercent = $null
            $memberCapablePercent = $null
            if ($memberCount -gt 0) {
                $memberRegisteredPercent = [math]::Round(($memberMfaRegistered * 100.0) / $memberCount, 1)
                $memberCapablePercent = [math]::Round(($memberMfaCapable * 100.0) / $memberCount, 1)
            }

            $summary = [pscustomobject]@{
                Source                  = 'reports/authenticationMethods/userRegistrationDetails'
                TotalUsers              = $total
                MfaRegisteredCount      = $mfaRegistered
                MfaRegisteredPercent    = $registeredPercent
                MfaCapableCount         = $mfaCapable
                MfaCapablePercent       = $capablePercent
                PasswordlessCapableCount = $passwordlessCapable
                SsprEnabledCount        = $ssprEnabled
                SsprRegisteredCount     = $ssprRegistered
                SsprCapableCount        = $ssprCapable
                AdminCount              = $adminCount
                AdminMfaRegisteredCount = $adminMfaRegistered
                AdminMfaCapableCount    = $adminMfaCapable
                AdminsWithoutMfaCount   = ($adminCount - $adminMfaRegistered)
                MethodsRegisteredCounts = (ConvertTo-SortedCountTable -Table $methodCounts)
                DefaultMfaMethodCounts  = (ConvertTo-SortedCountTable -Table $defaultMethodCounts)
                UserTypeCounts          = (ConvertTo-SortedCountTable -Table $userTypeCounts)
                MemberUserCount         = $memberCount
                GuestUserCount          = $guestCount
                MemberMfaRegisteredCount   = $memberMfaRegistered
                MemberMfaRegisteredPercent = $memberRegisteredPercent
                MemberMfaCapableCount      = $memberMfaCapable
                MemberMfaCapablePercent    = $memberCapablePercent
                MemberPasswordlessCapableCount = $memberPasswordless
                MemberAdminCount           = $memberAdminCount
                MemberAdminWithoutMfaCount = $memberAdminWithoutMfa
                GuestMfaRegisteredCount    = $guestMfaRegistered
                MemberFiguresNote          = 'Member figures exclude guest accounts. Disabled accounts are still counted because userRegistrationDetails does not expose accountEnabled.'
            }
            return [pscustomobject]@{
                Summary   = $summary
                Succeeded = $true
                Error     = $null
            }
        }
        catch {
            Write-Warning "Could not retrieve per-user MFA adoption details (continuing with null): $($_.Exception.Message)"
            return [pscustomobject]@{
                Summary   = $null
                Succeeded = $false
                Error     = $_.Exception.Message
            }
        }
    }

    function ConvertTo-CompactSecureScoreLatest {
        # Compact file only: the per-control description is generic Microsoft text repeated for every control, so it is
        # dropped. Name, score, percentage, category and the tenant-specific implementationStatus are kept.
        [CmdletBinding()]
        [OutputType([object])]
        param(
            [Parameter()]
            [AllowNull()]
            [object]$Latest
        )

        if ($null -eq $Latest) {
            return $null
        }
        $scores = Get-SafePropertyValue -InputObject $Latest -Name 'controlScores'
        if ($null -eq $scores) {
            return $Latest
        }
        $trimmed = [System.Collections.Generic.List[object]]::new()
        foreach ($entry in @($scores)) {
            if ($null -eq $entry) {
                continue
            }
            if ($entry -is [System.Collections.IDictionary]) {
                $entryCopy = [ordered]@{}
                foreach ($entryKey in $entry.Keys) {
                    if (-not [string]::Equals([string]$entryKey, 'description', [System.StringComparison]::OrdinalIgnoreCase)) {
                        $entryCopy[$entryKey] = $entry[$entryKey]
                    }
                }
                $trimmed.Add($entryCopy)
            }
            else {
                $trimmed.Add(($entry | Select-Object -Property * -ExcludeProperty description))
            }
        }
        if ($Latest -is [System.Collections.IDictionary]) {
            $latestCopy = [ordered]@{}
            foreach ($latestKey in $Latest.Keys) {
                if ([string]$latestKey -eq 'controlScores') {
                    $latestCopy[$latestKey] = $trimmed.ToArray()
                }
                else {
                    $latestCopy[$latestKey] = $Latest[$latestKey]
                }
            }
            return $latestCopy
        }
        $latestObject = $Latest | Select-Object -Property * -ExcludeProperty controlScores
        $latestObject | Add-Member -MemberType NoteProperty -Name 'controlScores' -Value $trimmed.ToArray() -Force
        return $latestObject
    }

    function ConvertTo-SecureScoreSummary {
        [CmdletBinding()]
        [Alias('Convert-SecureScoreDataSummary')]
        [OutputType([pscustomobject])]
        param(
            [Parameter(Mandatory = $true)]
            [object]$SecurityData
        )

        $historyItems = @(Get-SafePropertyValue -InputObject $SecurityData.SecureScore -Name 'History')
        # Wrap after Sort-Object. A single history date would otherwise unwrap to a scalar
        # and .Count would throw under Set-StrictMode when -Compact is requested.
        $sortedDates = @(
            @(
                foreach ($entry in $historyItems) {
                    $dt = Get-SafePropertyValue -InputObject $entry -Name 'createdDateTime'
                    if ($null -ne $dt) { $dt }
                }
            ) | Sort-Object
        )

        $oldestDate = if ($sortedDates.Count -gt 0) { $sortedDates[0] } else { $null }
        $newestDate = if ($sortedDates.Count -gt 0) { $sortedDates[$sortedDates.Count - 1] } else { $null }

        $topOpenProjected = [System.Collections.Generic.List[object]]::new()
        foreach ($ctrl in @(Get-SafePropertyValue -InputObject $SecurityData.SecureScoreControls -Name 'TopOpen')) {
            $topOpenProjected.Add([pscustomobject]@{
                    id                 = Get-SafePropertyValue -InputObject $ctrl -Name 'id'
                    title              = Get-SafePropertyValue -InputObject $ctrl -Name 'title'
                    rank               = Get-SafePropertyValue -InputObject $ctrl -Name 'rank'
                    implementationCost = ConvertTo-NormalizedCostImpact -Value (Get-SafePropertyValue -InputObject $ctrl -Name 'implementationCost')
                    userImpact         = ConvertTo-NormalizedCostImpact -Value (Get-SafePropertyValue -InputObject $ctrl -Name 'userImpact')
                    threats            = Get-SafePropertyValue -InputObject $ctrl -Name 'threats'
                    tier               = Get-SafePropertyValue -InputObject $ctrl -Name 'tier'
                    remediation        = Get-SafePropertyValue -InputObject $ctrl -Name 'remediation'
                    controlCategory    = Get-SafePropertyValue -InputObject $ctrl -Name 'controlCategory'
                    actionUrl          = Get-SafePropertyValue -InputObject $ctrl -Name 'actionUrl'
                    maxScore           = Get-SafePropertyValue -InputObject $ctrl -Name 'maxScore'
                    score              = Get-SafePropertyValue -InputObject $ctrl -Name 'score'
                    currentScore       = Get-SafePropertyValue -InputObject $ctrl -Name 'currentScore'
                    pointsAvailable    = Get-SafePropertyValue -InputObject $ctrl -Name 'pointsAvailable'
                })
        }

        $caAll = @($SecurityData.ConditionalAccess | Where-Object { $null -ne $_ })
        $caTotalCount = $caAll.Count
        $caTruncated = $false
        $caSource = $caAll
        if ($CompactConditionalAccessLimit -gt 0 -and $caTotalCount -gt $CompactConditionalAccessLimit) {
            $caTruncated = $true
            $caSource = @($caAll | Select-Object -First $CompactConditionalAccessLimit)
        }
        $caCompact = @(
            $caSource |
                Select-Object -Property DisplayName, State, CreatedDate, ModifiedDate, Conditions, GrantControls, SessionControls, ResolvedRoles
        )
        $compactLatest = ConvertTo-CompactSecureScoreLatest -Latest $SecurityData.SecureScore.Latest
        $totalProfileCount = Get-SafePropertyValue -InputObject $SecurityData.SecureScoreControls -Name 'TotalProfileCount'
        if ($null -eq $totalProfileCount) {
            $totalProfileCount = @($SecurityData.SecureScoreControls.All).Count
        }
        $unknownControls = @(@(Get-SafePropertyValue -InputObject $SecurityData.SecureScoreControls -Name 'Unknown') | Where-Object { $null -ne $_ })
        $compactOptions = [ordered]@{}
        foreach ($optionKey in @($SecurityData.ExportOptions.Keys)) {
            $compactOptions[$optionKey] = $SecurityData.ExportOptions[$optionKey]
        }
        $compactOptions['CompactTrimmedFields'] = @('SecureScore.Latest.controlScores[].description')

        return [pscustomobject]@{
            Tenant                 = $SecurityData.Tenant
            TenantId               = $SecurityData.TenantId
            CollectionDate         = $SecurityData.CollectionDate
            CollectedBy            = $SecurityData.CollectedBy
            SecureScore            = @{
                Latest         = $compactLatest
                HistorySummary = @{
                    Count      = $historyItems.Count
                    OldestDate = $oldestDate
                    NewestDate = $newestDate
                }
            }
            SecureScoreControls    = @{
                TotalCount                   = $totalProfileCount
                OpenCount                    = @($SecurityData.SecureScoreControls.Open).Count
                ScoredControlCount           = $SecurityData.SecureScoreControls.ScoredControlCount
                OpenControlCount             = $SecurityData.SecureScoreControls.OpenControlCount
                FullyAchievedCount           = $SecurityData.SecureScoreControls.FullyAchievedCount
                AddressedWithPointsRemaining = $SecurityData.SecureScoreControls.AddressedWithPointsRemaining
                NotApplicableCount           = $SecurityData.SecureScoreControls.NotApplicableCount
                UnknownMaxCount              = Get-SafePropertyValue -InputObject $SecurityData.SecureScoreControls -Name 'UnknownMaxCount'
                TotalPointsAvailable         = $SecurityData.SecureScoreControls.TotalPointsAvailable
                TopOpen                      = $topOpenProjected.ToArray()
                Unknown                      = $unknownControls
            }
            ConditionalAccess      = $caCompact
            ConditionalAccessTotalCount = $caTotalCount
            ConditionalAccessTruncated  = $caTruncated
            SecurityDefaults       = $SecurityData.SecurityDefaults
            MfaRegistrationSummary = $SecurityData.MfaRegistrationSummary
            MfaRegistrationSummaryDescription = Get-SafePropertyValue -InputObject $SecurityData -Name 'MfaRegistrationSummaryDescription'
            MfaAdoptionSummary     = Get-SafePropertyValue -InputObject $SecurityData -Name 'MfaAdoptionSummary'
            MfaAdoptionSummaryDescription = Get-SafePropertyValue -InputObject $SecurityData -Name 'MfaAdoptionSummaryDescription'
            StageStatus            = Get-SafePropertyValue -InputObject $SecurityData -Name 'StageStatus'
            Redacted               = Get-SafePropertyValue -InputObject $SecurityData -Name 'Redacted'
            ExportOptions          = $compactOptions
            DataQuality            = Get-SafePropertyValue -InputObject $SecurityData -Name 'DataQuality'
        }
    }

    function Protect-AccountLabel {
        # -Redact: keeps the domain of a user principal name so the tenant context is still readable.
        [CmdletBinding()]
        [OutputType([string])]
        param(
            [Parameter()]
            [AllowNull()]
            [string]$Label
        )

        if ([string]::IsNullOrWhiteSpace($Label)) {
            return $Label
        }
        return ($Label -replace '^[^@\s]+@', ($RedactedText + '@'))
    }
    #endregion Helper functions

    # Start optional session transcript when -TranscriptPath or -Debug is provided.
    $effectiveTranscriptPath = if (-not [string]::IsNullOrWhiteSpace($TranscriptPath)) {
        Resolve-UserPath -Path $TranscriptPath
    }
    elseif ($PSBoundParameters.ContainsKey('Debug')) {
        Join-Path -Path (Get-Location -PSProvider FileSystem).Path -ChildPath ('o365-secure-score-extract_{0}.log' -f (Get-Date).ToString('yyyyMMdd_HHmmss'))
    }
    else {
        $null
    }

    if (-not [string]::IsNullOrWhiteSpace($effectiveTranscriptPath)) {
        if ($PSCmdlet.ShouldProcess($effectiveTranscriptPath, 'Start session transcript')) {
            $transcriptParent = [System.IO.Path]::GetDirectoryName($effectiveTranscriptPath)
            if (-not [string]::IsNullOrWhiteSpace($transcriptParent) -and -not (Test-Path -LiteralPath $transcriptParent -PathType Container)) {
                New-Item -ItemType Directory -Path $transcriptParent -Force -ErrorAction Stop | Out-Null
            }
            Start-Transcript -Path $effectiveTranscriptPath -Append -ErrorAction Stop | Out-Null
            $transcriptStarted = $true
        }
    }
}

process {
    #region Main logic
    $tenantIndex = $processedTenants + $skippedTenants + $failedTenants + 1
    $targetTenant = $TenantDomain.Trim()
    $resolvedDataFile = $null
    $tenantStopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $stagesSucceeded = 0
    $stagesDegraded = 0
    $stagesSkipped = 0
    $stagesNoData = 0

    try {
        # Path resolution lives inside the try block so a bad path fails only this tenant.
        $resolvedDataFile = Resolve-TenantDataFilePath -TargetTenant $targetTenant -RequestedPath $DataFile -TenantSequence $tenantIndex
        $resolvedCompactFile = if ($Compact) { Get-OutputPathWithSuffix -Path $resolvedDataFile -Suffix '_compact' } else { $null }

        $actionDescription = if ($Compact) {
            "Extract M365 Secure Score data to '$resolvedDataFile' and '$resolvedCompactFile'"
        }
        else {
            "Extract M365 Secure Score data to '$resolvedDataFile'"
        }

        if (-not $PSCmdlet.ShouldProcess($targetTenant, $actionDescription)) {
            $skippedTenants++
            return
        }

        Write-StatusMessage -Level Section -Message '==============================================================='
        Write-StatusMessage -Level Section -Message "  M365 Secure Score Data Extraction - $targetTenant"
        Write-StatusMessage -Level Section -Message '==============================================================='
        Write-StatusMessage -Message "Output File: $resolvedDataFile"
        Write-StatusMessage -Message "Score History Records: $ScoreHistoryCount"

        if (-not $moduleChecked) {
            $importCommand = Get-Command -Name Import-Module -ErrorAction SilentlyContinue
            $isRealImportCmdlet = $null -ne $importCommand -and $importCommand.CommandType -eq [System.Management.Automation.CommandTypes]::Cmdlet
            if ($isRealImportCmdlet -and -not (Get-Module -Name $RequiredModuleName) -and -not (Get-Module -ListAvailable -Name $RequiredModuleName)) {
                throw [System.InvalidOperationException]::new(
                    "Required module '$RequiredModuleName' is not installed. Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser"
                )
            }
            $moduleChecked = $true
        }

        Write-Progress -Id 1 -Activity $ProgressActivity -Status "Authenticating to '$targetTenant'..." -PercentComplete 5
        $context = Connect-TargetTenantGraph -TargetTenant $targetTenant -Scopes $RequiredScopes -BaseUri $NormalizedGraphBaseUri -Force:$ForceReconnect -DeviceCode:$UseDeviceCode -AppClientId $ClientId -Thumbprint $CertificateThumbprint -CertName $CertificateName -EnvironmentName $graphEnvironmentName
        $isAppOnlySession = ([string](Get-SafePropertyValue -InputObject $context -Name 'AuthType') -eq 'AppOnly')

        $collectedByLabel = Get-GraphPrincipalLabel -Context $context
        if ($Redact) {
            $collectedByLabel = Protect-AccountLabel -Label $collectedByLabel
        }
        $stageStatus = [ordered]@{}
        $securityData = [pscustomobject]@{
            Tenant                            = $targetTenant
            CollectionDate                    = $null
            TenantId                          = $context.TenantId
            CollectedBy                       = $collectedByLabel
            SecureScore                       = $null
            SecureScoreControls               = $null
            ConditionalAccess                 = $null
            SecurityDefaults                  = $null
            MfaRegistrationSummary            = $null
            MfaRegistrationSummaryDescription = $MfaRegistrationActivityDescription
            MfaAdoptionSummary                = $null
            MfaAdoptionSummaryDescription     = $MfaAdoptionDescription
            StageStatus                       = $stageStatus
            Redacted                          = [bool]$Redact
            ExportOptions                     = [ordered]@{
                Redacted             = [bool]$Redact
                ExcludeNotApplicable = [bool]$ExcludeNotApplicable
                GraphEnvironment     = $ReportedGraphEnvironment
            }
            DataQuality                       = $null
        }

        # Stage 1: Secure Score (core: a failure aborts this tenant and keeps the _partial file)
        Write-Progress -Id 1 -Activity $ProgressActivity -Status '[1/6] Collecting Secure Score history (typically 5-30s)...' -PercentComplete 10
        Write-StatusMessage -Message '[1/6] Collecting Secure Score data (typically 5-30s depending on tenant size)...'
        $stageTimer = [System.Diagnostics.Stopwatch]::StartNew()
        $securityData.SecureScore = Get-SecureScoreData -HistoryCount $ScoreHistoryCount -BaseUri $NormalizedGraphBaseUri
        $stageTimer.Stop()
        $secureScoreRecordCount = @($securityData.SecureScore.History).Count
        if ($secureScoreRecordCount -eq 0) {
            $stagesNoData++
            $stageStatus['SecureScore'] = Get-StageStatusRecord -Status 'NoData' -Reason $SecureScoreNoDataReason -ItemCount 0
        }
        else {
            $stagesSucceeded++
            $stageStatus['SecureScore'] = Get-StageStatusRecord -Status 'Succeeded' -ItemCount $secureScoreRecordCount
        }
        Write-StatusMessage -Level Detail -Message ("Completed Secure Score history ({0} records) in {1:N1}s." -f @($securityData.SecureScore.History).Count, $stageTimer.Elapsed.TotalSeconds)
        Save-PartialData -SecurityData $securityData -OutputPath $resolvedDataFile -Stage 'secure-score'

        # Stage 2: Secure Score control profiles (core)
        Write-Progress -Id 1 -Activity $ProgressActivity -Status '[2/6] Collecting Secure Score control profiles...' -PercentComplete 28
        Write-StatusMessage -Message '[2/6] Collecting Secure Score control profiles...'
        $stageTimer = [System.Diagnostics.Stopwatch]::StartNew()
        $securityData.SecureScoreControls = Get-SecureScoreControlProfile -BaseUri $NormalizedGraphBaseUri -LatestSecureScore $securityData.SecureScore.Latest -ExcludeNotApplicable:$ExcludeNotApplicable -Redact:$Redact
        $stageTimer.Stop()
        $stagesSucceeded++
        $controlSummary = $securityData.SecureScoreControls
        $controlProfileReason = $null
        if ($secureScoreRecordCount -eq 0) {
            $controlProfileReason = 'No Secure Score snapshot was available, so no control could be scored and the open-control list is empty only because nothing was scored.'
        }
        $stageStatus['ControlProfiles'] = Get-StageStatusRecord -Status 'Succeeded' -Reason $controlProfileReason -ItemCount $controlSummary.TotalProfileCount
        Write-StatusMessage -Level Detail -Message (
            'Retrieved {0} catalog controls ({1} scored, {2} open, {3} fully achieved, {4} addressed with points remaining, {5} not applicable, {6} unknown max score, {7} points available) in {8:N1}s.' -f @(
                $controlSummary.TotalProfileCount,
                $controlSummary.ScoredControlCount,
                $controlSummary.OpenControlCount,
                $controlSummary.FullyAchievedCount,
                $controlSummary.AddressedWithPointsRemaining,
                $controlSummary.NotApplicableCount,
                $controlSummary.UnknownMaxCount,
                $controlSummary.TotalPointsAvailable,
                $stageTimer.Elapsed.TotalSeconds
            )
        )
        Save-PartialData -SecurityData $securityData -OutputPath $resolvedDataFile -Stage 'controls'

        # Stage 3: Conditional Access policies (degrades instead of aborting the tenant)
        Write-Progress -Id 1 -Activity $ProgressActivity -Status '[3/6] Collecting Conditional Access policies...' -PercentComplete 45
        Write-StatusMessage -Message '[3/6] Collecting Conditional Access policies...'
        $stageTimer = [System.Diagnostics.Stopwatch]::StartNew()
        try {
            $securityData.ConditionalAccess = Get-ConditionalAccessPolicy -BaseUri $NormalizedGraphBaseUri -Redact:$Redact
            $stagesSucceeded++
            $stageStatus['ConditionalAccess'] = Get-StageStatusRecord -Status 'Succeeded' -ItemCount @($securityData.ConditionalAccess).Count
        }
        catch {
            $stagesDegraded++
            $securityData.ConditionalAccess = @()
            $stageStatus['ConditionalAccess'] = Get-StageStatusRecord -Status 'Degraded' -ErrorMessage $_.Exception.Message
            Write-Warning "Could not retrieve Conditional Access policies (continuing with an empty collection): $($_.Exception.Message)"
        }
        $stageTimer.Stop()
        Write-StatusMessage -Level Detail -Message ("Retrieved {0} Conditional Access policies in {1:N1}s." -f @($securityData.ConditionalAccess).Count, $stageTimer.Elapsed.TotalSeconds)
        Save-PartialData -SecurityData $securityData -OutputPath $resolvedDataFile -Stage 'conditional-access'

        # Stage 4: Security Defaults
        Write-Progress -Id 1 -Activity $ProgressActivity -Status '[4/6] Checking Identity Security Defaults status...' -PercentComplete 60
        Write-StatusMessage -Message '[4/6] Checking Identity Security Defaults status...'
        $stageTimer = [System.Diagnostics.Stopwatch]::StartNew()
        $secDefaultsOutcome = Get-SecurityDefaultsStatus -BaseUri $NormalizedGraphBaseUri
        $securityData.SecurityDefaults = $secDefaultsOutcome.Policy
        $stageTimer.Stop()
        if ($secDefaultsOutcome.Succeeded) {
            $stagesSucceeded++
            $stageStatus['SecurityDefaults'] = Get-StageStatusRecord -Status 'Succeeded'
        }
        else {
            $stagesDegraded++
            $stageStatus['SecurityDefaults'] = Get-StageStatusRecord -Status 'Degraded' -ErrorMessage $secDefaultsOutcome.Error
        }
        Write-StatusMessage -Level Detail -Message ("Completed Security Defaults check in {0:N1}s." -f $stageTimer.Elapsed.TotalSeconds)
        Save-PartialData -SecurityData $securityData -OutputPath $resolvedDataFile -Stage 'security-defaults'

        # Stage 5: MFA registration activity events (delegated-only endpoint; skipped under app-only auth)
        Write-Progress -Id 1 -Activity $ProgressActivity -Status '[5/6] Collecting MFA registration activity (events)...' -PercentComplete 72
        Write-StatusMessage -Message '[5/6] Collecting MFA registration activity (events)...'
        $stageTimer = [System.Diagnostics.Stopwatch]::StartNew()
        if ($isAppOnlySession) {
            $mfaOutcome = [pscustomobject]@{
                Records   = @()
                Succeeded = $false
                Skipped   = $true
                Partial   = $false
                Error     = $null
                Reason    = $MfaActivityAppOnlySkipReason
            }
            Write-StatusMessage -Level Detail -Message "Skipped MFA registration activity: $MfaActivityAppOnlySkipReason"
        }
        else {
            $mfaOutcome = Get-MfaRegistrationSummary -BaseUri $NormalizedGraphBaseUri
        }
        $securityData.MfaRegistrationSummary = $mfaOutcome.Records
        $stageTimer.Stop()
        if ($mfaOutcome.Skipped) {
            $stagesSkipped++
            $stageStatus['MfaRegistrationActivity'] = Get-StageStatusRecord -Status 'Skipped' -Reason $mfaOutcome.Reason
        }
        elseif ($mfaOutcome.Succeeded) {
            $stagesSucceeded++
            $stageStatus['MfaRegistrationActivity'] = Get-StageStatusRecord -Status 'Succeeded' -ItemCount @($mfaOutcome.Records).Count
        }
        else {
            $stagesDegraded++
            $stageStatus['MfaRegistrationActivity'] = Get-StageStatusRecord -Status 'Degraded' -ErrorMessage $mfaOutcome.Error -ItemCount @($mfaOutcome.Records).Count
        }
        Write-StatusMessage -Level Detail -Message ("Retrieved {0} MFA registration activity events in {1:N1}s." -f @($securityData.MfaRegistrationSummary).Count, $stageTimer.Elapsed.TotalSeconds)
        Save-PartialData -SecurityData $securityData -OutputPath $resolvedDataFile -Stage 'mfa-activity'

        # Stage 6: per-user MFA adoption (works delegated and app-only; needs AuditLog.Read.All)
        Write-Progress -Id 1 -Activity $ProgressActivity -Status '[6/6] Collecting per-user MFA adoption...' -PercentComplete 86
        Write-StatusMessage -Message '[6/6] Collecting per-user MFA adoption (registration details)...'
        $stageTimer = [System.Diagnostics.Stopwatch]::StartNew()
        $adoptionOutcome = Get-MfaAdoptionSummary -BaseUri $NormalizedGraphBaseUri
        $securityData.MfaAdoptionSummary = $adoptionOutcome.Summary
        $stageTimer.Stop()
        if ($adoptionOutcome.Succeeded) {
            $stagesSucceeded++
            $stageStatus['MfaAdoption'] = Get-StageStatusRecord -Status 'Succeeded' -ItemCount $adoptionOutcome.Summary.TotalUsers
        }
        else {
            $stagesDegraded++
            $stageStatus['MfaAdoption'] = Get-StageStatusRecord -Status 'Degraded' -ErrorMessage $adoptionOutcome.Error
        }
        $adoptionUserCount = if ($adoptionOutcome.Succeeded) { $adoptionOutcome.Summary.TotalUsers } else { 0 }
        Write-StatusMessage -Level Detail -Message ("Summarised MFA adoption for {0} users in {1:N1}s." -f $adoptionUserCount, $stageTimer.Elapsed.TotalSeconds)

        # Finalize and write JSON output(s) - skips a redundant final _partial disk write
        # because the final file is written immediately and _partial is removed next.
        Write-Progress -Id 1 -Activity $ProgressActivity -Status 'Writing JSON export files...' -PercentComplete 96
        $degradedStageNames = @(foreach ($stageKey in $stageStatus.Keys) { if ($stageStatus[$stageKey].Status -eq 'Degraded') { $stageKey } })
        $noDataStageNames = @(foreach ($stageKey in $stageStatus.Keys) { if ($stageStatus[$stageKey].Status -eq 'NoData') { $stageKey } })
        $skippedStageNames = @(foreach ($stageKey in $stageStatus.Keys) { if ($stageStatus[$stageKey].Status -eq 'Skipped') { $stageKey } })
        $securityData.DataQuality = [ordered]@{
            Complete       = (($degradedStageNames.Count + $noDataStageNames.Count) -eq 0)
            DegradedStages = $degradedStageNames
            NoDataStages   = $noDataStageNames
            SkippedStages  = $skippedStageNames
            Note           = $DataQualityNote
        }
        $securityData.CollectionDate = (Get-Date).ToString('o')

        $fullBytes = Write-JsonFile -InputObject $securityData -FilePath $resolvedDataFile -Depth 12
        $fullSizeKB = [math]::Round($fullBytes / 1KB, 2)
        Write-StatusMessage -Message "Saved full JSON export: $resolvedDataFile ($fullSizeKB KB)"

        $compactPathOut = $null
        $compactSizeKB = $null
        if ($Compact) {
            try {
                $summarizedData = ConvertTo-SecureScoreSummary -SecurityData $securityData
                $compactBytes = Write-JsonFile -InputObject $summarizedData -FilePath $resolvedCompactFile -Depth 12
                $compactSizeKB = [math]::Round($compactBytes / 1KB, 2)
                $reductionPct = if ($fullBytes -gt 0) { [math]::Round((1 - ($compactBytes / $fullBytes)) * 100, 1) } else { 0 }
                $compactPathOut = $resolvedCompactFile
                Write-StatusMessage -Message "Saved compact JSON export: $resolvedCompactFile ($compactSizeKB KB, $reductionPct% smaller)"
            }
            catch {
                $stagesDegraded++
                $stageStatus['CompactExport'] = Get-StageStatusRecord -Status 'Degraded' -ErrorMessage $_.Exception.Message
                Write-Warning "Failed to create compact summary file '$resolvedCompactFile' (full export is intact): $($_.Exception.Message)"
            }
        }

        # Remove temporary recovery checkpoint now that full JSON export succeeded.
        $partialFile = Get-OutputPathWithSuffix -Path $resolvedDataFile -Suffix '_partial'
        if (Test-Path -LiteralPath $partialFile -PathType Leaf) {
            Remove-Item -LiteralPath $partialFile -Force -ErrorAction SilentlyContinue
            Write-Debug "[Main] Removed temporary recovery file: $partialFile"
        }

        $tenantStopwatch.Stop()
        $processedTenants++

        $latestObj = $securityData.SecureScore.Latest
        $latestCurrentScore = Get-SafePropertyValue -InputObject $latestObj -Name 'currentScore'
        $latestMaxScore = Get-SafePropertyValue -InputObject $latestObj -Name 'maxScore'
        $secDefaultsEnabled = Get-SafePropertyValue -InputObject $securityData.SecurityDefaults -Name 'isEnabled'
        $adoptionRegistered = Get-SafePropertyValue -InputObject $securityData.MfaAdoptionSummary -Name 'MfaRegisteredCount'
        $adoptionCapable = Get-SafePropertyValue -InputObject $securityData.MfaAdoptionSummary -Name 'MfaCapableCount'
        $stageErrors = @(
            foreach ($stageKey in $stageStatus.Keys) {
                $stageEntry = $stageStatus[$stageKey]
                if ($stageEntry.Status -eq 'Degraded') { '{0}: {1}' -f $stageKey, $stageEntry.Error }
            }
        )

        $adoptionSummary = $securityData.MfaAdoptionSummary
        if (($stagesDegraded + $stagesNoData) -gt 0) {
            $degradedTenants.Add($targetTenant)
        }

        [pscustomobject]@{
            Tenant                       = $securityData.Tenant
            TenantId                     = $securityData.TenantId
            CollectedBy                  = $securityData.CollectedBy
            CollectionDate               = $securityData.CollectionDate
            FullDataFile                 = $resolvedDataFile
            FullSizeKB                   = $fullSizeKB
            CompactDataFile              = $compactPathOut
            CompactSizeKB                = $compactSizeKB
            LatestScore                  = $latestCurrentScore
            MaxScore                     = $latestMaxScore
            OpenControlCount             = @($securityData.SecureScoreControls.Open).Count
            ScoredControlCount           = $securityData.SecureScoreControls.ScoredControlCount
            FullyAchievedCount           = $securityData.SecureScoreControls.FullyAchievedCount
            AddressedWithPointsRemaining = $securityData.SecureScoreControls.AddressedWithPointsRemaining
            NotApplicableCount           = $securityData.SecureScoreControls.NotApplicableCount
            TotalPointsAvailable         = $securityData.SecureScoreControls.TotalPointsAvailable
            ConditionalAccessCount       = @($securityData.ConditionalAccess).Count
            SecurityDefaultsEnabled      = $secDefaultsEnabled
            MfaRecordCount               = @($securityData.MfaRegistrationSummary).Count
            StagesSucceeded              = $stagesSucceeded
            StagesDegraded               = $stagesDegraded
            ElapsedSeconds               = [math]::Round($tenantStopwatch.Elapsed.TotalSeconds, 2)
            UnknownMaxCount              = $securityData.SecureScoreControls.UnknownMaxCount
            StagesSkipped                = $stagesSkipped
            MfaAdoptionUserCount         = $adoptionUserCount
            MfaRegisteredCount           = $adoptionRegistered
            MfaCapableCount              = $adoptionCapable
            StageErrors                  = $stageErrors
            StagesNoData                 = $stagesNoData
            Redacted                     = [bool]$Redact
            MfaMemberUserCount           = Get-SafePropertyValue -InputObject $adoptionSummary -Name 'MemberUserCount'
            MfaMemberRegisteredCount     = Get-SafePropertyValue -InputObject $adoptionSummary -Name 'MemberMfaRegisteredCount'
            MfaMemberRegisteredPercent   = Get-SafePropertyValue -InputObject $adoptionSummary -Name 'MemberMfaRegisteredPercent'
            MfaMemberCapableCount        = Get-SafePropertyValue -InputObject $adoptionSummary -Name 'MemberMfaCapableCount'
            MfaMemberCapablePercent      = Get-SafePropertyValue -InputObject $adoptionSummary -Name 'MemberMfaCapablePercent'
            MfaMemberAdminWithoutMfaCount = Get-SafePropertyValue -InputObject $adoptionSummary -Name 'MemberAdminWithoutMfaCount'
            MfaGuestUserCount            = Get-SafePropertyValue -InputObject $adoptionSummary -Name 'GuestUserCount'
        }
    }
    catch {
        # Record the failure and carry on with the next piped tenant. The end block
        # reports the failures, sets the exit code and then raises a terminating error.
        $tenantStopwatch.Stop()
        $failedTenants++
        $failureMessage = $_.Exception.Message
        $tenantFailures.Add(('{0}: {1}' -f $targetTenant, $failureMessage))
        $recoveryNote = ''
        if (-not [string]::IsNullOrWhiteSpace($resolvedDataFile)) {
            $partialHint = Get-OutputPathWithSuffix -Path $resolvedDataFile -Suffix '_partial'
            if (Test-Path -LiteralPath $partialHint -PathType Leaf) {
                $recoveryNote = " Partial recovery checkpoint preserved at '$partialHint'."
            }
        }
        Write-Warning "Extraction failed for tenant '$targetTenant' after $([math]::Round($tenantStopwatch.Elapsed.TotalSeconds, 1))s.$recoveryNote Error: $failureMessage"
        $global:LASTEXITCODE = 1
    }
    finally {
        Write-Progress -Id 1 -Activity $ProgressActivity -Completed
    }
    #endregion Main logic
}

end {
    #region Cleanup
    $totalStopwatch.Stop()
    Write-StatusMessage -Message ("Extraction summary - Processed: {0}; Skipped: {1}; Failed: {2}; Total elapsed: {3:N1}s." -f $processedTenants, $skippedTenants, $failedTenants, $totalStopwatch.Elapsed.TotalSeconds)
    if ($failedTenants -gt 0) {
        $global:LASTEXITCODE = 1
    }
    elseif ($FailOnDegraded -and $degradedTenants.Count -gt 0) {
        $global:LASTEXITCODE = 2
        Write-Warning ("-FailOnDegraded: a stage was degraded or returned no data for {0} tenant(s): {1}. Exit code 2." -f $degradedTenants.Count, ($degradedTenants -join ', '))
    }
    else {
        $global:LASTEXITCODE = 0
    }

    if ($transcriptStarted) {
        try {
            Stop-Transcript -ErrorAction Stop | Out-Null
        }
        catch {
            Write-Warning "Could not stop session transcript: $($_.Exception.Message)"
        }
    }

    if ($failedTenants -gt 0) {
        throw [System.InvalidOperationException]::new(
            ('Secure Score extraction failed for {0} of {1} tenant(s) ({2} processed). {3}' -f $failedTenants, ($processedTenants + $failedTenants), $processedTenants, ($tenantFailures -join ' | '))
        )
    }
    #endregion Cleanup
}
