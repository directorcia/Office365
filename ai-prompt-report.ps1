<#
.SYNOPSIS
    Reports prompts entered by users into Microsoft 365 AI and Copilot using Microsoft Purview and Graph APIs.
.DESCRIPTION
    Queries Microsoft Purview Unified Audit Logs via Microsoft Graph
    (/beta/security/auditLog/queries) for AI interactions across Microsoft 365
    Copilot, Copilot Chat, Copilot Studio agents, Security Copilot, Connected AI
    apps, and browser/network audited AI apps (CopilotInteraction,
    ConnectedAIAppInteraction, AIAppInteraction, TeamCopilotMsgInteraction).

    Because Purview Unified Audit records capture compliance metadata (user,
    AI app/host, message IDs, accessed files, sensitivity labels, public web
    search usage, and jailbreak/XPIA detections) without storing verbatim prompt
    strings inside auditData, the script automatically correlates Purview audit
    records with the Microsoft Graph AI Interaction History export API
    (/v1.0/copilot/users/{id}/interactionHistory/getAllEnterpriseInteractions)
    to include verbatim user prompts (and optional AI responses).

    Outputs both:
      1. A structured JSON report for downstream SIEM, Power BI, or script analysis.
      2. A self-contained interactive HTML summary dashboard (with light/dark mode,
         search, workload/app/user/risk filters, and CSV/JSON/PDF export) that
         opens automatically in the default browser unless -NoLaunch is specified.

    Permissions:
      - AuditLogsQuery.Read.All (Delegated or Application): Required for Purview
        AI interaction audit queries across the tenant.
      - AiEnterpriseInteraction.Read.All (Application / app-only): Required by
        Microsoft Graph to export verbatim prompt text across tenant users. Use
        -ClientId with -CertificateThumbprint, -CertificatePath, or
        -ClientSecretEnvironmentVariable (or an existing app-only Connect-MgGraph
        session) to include verbatim prompts for all users.
      - InformationProtectionPolicy.Read.All / User.Read.All (Optional): Used when
        available to resolve sensitivity label GUIDs and user display names.
.PARAMETER Days
    Lookback window in days (1 to 180). Defaults to 7. Ignored when both
    -StartDate and -EndDate are supplied.
.PARAMETER StartDate
    Optional explicit start timestamp (UTC or local) for the query window.
.PARAMETER EndDate
    Optional explicit end timestamp (UTC or local) for the query window.
.PARAMETER UserPrincipalName
    Optional one or more User Principal Names (UPNs) to scope the report.
.PARAMETER KeywordFilter
    Optional keyword filter passed to the Microsoft Purview audit query.
.PARAMETER IncludeResponses
    Includes AI response text paired with each user prompt when Interaction
    History content is available.
.PARAMETER TenantId
    Optional Entra tenant ID or primary domain. Required when initiating a new
    app-only connection.
.PARAMETER ClientId
    Optional Entra application (client) ID for app-only or custom delegated sign-in.
.PARAMETER CertificateThumbprint
    Optional certificate thumbprint in CurrentUser\My or LocalMachine\My for
    app-only Microsoft Graph authentication.
.PARAMETER CertificatePath
    Optional path to a .pfx or .cer certificate file for app-only authentication.
.PARAMETER CertificatePasswordEnvironmentVariable
    Optional name of the environment variable holding the password for -CertificatePath.
.PARAMETER ClientSecretEnvironmentVariable
    Optional name of the environment variable holding the client secret for
    app-only Microsoft Graph authentication.
.PARAMETER Environment
    Microsoft Graph cloud environment: Global, USGov, or USGovDoD. Defaults to Global.
.PARAMETER OutputDirectory
    Existing directory where timestamped HTML and JSON files are written when
    explicit file paths are not supplied. Defaults to the script directory.
.PARAMETER HtmlOutputPath
    Optional explicit destination path for the HTML summary report.
.PARAMETER JsonOutputPath
    Optional explicit destination path for the JSON analysis file.
.PARAMETER AuditQueryId
    Optional existing Purview auditLogQuery GUID to read records from instead of
    submitting a new Purview audit query.
.PARAMETER ForceNewAuditQuery
    Always submits a fresh Purview audit query instead of reusing a matching
    in-progress or recently completed AI Prompt Report query.
.PARAMETER SkipPurviewAudit
    Skips the Microsoft Purview audit log query and queries Graph AI Interaction
    History only.
.PARAMETER SkipInteractionHistory
    Skips Graph AI Interaction History queries and reports Purview AI audit
    metadata only.
.PARAMETER MaxUsers
    Maximum number of users to query against AI Interaction History when user
    scoping is resolved from directory enumeration. Defaults to 500.
.PARAMETER PollIntervalSeconds
    Seconds between status checks while waiting for a Purview audit query to
    complete. Defaults to 5.
.PARAMETER QueryTimeoutSeconds
    Maximum time in seconds to wait for a Purview audit query to complete.
    Defaults to 1800 (30 minutes). Specify 0 to wait without a timeout.
.PARAMETER NoLaunch
    Saves the HTML and JSON reports without launching the default browser.
.PARAMETER PassThru
    Emits a structured summary object with report paths, counts, and warnings.
.EXAMPLE
    .\ai-prompt-report.ps1 -Days 7
    Connects interactively to Microsoft Graph, queries Purview AI audit logs for
    the past 7 days, writes JSON and HTML reports, and opens the HTML summary.
.EXAMPLE
    .\ai-prompt-report.ps1 -Days 14 -TenantId contoso.onmicrosoft.com -ClientId 11111111-2222-3333-4444-555555555555 -CertificateThumbprint 0123456789ABCDEF0123456789ABCDEF01234567 -IncludeResponses
    Connects using app-only certificate authentication to retrieve both Purview
    AI compliance metadata and verbatim user prompts + AI responses across the tenant.
.EXAMPLE
    .\ai-prompt-report.ps1 -UserPrincipalName 'alice@contoso.com','bob@contoso.com' -Days 30 -NoLaunch -PassThru
    Scopes collection to specific users for 30 days without launching a browser.
.LINK
    https://learn.microsoft.com/en-us/purview/audit-copilot
.LINK
    https://learn.microsoft.com/en-us/graph/api/resources/security-auditlogquery
.LINK
    https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/api/ai-services/interaction-export/aiinteractionhistory-getallenterpriseinteractions
.NOTES
    CIAOPS - Provided as is, without warranty.
    Source - https://github.com/directorcia/Office365/blob/master/ai-prompt-report.ps1
    Windows PowerShell 5.1 or PowerShell 7+. Requires Microsoft.Graph.Authentication.
#>

#requires -Version 5.1
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', '')]
[CmdletBinding(SupportsShouldProcess)]
param(
    [ValidateRange(1, 180)]
    [int]$Days = 7,

    [AllowNull()]
    [Nullable[datetime]]$StartDate,

    [AllowNull()]
    [Nullable[datetime]]$EndDate,

    [string[]]$UserPrincipalName,

    [string]$KeywordFilter,

    [switch]$IncludeResponses,

    [ValidatePattern('\S')]
    [string]$TenantId,

    [ValidatePattern('\S')]
    [string]$ClientId,

    [ValidatePattern('\S')]
    [string]$CertificateThumbprint,

    [ValidatePattern('\S')]
    [string]$CertificatePath,

    [ValidatePattern('\S')]
    [string]$CertificatePasswordEnvironmentVariable,

    [ValidatePattern('\S')]
    [string]$ClientSecretEnvironmentVariable,

    [ValidateSet('Global', 'USGov', 'USGovDoD')]
    [string]$Environment = 'Global',

    [ValidateScript({
        if (-not (Test-Path -LiteralPath $_ -PathType Container)) {
            throw "Output directory '$_' does not exist or is not a directory."
        }
        $true
    })]
    [string]$OutputDirectory = $(
        if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).ProviderPath }
    ),

    [ValidatePattern('\S')]
    [string]$HtmlOutputPath,

    [ValidatePattern('\S')]
    [string]$JsonOutputPath,

    [ValidatePattern('\S')]
    [string]$AuditQueryId,

    [switch]$ForceNewAuditQuery,

    [switch]$SkipPurviewAudit,

    [switch]$SkipInteractionHistory,

    [ValidateRange(1, 10000)]
    [int]$MaxUsers = 500,

    [ValidateRange(1, 60)]
    [int]$PollIntervalSeconds = 5,

    [ValidateRange(0, 86400)]
    [int]$QueryTimeoutSeconds = 1800,

    [switch]$NoLaunch,

    [switch]$PassThru
)

$script:AiPromptReportVersion = '1.1.0'
$script:PurviewAiOperations = @(
    'CopilotInteraction',
    'ConnectedAIAppInteraction',
    'AIAppInteraction',
    'TeamCopilotMsgInteraction'
)
$script:PurviewAiRecordTypes = @(
    'copilotInteraction',
    'connectedAIAppInteraction',
    'aiAppInteraction',
    'teamCopilotInteraction'
)
$script:AppClassHostMap = @{
    'IPM.SkypeTeams.Message.Copilot.BizChat'    = 'BizChat'
    'IPM.SkypeTeams.Message.Copilot.Teams'      = 'Teams'
    'IPM.SkypeTeams.Message.Copilot.Word'       = 'Word'
    'IPM.SkypeTeams.Message.Copilot.Excel'      = 'Excel'
    'IPM.SkypeTeams.Message.Copilot.PowerPoint' = 'PowerPoint'
    'IPM.SkypeTeams.Message.Copilot.Outlook'    = 'Outlook'
    'IPM.SkypeTeams.Message.Copilot.OneNote'    = 'OneNote'
    'IPM.SkypeTeams.Message.Copilot.Loop'       = 'Loop'
    'IPM.SkypeTeams.Message.Copilot.WebChat'    = 'Edge'
    'IPM.SkypeTeams.Message.Copilot.CoworkChat' = 'Cowork'
    'IPM.SkypeTeams.Message.Copilot.Whiteboard' = 'Whiteboard'
    'IPM.SkypeTeams.Message.Copilot.Forms'      = 'Forms'
}
$script:FriendlyHostNames = @{
    'BizChat'                   = 'Microsoft 365 Copilot Chat'
    'Bing'                      = 'Microsoft 365 Copilot Chat (Web/Bing)'
    'Edge'                      = 'Microsoft 365 Copilot in Edge'
    'Office'                    = 'Microsoft 365 Copilot (Office.com)'
    'M365App'                   = 'Microsoft 365 App Copilot'
    'OfficeCopilotNotebook'     = 'Microsoft 365 Copilot Notebook'
    'OfficeCopilotSearchAnswer' = 'Microsoft 365 Search Copilot Answer'
    'OneNoteCopilotNotebook'    = 'OneNote Copilot Notebook'
    'Teams'                     = 'Microsoft Teams Copilot'
    'Word'                      = 'Microsoft Word Copilot'
    'Excel'                     = 'Microsoft Excel Copilot'
    'PowerPoint'                = 'Microsoft PowerPoint Copilot'
    'Outlook'                   = 'Microsoft Outlook Copilot'
    'OneNote'                   = 'Microsoft OneNote Copilot'
    'Loop'                      = 'Microsoft Loop Copilot'
    'OneDrive'                  = 'OneDrive / SharePoint Copilot'
    'SharePoint'                = 'SharePoint Copilot'
    'Forms'                     = 'Microsoft Forms Copilot'
    'Whiteboard'                = 'Microsoft Whiteboard Copilot'
    'Stream'                    = 'Microsoft Stream Copilot'
    'Cowork'                    = 'Microsoft 365 Cowork'
    'Defender'                  = 'Microsoft Security Copilot (Defender)'
    'Copilot in Defender'       = 'Microsoft Security Copilot (Defender)'
    'Copilot in Intune'         = 'Microsoft Security Copilot (Intune)'
    'Microsoft Purview'         = 'Microsoft Security Copilot (Purview)'
    'Copilot in Azure'          = 'Microsoft Copilot in Azure'
    'M365AdminCenter'           = 'Microsoft 365 Admin Center Copilot'
}

$script:ActiveInlineWidth = 0

# Detects whether the current host supports in-place single-line console updates via carriage return.
function Test-InteractiveConsole {
    try {
        if ([Console]::IsOutputRedirected) {
            return $false
        }
        return ($Host.Name -ne 'ServerRemoteHost')
    }
    catch {
        return $false
    }
}

# Clears any active single-line spinner/status output so subsequent lines start cleanly at column 0.
function Clear-PromptInlineStatus {
    if ($script:ActiveInlineWidth -gt 0) {
        Write-PromptConsole -Message ("`r" + (' ' * $script:ActiveInlineWidth) + "`r") -NoNewline
        $script:ActiveInlineWidth = 0
    }
}

# Writes formatted progress and summary lines to the console without polluting pipeline output.
function Write-PromptConsole {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '')]
    param(
        [AllowEmptyString()][string]$Message = '',
        [System.ConsoleColor]$Color = [System.ConsoleColor]::Gray,
        [switch]$NoNewline
    )

    if ($NoNewline) {
        Write-Host $Message -ForegroundColor $Color -NoNewline
    }
    else {
        Write-Host $Message -ForegroundColor $Color
    }
}

# Formats an aligned key-value console line for consistent stage output.
function Write-PromptField {
    param(
        [Parameter(Mandatory)][string]$Label,
        [AllowNull()][object]$Value,
        [int]$Indent = 4,
        [System.ConsoleColor]$Color = [System.ConsoleColor]::Gray
    )

    Clear-PromptInlineStatus
    $pad = ' ' * $Indent
    Write-PromptConsole -Message ('{0}{1,-25}: {2}' -f $pad, $Label, $Value) -Color $Color
}

# Displays an indented warning line in the console and records it for HTML/JSON output.
function Write-PromptWarning {
    param(
        [Parameter(Mandatory)][string]$Message,
        [int]$Indent = 4,
        [AllowNull()][System.Collections.Generic.List[string]]$WarningList
    )

    if ($null -ne $WarningList -and -not $WarningList.Contains($Message)) {
        $WarningList.Add($Message)
    }
    Clear-PromptInlineStatus
    $pad = ' ' * $Indent
    Write-PromptConsole -Message ("{0}[!] {1}" -f $pad, $Message) -Color Yellow
    Write-Debug "Warning: $Message"
}

# Safely reads a case-insensitive property from a PSObject or IDictionary under StrictMode.
function Get-SafePropertyValue {
    param(
        [AllowNull()][object]$InputObject,
        [Parameter(Mandatory)][string]$Name
    )

    if ($null -eq $InputObject) {
        return $null
    }
    if ($InputObject -is [System.Collections.IDictionary]) {
        foreach ($key in $InputObject.Keys) {
            if ([string]$key -ieq $Name) {
                return $InputObject[$key]
            }
        }
        return $null
    }
    foreach ($prop in $InputObject.PSObject.Properties) {
        if ($prop.Name -ieq $Name) {
            return $prop.Value
        }
    }
    return $null
}

# Neutralizes spreadsheet formula prefixes and newlines for safe CSV export.
function ConvertTo-SafeCsvText {
    param([AllowNull()][object]$Value)

    if ($null -eq $Value) {
        return ''
    }
    $rawText = [string]$Value
    $startsWithControl = $rawText -match '^[\t\r\n]'
    $normalized = $rawText -replace '[\r\n]+', ' '
    if ($startsWithControl -or $normalized -match '^[\s]*[=+\-@]') {
        return "'$normalized"
    }
    return $normalized
}

# Atomically publishes a staged file without overwriting an existing report file.
function Publish-StagedFile {
    param(
        [Parameter(Mandatory)][string]$StagedPath,
        [Parameter(Mandatory)][string]$DestinationPath
    )

    if (Test-Path -LiteralPath $DestinationPath) {
        throw "Refusing to overwrite existing report file '$DestinationPath'."
    }
    Move-Item -LiteralPath $StagedPath -Destination $DestinationPath -ErrorAction Stop
}

# Validates that a Graph URI uses HTTPS on port 443 for the expected cloud host without credentials or fragments.
function Assert-SafeGraphUri {
    param(
        [Parameter(Mandatory)][string]$Uri,
        [ValidatePattern('\S')]
        [string]$AllowedHost = 'graph.microsoft.com'
    )

    [uri]$parsed = $null
    if (-not [System.Uri]::TryCreate($Uri, [System.UriKind]::Absolute, [ref]$parsed) -or
        $parsed.Scheme -ne 'https' -or
        -not $parsed.Host.Equals($AllowedHost, [System.StringComparison]::OrdinalIgnoreCase) -or
        $parsed.Port -ne 443 -or
        -not [string]::IsNullOrEmpty($parsed.UserInfo) -or
        -not [string]::IsNullOrEmpty($parsed.Fragment)) {
        throw "Refusing an unexpected Microsoft Graph request URL: $Uri"
    }
}

# Extracts an HTTP status code from a Graph exception or ErrorDetails payload when available.
function Get-GraphErrorStatusCode {
    param([AllowNull()][object]$ErrorRecord)

    if ($null -eq $ErrorRecord) {
        return $null
    }
    $exception = Get-SafePropertyValue -InputObject $ErrorRecord -Name 'Exception'
    $responseObj = Get-SafePropertyValue -InputObject $exception -Name 'Response'
    if ($null -eq $responseObj) {
        $inner = Get-SafePropertyValue -InputObject $exception -Name 'InnerException'
        $responseObj = Get-SafePropertyValue -InputObject $inner -Name 'Response'
    }
    $rawStatus = Get-SafePropertyValue -InputObject $responseObj -Name 'StatusCode'
    if ($null -eq $rawStatus) {
        $rawStatus = Get-SafePropertyValue -InputObject $exception -Name 'StatusCode'
    }
    if ($null -ne $rawStatus) {
        [int]$parsedStatus = 0
        if ($rawStatus -is [int] -or $rawStatus -is [System.Enum]) {
            return [int]$rawStatus
        }
        if ([int]::TryParse([string]$rawStatus, [ref]$parsedStatus)) {
            return $parsedStatus
        }
    }
    $combinedText = "{0} {1}" -f [string]$exception.Message, $(if ($null -ne $ErrorRecord.ErrorDetails) { [string]$ErrorRecord.ErrorDetails.Message } else { '' })
    $statusMatch = [regex]::Match($combinedText, '\bStatus(?:\s*Code)?\s*[:=]?\s*(4\d\d|5\d\d)\b', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    if ($statusMatch.Success) {
        return [int]$statusMatch.Groups[1].Value
    }
    $namedStatusMap = @{
        'BadRequest'          = 400
        'Unauthorized'        = 401
        'Forbidden'           = 403
        'NotFound'            = 404
        'PreconditionFailed'  = 412
        'TooManyRequests'     = 429
        'InternalServerError' = 500
        'BadGateway'          = 502
        'ServiceUnavailable'  = 503
        'GatewayTimeout'      = 504
    }
    foreach ($statusName in $namedStatusMap.Keys) {
        if ($combinedText -match "\b$([regex]::Escape($statusName))\b") {
            return [int]$namedStatusMap[$statusName]
        }
    }
    return $null
}

# Resolves Retry-After delay in seconds clamped between 1 and 120 seconds.
function Get-GraphRetryDelay {
    param(
        [AllowNull()][object]$Response,
        [AllowEmptyString()][string]$ErrorText,
        [Parameter(Mandatory)][int]$DefaultSeconds
    )

    $candidates = [System.Collections.Generic.List[string]]::new()
    $headers = Get-SafePropertyValue -InputObject $Response -Name 'Headers'
    if ($null -ne $headers) {
        $retryCondition = Get-SafePropertyValue -InputObject $headers -Name 'RetryAfter'
        if ($null -ne $retryCondition) {
            $delta = Get-SafePropertyValue -InputObject $retryCondition -Name 'Delta'
            if ($null -ne $delta -and $delta -is [TimeSpan]) {
                return [Math]::Max(1, [Math]::Min([int][Math]::Ceiling($delta.TotalSeconds), 120))
            }
            $date = Get-SafePropertyValue -InputObject $retryCondition -Name 'Date'
            if ($null -ne $date -and $date -is [DateTimeOffset]) {
                $secondsFromDate = [int][Math]::Ceiling(($date - [DateTimeOffset]::UtcNow).TotalSeconds)
                return [Math]::Max(1, [Math]::Min($secondsFromDate, 120))
            }
        }
        if ($headers -is [System.Collections.IDictionary]) {
            foreach ($key in $headers.Keys) {
                if ([string]$key -ieq 'Retry-After') {
                    foreach ($val in @($headers[$key])) {
                        if ($null -ne $val) { $candidates.Add([string]$val) }
                    }
                }
            }
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($ErrorText)) {
        $match = [regex]::Match(
            $ErrorText,
            'Retry-After\s*[:=]?\s*([0-9]+|[A-Za-z]{3},\s*\d{1,2}\s+[A-Za-z]{3}\s+\d{4}\s+\d{2}:\d{2}:\d{2}\s+GMT)',
            [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
        )
        if ($match.Success) {
            $candidates.Add($match.Groups[1].Value)
        }
    }

    foreach ($candidate in $candidates) {
        $trimmed = $candidate.Trim()
        [int]$parsedSeconds = 0
        if ([int]::TryParse($trimmed, [ref]$parsedSeconds)) {
            return [Math]::Max(1, [Math]::Min($parsedSeconds, 120))
        }
        [DateTimeOffset]$parsedDate = [DateTimeOffset]::MinValue
        if ([DateTimeOffset]::TryParse(
                $trimmed,
                [System.Globalization.CultureInfo]::InvariantCulture,
                [System.Globalization.DateTimeStyles]::AssumeUniversal,
                [ref]$parsedDate)) {
            $secondsUntil = [int][Math]::Ceiling(($parsedDate - [DateTimeOffset]::UtcNow).TotalSeconds)
            return [Math]::Max(1, [Math]::Min($secondsUntil, 120))
        }
    }

    return [Math]::Max(1, [Math]::Min($DefaultSeconds, 120))
}

# Wrapper around Start-Sleep to keep retry and polling waits testable.
function Invoke-ReportWait {
    param(
        [int]$Seconds = 0,
        [int]$Milliseconds = 0
    )

    $totalMs = ($Seconds * 1000) + $Milliseconds
    if ($totalMs -gt 0) {
        Start-Sleep -Milliseconds $totalMs
    }
}

# Executes a Microsoft Graph GET or POST request with host verification and transient retry/backoff.
function Invoke-GraphRequestWithRetry {
    param(
        [Parameter(Mandatory)][string]$Uri,
        [ValidateSet('GET', 'POST')]
        [string]$Method = 'GET',
        [AllowNull()][object]$Body = $null,
        [ValidatePattern('\S')]
        [string]$AllowedHost = 'graph.microsoft.com',
        [ValidateRange(1, 10)]
        [int]$MaxAttempts = 4
    )

    Assert-SafeGraphUri -Uri $Uri -AllowedHost $AllowedHost

    $headers = @{
        Prefer = 'include-unknown-enum-members'
    }

    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        try {
            $reqParams = @{
                Method      = $Method
                Uri         = $Uri
                Headers     = $headers
                OutputType  = 'PSObject'
                ErrorAction = 'Stop'
            }
            if ($Method -eq 'POST' -and $null -ne $Body) {
                $jsonBody = if ($Body -is [string]) { $Body } else { ConvertTo-Json -InputObject $Body -Depth 10 -Compress }
                $reqParams.Body = $jsonBody
                $reqParams.ContentType = 'application/json'
            }
            return Invoke-MgGraphRequest @reqParams
        }
        catch {
            $message = [string]$_.Exception.Message
            $errorDetailsText = if ($null -ne $_.ErrorDetails) { [string]$_.ErrorDetails.Message } else { '' }
            $combinedError = "$message $errorDetailsText"

            $statusCode = Get-GraphErrorStatusCode -ErrorRecord $_
            $responseObj = Get-SafePropertyValue -InputObject $_.Exception -Name 'Response'
            if ($null -eq $responseObj -and $null -ne $_.Exception.InnerException) {
                $responseObj = Get-SafePropertyValue -InputObject $_.Exception.InnerException -Name 'Response'
            }

            $isTransient = ($statusCode -in @(429, 500, 502, 503, 504)) -or
                ($combinedError -match '\b(429|500|502|503|504)\b|Too Many Requests|throttl|Service Unavailable|Gateway Timeout')

            if (-not $isTransient -or $attempt -eq $MaxAttempts) {
                Write-Debug "Graph $Method request failed permanently on attempt $attempt of $MaxAttempts for '$Uri': $message"
                throw
            }

            $defaultBackoff = [int][Math]::Pow(2, $attempt)
            $retrySeconds = Get-GraphRetryDelay `
                -Response $responseObj `
                -ErrorText $combinedError `
                -DefaultSeconds $defaultBackoff

            Write-PromptWarning -Indent 6 -Message "Microsoft Graph throttled or returned a transient error; retrying in $retrySeconds seconds (attempt $attempt of $MaxAttempts)."
            Invoke-ReportWait -Seconds $retrySeconds
        }
    }
}

# Follows Microsoft Graph OData @odata.nextLink pagination with loop and host protection.
function Get-GraphCollection {
    param(
        [Parameter(Mandatory)][string]$Uri,
        [ValidatePattern('\S')]
        [string]$AllowedHost = 'graph.microsoft.com'
    )

    $visitedUris = [System.Collections.Generic.HashSet[string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )

    do {
        if (-not $visitedUris.Add($Uri)) {
            throw "Microsoft Graph returned a repeated pagination URL: $Uri"
        }

        Assert-SafeGraphUri -Uri $Uri -AllowedHost $AllowedHost

        $response = Invoke-GraphRequestWithRetry -Uri $Uri -Method 'GET' -AllowedHost $AllowedHost
        $hasValue = ($null -ne $response) -and (
            ($response -is [System.Collections.IDictionary] -and $response.Contains('value')) -or
            ($null -ne $response.PSObject.Properties['value'])
        )
        if (-not $hasValue) {
            throw "Microsoft Graph returned an invalid collection response for '$Uri'."
        }

        $items = Get-SafePropertyValue -InputObject $response -Name 'value'
        if ($null -ne $items) {
            foreach ($item in $items) {
                if ($null -ne $item) {
                    $item
                }
            }
        }
        $Uri = [string](Get-SafePropertyValue -InputObject $response -Name '@odata.nextLink')
    } while (-not [string]::IsNullOrWhiteSpace($Uri))
}

# Normalizes any timestamp string or DateTime value into an ISO-8601 UTC string (yyyy-MM-ddTHH:mm:ss.fffZ).
function ConvertTo-UtcIsoString {
    param([AllowNull()][object]$Value)

    if ($null -eq $Value) {
        return ''
    }
    if ($Value -is [DateTimeOffset]) {
        return $Value.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss.fffZ', [System.Globalization.CultureInfo]::InvariantCulture)
    }
    if ($Value -is [datetime]) {
        $utcDt = if ($Value.Kind -eq [System.DateTimeKind]::Unspecified) {
            [datetime]::SpecifyKind($Value, [System.DateTimeKind]::Utc)
        }
        else {
            $Value.ToUniversalTime()
        }
        return $utcDt.ToString('yyyy-MM-ddTHH:mm:ss.fffZ', [System.Globalization.CultureInfo]::InvariantCulture)
    }
    $text = ([string]$Value).Trim()
    if ([string]::IsNullOrWhiteSpace($text)) {
        return ''
    }
    [DateTimeOffset]$dto = [DateTimeOffset]::MinValue
    if ([DateTimeOffset]::TryParse(
            $text,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::AssumeUniversal -bor [System.Globalization.DateTimeStyles]::AdjustToUniversal,
            [ref]$dto)) {
        return $dto.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss.fffZ', [System.Globalization.CultureInfo]::InvariantCulture)
    }
    return $text
}

# Resolves a human-friendly AI application/host label from AppHost, AppIdentity, AppClass, and AgentName.
function Resolve-FriendlyAiHost {
    param(
        [AllowNull()][string]$AppHost,
        [AllowNull()][string]$AppIdentity,
        [AllowNull()][string]$AppClass,
        [AllowNull()][string]$Workload,
        [AllowNull()][string]$AgentName
    )

    $effectiveHost = if (-not [string]::IsNullOrWhiteSpace($AppHost)) { $AppHost.Trim() } else { '' }
    if ([string]::IsNullOrWhiteSpace($effectiveHost) -and -not [string]::IsNullOrWhiteSpace($AppClass)) {
        $trimmedClass = $AppClass.Trim()
        foreach ($classKey in $script:AppClassHostMap.Keys) {
            if ($trimmedClass.Equals($classKey, [System.StringComparison]::OrdinalIgnoreCase)) {
                $effectiveHost = $script:AppClassHostMap[$classKey]
                break
            }
        }
        if ([string]::IsNullOrWhiteSpace($effectiveHost) -and $trimmedClass -match '\.Copilot\.([A-Za-z0-9_]+)$') {
            $effectiveHost = $Matches[1]
        }
    }

    $friendly = ''
    if (-not [string]::IsNullOrWhiteSpace($effectiveHost)) {
        foreach ($hostKey in $script:FriendlyHostNames.Keys) {
            if ($effectiveHost.Equals($hostKey, [System.StringComparison]::OrdinalIgnoreCase)) {
                $friendly = $script:FriendlyHostNames[$hostKey]
                break
            }
        }
    }

    if ([string]::IsNullOrWhiteSpace($friendly)) {
        if (-not [string]::IsNullOrWhiteSpace($AppIdentity)) {
            $idText = $AppIdentity.Trim()
            if ($idText -match '(?i)^Copilot\.Studio\.') {
                $friendly = if (-not [string]::IsNullOrWhiteSpace($effectiveHost)) {
                    "Copilot Studio Agent ($effectiveHost)"
                }
                else {
                    'Copilot Studio Agent'
                }
            }
            elseif ($idText -match '(?i)^ConnectedAIApp\.([^.]+)\.(.+)$') {
                $friendly = "Connected AI App ($($Matches[2]))"
            }
            elseif ($idText -match '(?i)^AIApp\.([^.]+)\.(.+)$') {
                $friendly = "AI App ($($Matches[2]))"
            }
        }
    }

    if ([string]::IsNullOrWhiteSpace($friendly)) {
        if (-not [string]::IsNullOrWhiteSpace($effectiveHost)) {
            $friendly = $effectiveHost
        }
        elseif (-not [string]::IsNullOrWhiteSpace($Workload)) {
            $friendly = $Workload.Trim()
        }
        else {
            $friendly = 'Microsoft 365 AI'
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($AgentName)) {
        $cleanAgent = $AgentName.Trim()
        if ($friendly -notmatch [regex]::Escape($cleanAgent)) {
            $friendly = "$friendly - $cleanAgent"
        }
    }

    return [pscustomobject]@{
        AppHost         = if (-not [string]::IsNullOrWhiteSpace($effectiveHost)) { $effectiveHost } else { 'Unknown' }
        AppHostFriendly = $friendly
    }
}

# Extracts clean readable text from an aiInteraction body and AdaptiveCard attachments.
function ConvertFrom-InteractionBody {
    param(
        [AllowNull()][object]$Body,
        [AllowNull()][object]$Attachments
    )

    $rawContent = [string](Get-SafePropertyValue -InputObject $Body -Name 'content')
    $contentType = [string](Get-SafePropertyValue -InputObject $Body -Name 'contentType')

    $cleaned = $rawContent
    if (-not [string]::IsNullOrWhiteSpace($cleaned)) {
        $cleaned = [regex]::Replace($cleaned, '<attachment\b[^>]*>\s*</attachment>', '', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        $cleaned = [regex]::Replace($cleaned, '<attachment\b[^>]*/>', '', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        if ($contentType -ieq 'html' -or $cleaned -match '<(?:p|div|br|span|ul|ol|li|a|b|strong|i|em)\b') {
            $cleaned = [regex]::Replace($cleaned, '<br\s*/?>', "`n", [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            $cleaned = [regex]::Replace($cleaned, '</(?:p|div|li|tr|h[1-6])>', "`n", [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            $cleaned = [regex]::Replace($cleaned, '<[^>]+>', '')
            $cleaned = [System.Net.WebUtility]::HtmlDecode($cleaned)
        }
        $cleaned = ($cleaned -replace "(\r?\n){3,}", "`n`n").Trim()
    }

    if ([string]::IsNullOrWhiteSpace($cleaned) -and $null -ne $Attachments) {
        $cardTexts = [System.Collections.Generic.List[string]]::new()
        foreach ($att in @($Attachments)) {
            $attType = [string](Get-SafePropertyValue -InputObject $att -Name 'contentType')
            $attContent = [string](Get-SafePropertyValue -InputObject $att -Name 'content')
            if ($attType -match 'adaptive' -and -not [string]::IsNullOrWhiteSpace($attContent)) {
                try {
                    $cardObj = $attContent | ConvertFrom-Json -ErrorAction Stop
                    $cardBody = Get-SafePropertyValue -InputObject $cardObj -Name 'body'
                    $preferredBlock = $null
                    foreach ($block in @($cardBody)) {
                        $blockId = [string](Get-SafePropertyValue -InputObject $block -Name 'id')
                        $blockText = [string](Get-SafePropertyValue -InputObject $block -Name 'text')
                        if ($blockId -ieq 'MessageTextField' -and -not [string]::IsNullOrWhiteSpace($blockText)) {
                            $preferredBlock = $blockText.Trim()
                            break
                        }
                    }
                    if (-not [string]::IsNullOrWhiteSpace($preferredBlock)) {
                        $cardTexts.Add($preferredBlock)
                    }
                    else {
                        foreach ($block in @($cardBody)) {
                            $blockText = [string](Get-SafePropertyValue -InputObject $block -Name 'text')
                            if (-not [string]::IsNullOrWhiteSpace($blockText)) {
                                $cardTexts.Add($blockText.Trim())
                                break
                            }
                        }
                    }
                }
                catch {
                    Write-Debug "Unable to parse AdaptiveCard attachment JSON: $($_.Exception.Message)"
                }
            }
        }
        if ($cardTexts.Count -gt 0) {
            $cleaned = ($cardTexts -join "`n`n").Trim()
        }
    }

    return [string]$cleaned
}

# Loads an X509Certificate2 from a certificate path with optional password env var for app-only Graph sign-in.
function Import-GraphCertificate {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', '')]
    param(
        [Parameter(Mandatory)][string]$Path,
        [AllowNull()][string]$PasswordEnvironmentVariable
    )

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw "Certificate file '$Path' was not found."
    }
    $resolvedPath = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).ProviderPath
    if (-not [string]::IsNullOrWhiteSpace($PasswordEnvironmentVariable)) {
        $certPassword = [Environment]::GetEnvironmentVariable($PasswordEnvironmentVariable)
        if ([string]::IsNullOrEmpty($certPassword)) {
            throw "Environment variable '$PasswordEnvironmentVariable' for CertificatePath '$resolvedPath' is not set or empty."
        }
        return [System.Security.Cryptography.X509Certificates.X509Certificate2]::new(
            $resolvedPath,
            $certPassword,
            [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable
        )
    }
    return [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($resolvedPath)
}

# Connects to Microsoft Graph (reusing an active session when compatible, or authenticating via app-only or delegated mode).
function Connect-PromptReportGraph {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', '')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingUsernameAndPasswordParams', '')]
    param(
        [string]$TargetTenantId,
        [string]$AppClientId,
        [string]$CertThumbprint,
        [string]$CertPath,
        [string]$CertPasswordEnvVar,
        [string]$SecretEnvVar,
        [string]$GraphEnvironment = 'Global',
        [switch]$OmitPurviewAudit
    )

    $requiredCommands = @('Connect-MgGraph', 'Invoke-MgGraphRequest', 'Get-MgContext', 'Disconnect-MgGraph')
    $missingCommands = @(
        $requiredCommands | Where-Object { -not (Get-Command $_ -ErrorAction SilentlyContinue) }
    )
    if ($missingCommands.Count -gt 0) {
        throw "Microsoft.Graph.Authentication is required (missing: $($missingCommands -join ', ')). Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser"
    }

    $wantsAppOnly = (-not [string]::IsNullOrWhiteSpace($CertThumbprint)) -or
        (-not [string]::IsNullOrWhiteSpace($CertPath)) -or
        (-not [string]::IsNullOrWhiteSpace($SecretEnvVar))

    if ($wantsAppOnly) {
        if ([string]::IsNullOrWhiteSpace($AppClientId) -or [string]::IsNullOrWhiteSpace($TargetTenantId)) {
            throw 'App-only authentication (-CertificateThumbprint, -CertificatePath, or -ClientSecretEnvironmentVariable) requires both -ClientId and -TenantId.'
        }
    }

    $existingContext = Get-MgContext
    $existingTenantId = [string](Get-SafePropertyValue -InputObject $existingContext -Name 'TenantId')
    $existingEnv = [string](Get-SafePropertyValue -InputObject $existingContext -Name 'Environment')
    $existingAuthType = [string](Get-SafePropertyValue -InputObject $existingContext -Name 'AuthType')
    $existingScopes = @(Get-SafePropertyValue -InputObject $existingContext -Name 'Scopes' | Where-Object { $_ } | ForEach-Object { [string]$_ })

    if (-not $wantsAppOnly -and -not [string]::IsNullOrWhiteSpace($existingTenantId)) {
        $envMatches = [string]::IsNullOrWhiteSpace($existingEnv) -or
            $existingEnv.Equals($GraphEnvironment, [System.StringComparison]::OrdinalIgnoreCase)
        $tenantMatches = [string]::IsNullOrWhiteSpace($TargetTenantId) -or
            $existingTenantId.Equals($TargetTenantId, [System.StringComparison]::OrdinalIgnoreCase)
        $hasNeededScope = ($existingAuthType -ieq 'AppOnly') -or
            ($OmitPurviewAudit -and ($existingScopes -contains 'AiEnterpriseInteraction.Read.All' -or $existingScopes -contains 'AiEnterpriseInteraction.Read')) -or
            (-not $OmitPurviewAudit -and ($existingScopes -contains 'AuditLogsQuery.Read.All'))

        if ($envMatches -and $tenantMatches -and $hasNeededScope) {
            return [pscustomobject]@{
                Context          = $existingContext
                OpenedNewSession = $false
                ReusedSession    = $true
            }
        }
    }

    $connectParams = @{
        Environment = $GraphEnvironment
        NoWelcome   = $true
        ErrorAction = 'Stop'
    }

    if ($wantsAppOnly) {
        $connectParams.ClientId = $AppClientId
        $connectParams.TenantId = $TargetTenantId
        if (-not [string]::IsNullOrWhiteSpace($CertThumbprint)) {
            $connectParams.CertificateThumbprint = $CertThumbprint
        }
        elseif (-not [string]::IsNullOrWhiteSpace($CertPath)) {
            $connectParams.Certificate = Import-GraphCertificate -Path $CertPath -PasswordEnvironmentVariable $CertPasswordEnvVar
        }
        else {
            $secretPlain = [Environment]::GetEnvironmentVariable($SecretEnvVar)
            if ([string]::IsNullOrEmpty($secretPlain)) {
                throw "Environment variable '$SecretEnvVar' is not set or empty."
            }
            $secureSecret = [System.Security.SecureString]::new()
            foreach ($secretChar in $secretPlain.ToCharArray()) {
                $secureSecret.AppendChar($secretChar)
            }
            $secureSecret.MakeReadOnly()
            $connectParams.ClientSecretCredential = [System.Management.Automation.PSCredential]::new($AppClientId, $secureSecret)
        }
    }
    else {
        $requestedScopes = [System.Collections.Generic.List[string]]::new()
        if (-not $OmitPurviewAudit) {
            $requestedScopes.Add('AuditLogsQuery.Read.All')
        }
        $requestedScopes.Add('User.Read')
        $connectParams.Scopes = $requestedScopes.ToArray()
        if (-not [string]::IsNullOrWhiteSpace($TargetTenantId)) {
            $connectParams.TenantId = $TargetTenantId
        }
        if (-not [string]::IsNullOrWhiteSpace($AppClientId)) {
            $connectParams.ClientId = $AppClientId
        }
    }

    Connect-MgGraph @connectParams | Out-Null
    $newContext = Get-MgContext
    if ($null -eq $newContext -or [string]::IsNullOrWhiteSpace([string](Get-SafePropertyValue -InputObject $newContext -Name 'TenantId'))) {
        throw 'Microsoft Graph authentication completed without an active tenant context.'
    }

    return [pscustomobject]@{
        Context          = $newContext
        OpenedNewSession = $true
        ReusedSession    = $false
    }
}

# Searches recent Purview auditLogQueries for an existing in-progress or succeeded AI Prompt Report query matching the window and filters.
function Find-MatchingPurviewAuditQuery {
    param(
        [Parameter(Mandatory)][string]$QueriesBaseUri,
        [Parameter(Mandatory)][string]$AllowedHost,
        [Parameter(Mandatory)][datetime]$StartUtc,
        [Parameter(Mandatory)][datetime]$EndUtc,
        [AllowNull()][string[]]$CleanUsers,
        [AllowNull()][string]$Keyword
    )

    try {
        $listResp = Invoke-GraphRequestWithRetry -Uri "${QueriesBaseUri}?`$top=20" -Method 'GET' -AllowedHost $AllowedHost
        $existingItems = @(Get-SafePropertyValue -InputObject $listResp -Name 'value')
        if ($existingItems.Count -eq 0) {
            return $null
        }

        $targetKw = if ([string]::IsNullOrWhiteSpace($Keyword)) { '' } else { $Keyword.Trim() }
        $targetUserKey = @($CleanUsers | Sort-Object) -join '|'
        $matchesList = [System.Collections.Generic.List[object]]::new()

        foreach ($item in $existingItems) {
            if ($null -eq $item) { continue }
            $dName = [string](Get-SafePropertyValue -InputObject $item -Name 'displayName')
            $qStatus = [string](Get-SafePropertyValue -InputObject $item -Name 'status')
            $qId = [string](Get-SafePropertyValue -InputObject $item -Name 'id')
            if ([string]::IsNullOrWhiteSpace($qId) -or $dName -notlike 'AI Prompt Report *') {
                continue
            }
            if ($qStatus -notin @('succeeded', 'running', 'notStarted')) {
                continue
            }

            # Do not attach to an older unindexed running/queued search that lacked recordTypeFilters.
            if ($qStatus -ne 'succeeded') {
                $existingRecTypes = @(
                    Get-SafePropertyValue -InputObject $item -Name 'recordTypeFilters' |
                        Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }
                )
                if ($existingRecTypes.Count -eq 0) {
                    continue
                }
            }

            $qStartRaw = [string](Get-SafePropertyValue -InputObject $item -Name 'filterStartDateTime')
            $qEndRaw = [string](Get-SafePropertyValue -InputObject $item -Name 'filterEndDateTime')
            [DateTimeOffset]$qStartDto = [DateTimeOffset]::MinValue
            [DateTimeOffset]$qEndDto = [DateTimeOffset]::MinValue
            if (-not [DateTimeOffset]::TryParse($qStartRaw, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AssumeUniversal, [ref]$qStartDto) -or
                -not [DateTimeOffset]::TryParse($qEndRaw, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AssumeUniversal, [ref]$qEndDto)) {
                continue
            }

            $startDiffMin = [Math]::Abs(($qStartDto.UtcDateTime - $StartUtc).TotalMinutes)
            $endDiffMin = [Math]::Abs(($qEndDto.UtcDateTime - $EndUtc).TotalMinutes)
            if ($startDiffMin -gt 90 -or $endDiffMin -gt 90) {
                continue
            }

            $qKw = [string](Get-SafePropertyValue -InputObject $item -Name 'keywordFilter')
            if ($null -eq $qKw) { $qKw = '' }
            if (-not $qKw.Trim().Equals($targetKw, [System.StringComparison]::OrdinalIgnoreCase)) {
                continue
            }

            $qUsers = @(
                Get-SafePropertyValue -InputObject $item -Name 'userPrincipalNameFilters' |
                    Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } |
                    ForEach-Object { ([string]$_).Trim().ToLowerInvariant() } |
                    Sort-Object
            ) -join '|'
            if ($qUsers -ne $targetUserKey.ToLowerInvariant()) {
                continue
            }

            $priority = switch ($qStatus) {
                'succeeded'  { 0 }
                'running'    { 1 }
                default      { 2 }
            }
            $matchesList.Add([pscustomobject]@{
                Priority = $priority
                EndDelta = $endDiffMin
                Query    = $item
            })
        }

        if ($matchesList.Count -gt 0) {
            $best = @($matchesList | Sort-Object Priority, EndDelta)[0]
            return $best.Query
        }
    }
    catch {
        Write-Debug "Recent Purview query check skipped: $($_.Exception.Message)"
    }
    return $null
}

# Estimates typical Microsoft Purview async audit search duration based on lookback span and user scoping.
function Get-PurviewSearchEstimate {
    param(
        [Parameter(Mandatory)][datetime]$StartUtc,
        [Parameter(Mandatory)][datetime]$EndUtc,
        [int]$ScopedUserCount = 0
    )

    $spanDays = [Math]::Max(0.1, ($EndUtc - $StartUtc).TotalDays)
    $roundedDays = [int][Math]::Max(1, [Math]::Round($spanDays))
    $isUserScoped = ($ScopedUserCount -gt 0)

    if ($isUserScoped -and $roundedDays -le 7) {
        $shortRange = '2-8 min'
        $upperMin = 8
    }
    elseif ($roundedDays -le 2) {
        $shortRange = '3-10 min'
        $upperMin = 10
    }
    elseif ($roundedDays -le 7) {
        $shortRange = '5-15 min'
        $upperMin = 15
    }
    elseif ($roundedDays -le 30) {
        $shortRange = if ($isUserScoped) { '5-15 min' } else { '10-25 min' }
        $upperMin = if ($isUserScoped) { 15 } else { 25 }
    }
    else {
        $shortRange = if ($isUserScoped) { '10-25 min' } else { '15-45+ min' }
        $upperMin = if ($isUserScoped) { 25 } else { 45 }
    }

    $scopeText = if ($isUserScoped) { "$ScopedUserCount user(s)" } else { 'all users' }
    return [pscustomobject]@{
        ShortRange   = $shortRange
        UpperMinutes = $upperMin
        DetailText   = "Typically $shortRange for $roundedDays day(s) across $scopeText (async Purview batch queue; longer if service queue is busy)"
    }
}

# Submits or reuses a Microsoft Purview Audit Log query and polls until completion.
function Invoke-PurviewAiAuditQuery {
    param(
        [Parameter(Mandatory)][string]$GraphRoot,
        [Parameter(Mandatory)][string]$AllowedHost,
        [Parameter(Mandatory)][datetime]$StartUtc,
        [Parameter(Mandatory)][datetime]$EndUtc,
        [AllowNull()][string[]]$UserFilters,
        [AllowNull()][string]$Keyword,
        [AllowNull()][string]$ExistingQueryId,
        [switch]$CreateNewQuery,
        [int]$PollSeconds = 5,
        [int]$TimeoutSeconds = 1800,
        [AllowNull()][System.Collections.Generic.List[string]]$WarningList
    )

    $queriesBaseUri = "$GraphRoot/beta/security/auditLog/queries"
    $queryId = ''
    $queryObj = $null
    $cleanUsers = @($UserFilters | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { ([string]$_).Trim() })

    if (-not [string]::IsNullOrWhiteSpace($ExistingQueryId)) {
        $queryId = $ExistingQueryId.Trim()
        Write-PromptField -Indent 4 -Label 'Purview audit query' -Value "Reusing specified query ID $queryId"
        $escapedExisting = [uri]::EscapeDataString($queryId)
        $queryObj = Invoke-GraphRequestWithRetry -Uri "$queriesBaseUri/$escapedExisting" -Method 'GET' -AllowedHost $AllowedHost
    }
    else {
        if (-not $CreateNewQuery) {
            $reusable = Find-MatchingPurviewAuditQuery `
                -QueriesBaseUri $queriesBaseUri `
                -AllowedHost $AllowedHost `
                -StartUtc $StartUtc `
                -EndUtc $EndUtc `
                -CleanUsers $cleanUsers `
                -Keyword $Keyword
            if ($null -ne $reusable) {
                $queryObj = $reusable
                $queryId = [string](Get-SafePropertyValue -InputObject $queryObj -Name 'id')
                $reuseStatus = [string](Get-SafePropertyValue -InputObject $queryObj -Name 'status')
                Write-PromptField -Indent 4 -Label 'Purview audit query' -Value "Reusing recent query $queryId (status: $reuseStatus)" -Color Green
            }
        }

        if ($null -eq $queryObj) {
            $displayName = "AI Prompt Report $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
            $requestBody = [ordered]@{
                displayName         = $displayName
                filterStartDateTime = $StartUtc.ToString('yyyy-MM-ddTHH:mm:ssZ', [System.Globalization.CultureInfo]::InvariantCulture)
                filterEndDateTime   = $EndUtc.ToString('yyyy-MM-ddTHH:mm:ssZ', [System.Globalization.CultureInfo]::InvariantCulture)
                recordTypeFilters   = [string[]]@($script:PurviewAiRecordTypes)
                operationFilters    = [string[]]@($script:PurviewAiOperations)
            }
            if ($cleanUsers.Count -gt 0) {
                $requestBody['userPrincipalNameFilters'] = [string[]]$cleanUsers
            }
            if (-not [string]::IsNullOrWhiteSpace($Keyword)) {
                $requestBody['keywordFilter'] = $Keyword.Trim()
            }

            Write-PromptConsole '    Submitting Purview AI audit log search...' -Color Gray
            try {
                $queryObj = Invoke-GraphRequestWithRetry -Uri $queriesBaseUri -Method 'POST' -Body $requestBody -AllowedHost $AllowedHost
            }
            catch {
                $postStatus = Get-GraphErrorStatusCode -ErrorRecord $_
                if ($postStatus -eq 400 -and $requestBody.Contains('recordTypeFilters')) {
                    Write-Debug 'Retrying Purview audit query submission without recordTypeFilters.'
                    $requestBody.Remove('recordTypeFilters')
                    $queryObj = Invoke-GraphRequestWithRetry -Uri $queriesBaseUri -Method 'POST' -Body $requestBody -AllowedHost $AllowedHost
                }
                else {
                    throw
                }
            }
            $queryId = [string](Get-SafePropertyValue -InputObject $queryObj -Name 'id')
            if ([string]::IsNullOrWhiteSpace($queryId)) {
                throw 'Microsoft Purview audit query submission did not return a query ID.'
            }
            Write-PromptField -Indent 4 -Label 'Purview query ID' -Value $queryId
        }
    }

    $escapedQueryId = [uri]::EscapeDataString($queryId)
    $statusUri = "$queriesBaseUri/$escapedQueryId"
    $searchStartedUtc = [datetime]::UtcNow
    $hasTimeout = ($TimeoutSeconds -gt 0)
    $deadlineUtc = if ($hasTimeout) { $searchStartedUtc.AddSeconds($TimeoutSeconds) } else { [datetime]::MaxValue }
    $status = [string](Get-SafePropertyValue -InputObject $queryObj -Name 'status')
    $estimate = Get-PurviewSearchEstimate -StartUtc $StartUtc -EndUtc $EndUtc -ScopedUserCount $cleanUsers.Count
    $timeoutText = if ($hasTimeout) {
        '{0:00}:{1:00}' -f [int][Math]::Floor($TimeoutSeconds / 60), ($TimeoutSeconds % 60)
    }
    else {
        'none'
    }
    $spinnerFrames = @('|', '/', '-', '\')
    $frameIndex = 0
    $lastLoggedStatus = ''

    if ($status -in @('', 'notStarted', 'running')) {
        Write-PromptField -Indent 4 -Label 'Estimated wait' -Value $estimate.DetailText
    }

    try {
        while ($status -in @('', 'notStarted', 'running')) {
            if ($hasTimeout -and [datetime]::UtcNow -ge $deadlineUtc) {
                Clear-PromptInlineStatus
                throw "Purview audit query '$queryId' timed out after ${TimeoutSeconds}s (last status: '$status'). Re-run with -AuditQueryId '$queryId' once completed (or pass -QueryTimeoutSeconds 0 to wait indefinitely)."
            }

            $statusLabel = if ([string]::IsNullOrWhiteSpace($status)) { 'starting' } else { $status }
            $phaseLabel = if ($statusLabel -eq 'notStarted') { 'notStarted (queued)' } else { $statusLabel }
            if (Test-InteractiveConsole) {
                $totalWaitMs = [Math]::Max(250, ($PollSeconds * 1000))
                $sliceMs = 250
                for ($elapsedSlice = 0; $elapsedSlice -lt $totalWaitMs; $elapsedSlice += $sliceMs) {
                    $elapsedSpan = [datetime]::UtcNow - $searchStartedUtc
                    $elapsedText = '{0:00}:{1:00}' -f [int][Math]::Floor($elapsedSpan.TotalMinutes), $elapsedSpan.Seconds
                    $estHint = if ($elapsedSpan.TotalMinutes -le $estimate.UpperMinutes) {
                        "est. $($estimate.ShortRange)"
                    }
                    else {
                        "Purview queue busy, timeout $timeoutText"
                    }
                    $glyph = $spinnerFrames[$frameIndex % $spinnerFrames.Count]
                    $frameIndex++

                    $lineText = "    [$glyph] Waiting for Purview audit search ($phaseLabel | $elapsedText | $estHint)..."
                    try {
                        if ([Console]::WindowWidth -gt 24 -and $lineText.Length -ge [Console]::WindowWidth) {
                            $lineText = $lineText.Substring(0, [Console]::WindowWidth - 2)
                        }
                    }
                    catch {
                        Write-Debug "Console width unavailable: $($_.Exception.Message)"
                    }

                    if ($lineText.Length -lt $script:ActiveInlineWidth) {
                        $paddedLine = $lineText + (' ' * ($script:ActiveInlineWidth - $lineText.Length))
                    }
                    else {
                        $paddedLine = $lineText
                        $script:ActiveInlineWidth = $lineText.Length
                    }

                    Write-PromptConsole -Message ("`r" + $paddedLine) -Color Cyan -NoNewline
                    $stepMs = [Math]::Min($sliceMs, ($totalWaitMs - $elapsedSlice))
                    Invoke-ReportWait -Milliseconds $stepMs
                }
            }
            else {
                if ($statusLabel -ne $lastLoggedStatus) {
                    Write-PromptConsole "      Waiting for Purview audit search '$queryId' (status: $phaseLabel | est. $($estimate.ShortRange))..." -Color Gray
                    $lastLoggedStatus = $statusLabel
                }
                Invoke-ReportWait -Seconds $PollSeconds
            }

            $queryObj = Invoke-GraphRequestWithRetry -Uri $statusUri -Method 'GET' -AllowedHost $AllowedHost
            $status = [string](Get-SafePropertyValue -InputObject $queryObj -Name 'status')
            if ([string]::IsNullOrWhiteSpace($status)) {
                throw "Purview audit query '$queryId' returned an empty status payload."
            }
        }
    }
    finally {
        Clear-PromptInlineStatus
    }

    $finalElapsed = [datetime]::UtcNow - $searchStartedUtc
    $finalElapsedText = '{0:00}:{1:00}' -f [int][Math]::Floor($finalElapsed.TotalMinutes), $finalElapsed.Seconds
    Write-PromptField -Indent 4 -Label 'Purview search status' -Value "$status ($finalElapsedText elapsed)" -Color $(if ($status -eq 'succeeded') { [System.ConsoleColor]::Green } else { [System.ConsoleColor]::Yellow })

    if ($status -ne 'succeeded') {
        throw "Purview audit query '$queryId' finished with non-success status '$status'."
    }

    $limitExceeded = [bool](Get-SafePropertyValue -InputObject $queryObj -Name 'isRecordCountLimitExceeded')
    if ($limitExceeded) {
        Write-PromptWarning -Indent 4 -WarningList $WarningList -Message "Purview audit query '$queryId' exceeded the per-query record count limit. Narrow -Days or filter with -UserPrincipalName for complete audit coverage."
    }

    Write-PromptConsole '    Retrieving Purview AI audit records...' -Color Gray
    $recordsUri = "$statusUri/records"
    $rawRecords = @(Get-GraphCollection -Uri $recordsUri -AllowedHost $AllowedHost)

    return [pscustomobject]@{
        QueryId                  = $queryId
        Status                   = $status
        RecordCountLimitExceeded = $limitExceeded
        Records                  = [object[]]$rawRecords
    }
}

# Parses raw Purview auditLogRecord objects into structured AI prompt audit items.
function ConvertFrom-PurviewAuditRecord {
    param(
        [AllowEmptyCollection()][object[]]$Records,
        [AllowNull()][hashtable]$SensitivityLabelMap
    )

    $parsedList = [System.Collections.Generic.List[object]]::new()

    foreach ($record in @($Records)) {
        if ($null -eq $record) {
            continue
        }

        $auditRecordId = [string](Get-SafePropertyValue -InputObject $record -Name 'id')
        $createdRaw = Get-SafePropertyValue -InputObject $record -Name 'createdDateTime'
        $recordType = [string](Get-SafePropertyValue -InputObject $record -Name 'auditLogRecordType')
        $operation = [string](Get-SafePropertyValue -InputObject $record -Name 'operation')
        $service = [string](Get-SafePropertyValue -InputObject $record -Name 'service')
        $recordUserId = [string](Get-SafePropertyValue -InputObject $record -Name 'userId')
        $upn = [string](Get-SafePropertyValue -InputObject $record -Name 'userPrincipalName')
        $clientIp = [string](Get-SafePropertyValue -InputObject $record -Name 'clientIp')

        $auditData = Get-SafePropertyValue -InputObject $record -Name 'auditData'
        if ($auditData -is [string] -and -not [string]::IsNullOrWhiteSpace($auditData)) {
            try {
                $auditData = $auditData | ConvertFrom-Json -ErrorAction Stop
            }
            catch {
                Write-Debug "Unable to parse string auditData on record '$auditRecordId': $($_.Exception.Message)"
            }
        }

        if ([string]::IsNullOrWhiteSpace($upn)) {
            $upn = [string](Get-SafePropertyValue -InputObject $auditData -Name 'UserId')
        }
        if ([string]::IsNullOrWhiteSpace($recordUserId)) {
            $recordUserId = [string](Get-SafePropertyValue -InputObject $auditData -Name 'UserKey')
        }
        if ([string]::IsNullOrWhiteSpace($service)) {
            $service = [string](Get-SafePropertyValue -InputObject $auditData -Name 'Workload')
        }
        if ([string]::IsNullOrWhiteSpace($operation)) {
            $operation = [string](Get-SafePropertyValue -InputObject $auditData -Name 'Operation')
        }
        if ([string]::IsNullOrWhiteSpace($clientIp)) {
            $clientIp = [string](Get-SafePropertyValue -InputObject $auditData -Name 'ClientIP')
        }
        if ($null -eq $createdRaw -or [string]::IsNullOrWhiteSpace([string]$createdRaw)) {
            $createdRaw = Get-SafePropertyValue -InputObject $auditData -Name 'CreationTime'
        }

        $copilotData = Get-SafePropertyValue -InputObject $auditData -Name 'CopilotEventData'
        $appHost = [string](Get-SafePropertyValue -InputObject $copilotData -Name 'AppHost')
        if ([string]::IsNullOrWhiteSpace($appHost)) {
            $appHost = [string](Get-SafePropertyValue -InputObject $auditData -Name 'AppHost')
        }

        $appIdentity = [string](Get-SafePropertyValue -InputObject $auditData -Name 'AppIdentity')
        if ([string]::IsNullOrWhiteSpace($appIdentity)) {
            $appIdentity = [string](Get-SafePropertyValue -InputObject $copilotData -Name 'AppIdentity')
        }

        $agentId = [string](Get-SafePropertyValue -InputObject $auditData -Name 'AgentId')
        if ([string]::IsNullOrWhiteSpace($agentId)) {
            $agentId = [string](Get-SafePropertyValue -InputObject $copilotData -Name 'AgentId')
        }

        $agentName = [string](Get-SafePropertyValue -InputObject $auditData -Name 'AgentName')
        if ([string]::IsNullOrWhiteSpace($agentName)) {
            $agentName = [string](Get-SafePropertyValue -InputObject $copilotData -Name 'AgentName')
        }

        $clientRegion = [string](Get-SafePropertyValue -InputObject $auditData -Name 'ClientRegion')
        $dlpDeferred = Get-SafePropertyValue -InputObject $auditData -Name 'DLPEvaluationDeferred'
        if ($null -eq $dlpDeferred) {
            $dlpDeferred = Get-SafePropertyValue -InputObject $copilotData -Name 'DLPEvaluationDeferred'
        }

        $threadId = [string](Get-SafePropertyValue -InputObject $copilotData -Name 'ThreadId')
        if ([string]::IsNullOrWhiteSpace($threadId)) {
            $threadId = [string](Get-SafePropertyValue -InputObject $auditData -Name 'ThreadId')
        }

        # Plugins & public web search detection
        $rawPlugins = Get-SafePropertyValue -InputObject $copilotData -Name 'AISystemPlugin'
        if ($null -eq $rawPlugins) {
            $rawPlugins = Get-SafePropertyValue -InputObject $auditData -Name 'AISystemPlugin'
        }
        $pluginNames = [System.Collections.Generic.List[string]]::new()
        $webSearchUsed = $false
        foreach ($plugin in @($rawPlugins)) {
            if ($null -eq $plugin) { continue }
            $pluginId = [string](Get-SafePropertyValue -InputObject $plugin -Name 'Id')
            $pluginName = [string](Get-SafePropertyValue -InputObject $plugin -Name 'Name')
            if ($pluginId -match '(?i)BingWebSearch|WebSearch' -or $pluginName -match '(?i)BingWebSearch|WebSearch') {
                $webSearchUsed = $true
            }
            $label = if (-not [string]::IsNullOrWhiteSpace($pluginId) -and -not [string]::IsNullOrWhiteSpace($pluginName) -and $pluginId -ne $pluginName) {
                "$pluginId ($pluginName)"
            }
            elseif (-not [string]::IsNullOrWhiteSpace($pluginId)) {
                $pluginId
            }
            else {
                $pluginName
            }
            if (-not [string]::IsNullOrWhiteSpace($label) -and -not $pluginNames.Contains($label)) {
                $pluginNames.Add($label)
            }
        }

        # Accessed resources, sensitivity labels, XPIA, and policy blocks
        $rawResources = Get-SafePropertyValue -InputObject $copilotData -Name 'AccessedResources'
        if ($null -eq $rawResources) {
            $rawResources = Get-SafePropertyValue -InputObject $auditData -Name 'AccessedResources'
        }
        $resources = [System.Collections.Generic.List[object]]::new()
        $sensitivityLabels = [System.Collections.Generic.List[string]]::new()
        $xpiaDetected = $false
        $policyBlocked = $false

        foreach ($res in @($rawResources)) {
            if ($null -eq $res) { continue }
            $resName = [string](Get-SafePropertyValue -InputObject $res -Name 'Name')
            $resUrl = [string](Get-SafePropertyValue -InputObject $res -Name 'SiteUrl')
            $resType = [string](Get-SafePropertyValue -InputObject $res -Name 'Type')
            $resAction = [string](Get-SafePropertyValue -InputObject $res -Name 'Action')
            $resStatus = [string](Get-SafePropertyValue -InputObject $res -Name 'Status')
            $rawLabelId = [string](Get-SafePropertyValue -InputObject $res -Name 'SensitivityLabelId')
            $resXpia = [bool](Get-SafePropertyValue -InputObject $res -Name 'XPIADetected')
            $resPolicy = Get-SafePropertyValue -InputObject $res -Name 'PolicyDetails'

            if ($resXpia) {
                $xpiaDetected = $true
            }
            $isBlocked = ($null -ne $resPolicy -and -not [string]::IsNullOrWhiteSpace([string]$resPolicy)) -or
                ($resStatus -match '(?i)^(Blocked|Failure|Denied)$')
            if ($isBlocked) {
                $policyBlocked = $true
            }

            $resolvedLabel = ''
            if (-not [string]::IsNullOrWhiteSpace($rawLabelId)) {
                $trimmedLabelId = $rawLabelId.Trim()
                if ($null -ne $SensitivityLabelMap -and $SensitivityLabelMap.ContainsKey($trimmedLabelId.ToLowerInvariant())) {
                    $resolvedLabel = [string]$SensitivityLabelMap[$trimmedLabelId.ToLowerInvariant()]
                }
                else {
                    $resolvedLabel = $trimmedLabelId
                }
                if (-not $sensitivityLabels.Contains($resolvedLabel)) {
                    $sensitivityLabels.Add($resolvedLabel)
                }
            }

            $resources.Add([pscustomobject][ordered]@{
                name             = $resName
                type             = $resType
                action           = $resAction
                siteUrl          = $resUrl
                sensitivityLabel = $resolvedLabel
                status           = $resStatus
                xpiaDetected     = $resXpia
                policyBlocked    = [bool]$isBlocked
            })
        }

        # Contexts from Purview
        $rawContexts = Get-SafePropertyValue -InputObject $copilotData -Name 'Contexts'
        if ($null -eq $rawContexts) {
            $rawContexts = Get-SafePropertyValue -InputObject $auditData -Name 'Contexts'
        }
        $contexts = [System.Collections.Generic.List[object]]::new()
        foreach ($ctx in @($rawContexts)) {
            if ($null -eq $ctx) { continue }
            $ctxId = [string](Get-SafePropertyValue -InputObject $ctx -Name 'Id')
            $ctxType = [string](Get-SafePropertyValue -InputObject $ctx -Name 'Type')
            if (-not [string]::IsNullOrWhiteSpace($ctxId) -or -not [string]::IsNullOrWhiteSpace($ctxType)) {
                $contexts.Add([pscustomobject][ordered]@{
                    displayName = $ctxType
                    type        = $ctxType
                    reference   = $ctxId
                })
            }
        }

        # Messages inside CopilotEventData
        $rawMessages = Get-SafePropertyValue -InputObject $copilotData -Name 'Messages'
        if ($null -eq $rawMessages) {
            $rawMessages = Get-SafePropertyValue -InputObject $auditData -Name 'Messages'
        }

        $promptMessages = [System.Collections.Generic.List[object]]::new()
        $responseMessageIds = [System.Collections.Generic.List[string]]::new()
        $recordJailbreak = $false

        foreach ($msg in @($rawMessages)) {
            if ($null -eq $msg) { continue }
            $msgId = [string](Get-SafePropertyValue -InputObject $msg -Name 'Id')
            $isPromptVal = Get-SafePropertyValue -InputObject $msg -Name 'isPrompt'
            $msgJailbreak = [bool](Get-SafePropertyValue -InputObject $msg -Name 'JailbreakDetected')
            if ($msgJailbreak) {
                $recordJailbreak = $true
            }

            $isPrompt = if ($null -eq $isPromptVal) { $true } else { [bool]$isPromptVal }
            if ($isPrompt) {
                $promptMessages.Add([pscustomobject]@{
                    MessageId         = $msgId
                    JailbreakDetected = $msgJailbreak
                })
            }
            elseif (-not [string]::IsNullOrWhiteSpace($msgId)) {
                $responseMessageIds.Add($msgId)
            }
        }

        # Direct prompt text if an AI audit workload explicitly emitted Prompt / PromptText
        $auditPromptText = [string](Get-SafePropertyValue -InputObject $copilotData -Name 'PromptText')
        if ([string]::IsNullOrWhiteSpace($auditPromptText)) {
            $auditPromptText = [string](Get-SafePropertyValue -InputObject $auditData -Name 'PromptText')
        }

        if ($promptMessages.Count -eq 0) {
            $promptMessages.Add([pscustomobject]@{
                MessageId         = ''
                JailbreakDetected = $recordJailbreak
            })
        }

        $timestampUtc = ConvertTo-UtcIsoString $createdRaw
        foreach ($pMsg in $promptMessages) {
            $parsedList.Add([pscustomobject]@{
                AuditRecordId        = $auditRecordId
                TimestampUtc         = $timestampUtc
                RecordType           = $recordType
                Operation            = $operation
                Workload             = if (-not [string]::IsNullOrWhiteSpace($service)) { $service } else { 'Copilot' }
                UserId               = $recordUserId
                UserPrincipalName    = $upn
                AppHost              = $appHost
                AppIdentity          = $appIdentity
                AgentId              = $agentId
                AgentName            = $agentName
                ThreadId             = $threadId
                PromptMessageId      = [string]$pMsg.MessageId
                ResponseMessageIds   = [string[]]$responseMessageIds.ToArray()
                HasResponseInAudit   = ($responseMessageIds.Count -gt 0)
                AuditPromptText      = $auditPromptText
                JailbreakDetected    = [bool]($pMsg.JailbreakDetected -or $recordJailbreak)
                XpiaDetected         = $xpiaDetected
                PolicyBlocked        = $policyBlocked
                DlpEvaluationDeferred = $dlpDeferred
                WebSearchUsed        = $webSearchUsed
                Plugins              = [string[]]$pluginNames.ToArray()
                SensitivityLabels    = [string[]]$sensitivityLabels.ToArray()
                AccessedResources    = [object[]]$resources.ToArray()
                Contexts             = [object[]]$contexts.ToArray()
                ClientIp             = $clientIp
                ClientRegion         = $clientRegion
            })
        }
    }

    return [object[]]$parsedList.ToArray()
}

# Attempts best-effort sensitivity label ID-to-name lookup via Microsoft Graph Information Protection.
function Get-SensitivityLabelLookup {
    param(
        [Parameter(Mandatory)][string]$GraphRoot,
        [Parameter(Mandatory)][string]$AllowedHost
    )

    $map = @{}
    try {
        $labels = @(Get-GraphCollection -Uri "$GraphRoot/beta/security/informationProtection/sensitivityLabels" -AllowedHost $AllowedHost)
        foreach ($lbl in $labels) {
            $lblId = [string](Get-SafePropertyValue -InputObject $lbl -Name 'id')
            $lblName = [string](Get-SafePropertyValue -InputObject $lbl -Name 'name')
            if ([string]::IsNullOrWhiteSpace($lblName)) {
                $lblName = [string](Get-SafePropertyValue -InputObject $lbl -Name 'displayName')
            }
            if (-not [string]::IsNullOrWhiteSpace($lblId) -and -not [string]::IsNullOrWhiteSpace($lblName)) {
                $map[$lblId.Trim().ToLowerInvariant()] = $lblName.Trim()
            }
        }
    }
    catch {
        Write-Debug "Optional sensitivity label lookup skipped: $($_.Exception.Message)"
    }
    return $map
}

# Correlates Purview AI audit entries with Graph AI Interaction History prompts and responses.
function Merge-PurviewAndInteractionPrompt {
    param(
        [AllowEmptyCollection()][object[]]$PurviewItems,
        [AllowEmptyCollection()][object[]]$InteractionEntries,
        [switch]$KeepResponses,
        [AllowNull()][hashtable]$UserDirectoryMap
    )

    $auditByPromptMessageId = @{}
    $auditByThreadKey = @{}
    $matchedAuditIndices = [System.Collections.Generic.HashSet[int]]::new()

    for ($i = 0; $i -lt $PurviewItems.Count; $i++) {
        $pItem = $PurviewItems[$i]
        if (-not [string]::IsNullOrWhiteSpace($pItem.PromptMessageId)) {
            $msgKey = $pItem.PromptMessageId.Trim()
            if (-not $auditByPromptMessageId.ContainsKey($msgKey)) {
                $auditByPromptMessageId[$msgKey] = $i
            }
        }
        if (-not [string]::IsNullOrWhiteSpace($pItem.ThreadId)) {
            $userPart = if (-not [string]::IsNullOrWhiteSpace($pItem.UserId)) {
                $pItem.UserId.Trim().ToLowerInvariant()
            }
            elseif (-not [string]::IsNullOrWhiteSpace($pItem.UserPrincipalName)) {
                $pItem.UserPrincipalName.Trim().ToLowerInvariant()
            }
            else {
                ''
            }
            $tKey = "$userPart|$($pItem.ThreadId.Trim())"
            if (-not $auditByThreadKey.ContainsKey($tKey)) {
                $auditByThreadKey[$tKey] = [System.Collections.Generic.List[int]]::new()
            }
            $auditByThreadKey[$tKey].Add($i)
        }
    }

    # Group Interaction History items per user into userPrompts and aiResponses paired by requestId
    $responsesByRequest = @{}
    $promptInteractions = [System.Collections.Generic.List[object]]::new()

    foreach ($entry in @($InteractionEntries)) {
        if ($null -eq $entry) { continue }
        $rawInteraction = $entry.Interaction
        $interactionType = [string](Get-SafePropertyValue -InputObject $rawInteraction -Name 'interactionType')
        $reqId = [string](Get-SafePropertyValue -InputObject $rawInteraction -Name 'requestId')
        $ownerKey = ([string]$entry.UserId).ToLowerInvariant()

        if ($interactionType -ieq 'aiResponse') {
            if (-not [string]::IsNullOrWhiteSpace($reqId)) {
                $pairKey = "$ownerKey|$($reqId.Trim())"
                if (-not $responsesByRequest.ContainsKey($pairKey)) {
                    $responsesByRequest[$pairKey] = [System.Collections.Generic.List[object]]::new()
                }
                $responsesByRequest[$pairKey].Add($rawInteraction)
            }
        }
        elseif ($interactionType -ieq 'userPrompt' -or [string]::IsNullOrWhiteSpace($interactionType)) {
            $promptInteractions.Add($entry)
        }
    }

    $unified = [System.Collections.Generic.List[object]]::new()

    foreach ($pEntry in $promptInteractions) {
        $raw = $pEntry.Interaction
        $msgId = [string](Get-SafePropertyValue -InputObject $raw -Name 'id')
        $sessionId = [string](Get-SafePropertyValue -InputObject $raw -Name 'sessionId')
        $reqId = [string](Get-SafePropertyValue -InputObject $raw -Name 'requestId')
        $appClass = [string](Get-SafePropertyValue -InputObject $raw -Name 'appClass')
        $createdIso = ConvertTo-UtcIsoString (Get-SafePropertyValue -InputObject $raw -Name 'createdDateTime')

        $userId = [string]$pEntry.UserId
        $upn = [string]$pEntry.UserPrincipalName
        $displayName = [string]$pEntry.UserDisplayName

        $fromObj = Get-SafePropertyValue -InputObject $raw -Name 'from'
        $fromUser = Get-SafePropertyValue -InputObject $fromObj -Name 'user'
        if ([string]::IsNullOrWhiteSpace($userId)) {
            $userId = [string](Get-SafePropertyValue -InputObject $fromUser -Name 'id')
        }
        if ([string]::IsNullOrWhiteSpace($displayName)) {
            $candidateName = [string](Get-SafePropertyValue -InputObject $fromUser -Name 'displayName')
            if ($candidateName -and $candidateName -notmatch '^8:orgid:') {
                $displayName = $candidateName
            }
        }

        if ($null -ne $UserDirectoryMap) {
            foreach ($lookupKey in @($userId, $upn)) {
                if (-not [string]::IsNullOrWhiteSpace($lookupKey) -and $UserDirectoryMap.ContainsKey($lookupKey.ToLowerInvariant())) {
                    $dirInfo = $UserDirectoryMap[$lookupKey.ToLowerInvariant()]
                    if ([string]::IsNullOrWhiteSpace($upn)) { $upn = [string]$dirInfo.UserPrincipalName }
                    if ([string]::IsNullOrWhiteSpace($displayName)) { $displayName = [string]$dirInfo.DisplayName }
                    if ([string]::IsNullOrWhiteSpace($userId)) { $userId = [string]$dirInfo.Id }
                }
            }
        }

        $bodyObj = Get-SafePropertyValue -InputObject $raw -Name 'body'
        $attachmentsObj = Get-SafePropertyValue -InputObject $raw -Name 'attachments'
        $promptText = ConvertFrom-InteractionBody -Body $bodyObj -Attachments $attachmentsObj

        # Match paired AI response(s)
        $ownerKey = ([string]$userId).ToLowerInvariant()
        $pairedResponses = [System.Collections.Generic.List[object]]::new()
        if (-not [string]::IsNullOrWhiteSpace($reqId) -and $responsesByRequest.ContainsKey("$ownerKey|$($reqId.Trim())")) {
            foreach ($respItem in $responsesByRequest["$ownerKey|$($reqId.Trim())"]) {
                $pairedResponses.Add($respItem)
            }
        }

        $responseText = ''
        $linksList = [System.Collections.Generic.List[object]]::new()
        foreach ($lnk in @(Get-SafePropertyValue -InputObject $raw -Name 'links')) {
            if ($null -eq $lnk) { continue }
            $linksList.Add([pscustomobject][ordered]@{
                displayName = [string](Get-SafePropertyValue -InputObject $lnk -Name 'displayName')
                type        = [string](Get-SafePropertyValue -InputObject $lnk -Name 'linkType')
                url         = [string](Get-SafePropertyValue -InputObject $lnk -Name 'linkUrl')
            })
        }
        foreach ($respObj in $pairedResponses) {
            if ($KeepResponses) {
                $rText = ConvertFrom-InteractionBody `
                    -Body (Get-SafePropertyValue -InputObject $respObj -Name 'body') `
                    -Attachments (Get-SafePropertyValue -InputObject $respObj -Name 'attachments')
                if (-not [string]::IsNullOrWhiteSpace($rText)) {
                    $responseText = if ([string]::IsNullOrWhiteSpace($responseText)) { $rText } else { "$responseText`n`n$rText" }
                }
            }
            foreach ($rLnk in @(Get-SafePropertyValue -InputObject $respObj -Name 'links')) {
                if ($null -eq $rLnk) { continue }
                $linksList.Add([pscustomobject][ordered]@{
                    displayName = [string](Get-SafePropertyValue -InputObject $rLnk -Name 'displayName')
                    type        = [string](Get-SafePropertyValue -InputObject $rLnk -Name 'linkType')
                    url         = [string](Get-SafePropertyValue -InputObject $rLnk -Name 'linkUrl')
                })
            }
        }

        # Contexts from Interaction History
        $ihContexts = [System.Collections.Generic.List[object]]::new()
        foreach ($ctx in @(Get-SafePropertyValue -InputObject $raw -Name 'contexts')) {
            if ($null -eq $ctx) { continue }
            $ihContexts.Add([pscustomobject][ordered]@{
                displayName = [string](Get-SafePropertyValue -InputObject $ctx -Name 'displayName')
                type        = [string](Get-SafePropertyValue -InputObject $ctx -Name 'contextType')
                reference   = [string](Get-SafePropertyValue -InputObject $ctx -Name 'contextReference')
            })
        }

        # Correlate with Purview audit item: exact MessageId match first, then ThreadId + closest timestamp within 5 minutes
        $matchedIndex = -1
        if (-not [string]::IsNullOrWhiteSpace($msgId) -and $auditByPromptMessageId.ContainsKey($msgId.Trim())) {
            $candidateIdx = [int]$auditByPromptMessageId[$msgId.Trim()]
            if (-not $matchedAuditIndices.Contains($candidateIdx)) {
                $matchedIndex = $candidateIdx
            }
        }
        if ($matchedIndex -lt 0 -and -not [string]::IsNullOrWhiteSpace($sessionId)) {
            foreach ($uCandidate in @($userId, $upn)) {
                if ([string]::IsNullOrWhiteSpace($uCandidate)) { continue }
                $threadLookupKey = "$($uCandidate.Trim().ToLowerInvariant())|$($sessionId.Trim())"
                if ($auditByThreadKey.ContainsKey($threadLookupKey)) {
                    [DateTimeOffset]$promptDto = [DateTimeOffset]::MinValue
                    $hasPromptTime = [DateTimeOffset]::TryParse($createdIso, [ref]$promptDto)
                    $bestDiff = [double]::MaxValue
                    foreach ($candIdx in $auditByThreadKey[$threadLookupKey]) {
                        if ($matchedAuditIndices.Contains($candIdx)) { continue }
                        $candAudit = $PurviewItems[$candIdx]
                        if (-not [string]::IsNullOrWhiteSpace($candAudit.PromptMessageId) -and
                            -not [string]::IsNullOrWhiteSpace($msgId) -and
                            $candAudit.PromptMessageId -ne $msgId) {
                            continue
                        }
                        [DateTimeOffset]$auditDto = [DateTimeOffset]::MinValue
                        if ($hasPromptTime -and [DateTimeOffset]::TryParse($candAudit.TimestampUtc, [ref]$auditDto)) {
                            $diffSec = [Math]::Abs(($auditDto - $promptDto).TotalSeconds)
                            if ($diffSec -le 300 -and $diffSec -lt $bestDiff) {
                                $bestDiff = $diffSec
                                $matchedIndex = $candIdx
                            }
                        }
                        elseif ($matchedIndex -lt 0) {
                            $matchedIndex = $candIdx
                        }
                    }
                }
                if ($matchedIndex -ge 0) { break }
            }
        }

        $matchedAudit = $null
        if ($matchedIndex -ge 0) {
            $matchedAuditIndices.Add($matchedIndex) | Out-Null
            $matchedAudit = $PurviewItems[$matchedIndex]
            if ([string]::IsNullOrWhiteSpace($upn)) { $upn = $matchedAudit.UserPrincipalName }
            if ([string]::IsNullOrWhiteSpace($userId)) { $userId = $matchedAudit.UserId }
        }

        $workload = if ($null -ne $matchedAudit -and -not [string]::IsNullOrWhiteSpace($matchedAudit.Workload)) {
            $matchedAudit.Workload
        }
        else {
            'Copilot'
        }
        $rawHost = if ($null -ne $matchedAudit) { $matchedAudit.AppHost } else { '' }
        $rawIdentity = if ($null -ne $matchedAudit) { $matchedAudit.AppIdentity } else { '' }
        $agentId = if ($null -ne $matchedAudit) { $matchedAudit.AgentId } else { '' }
        $agentName = if ($null -ne $matchedAudit) { $matchedAudit.AgentName } else { '' }

        $hostInfo = Resolve-FriendlyAiHost `
            -AppHost $rawHost `
            -AppIdentity $rawIdentity `
            -AppClass $appClass `
            -Workload $workload `
            -AgentName $agentName

        [object[]]$combinedContexts = @(
            if ($ihContexts.Count -gt 0) {
                $ihContexts.ToArray()
            }
            elseif ($null -ne $matchedAudit) {
                $matchedAudit.Contexts
            }
        )

        [object[]]$accessedRes = @(if ($null -ne $matchedAudit) { $matchedAudit.AccessedResources })
        [string[]]$sensLabels = @(if ($null -ne $matchedAudit) { $matchedAudit.SensitivityLabels })
        [string[]]$plugins = @(if ($null -ne $matchedAudit) { $matchedAudit.Plugins })
        $webSearch = if ($null -ne $matchedAudit) { [bool]$matchedAudit.WebSearchUsed } else { $false }
        $jailbreak = if ($null -ne $matchedAudit) { [bool]$matchedAudit.JailbreakDetected } else { $false }
        $xpia = if ($null -ne $matchedAudit) { [bool]$matchedAudit.XpiaDetected } else { $false }
        $blocked = if ($null -ne $matchedAudit) { [bool]$matchedAudit.PolicyBlocked } else { $false }
        $dlpDeferred = if ($null -ne $matchedAudit) { $matchedAudit.DlpEvaluationDeferred } else { $null }

        $riskFlags = [System.Collections.Generic.List[string]]::new()
        if ($jailbreak) { $riskFlags.Add('JailbreakDetected') }
        if ($xpia) { $riskFlags.Add('XPIADetected') }
        if ($blocked) { $riskFlags.Add('PolicyBlocked') }
        if ($sensLabels.Count -gt 0) { $riskFlags.Add('SensitiveResourceAccessed') }
        if ($webSearch) { $riskFlags.Add('PublicWebSearch') }

        $hasPromptText = -not [string]::IsNullOrWhiteSpace($promptText)
        $wordCount = if ($hasPromptText) {
            @($promptText -split '\s+' | Where-Object { $_ }).Count
        }
        else {
            0
        }

        $recordProps = [ordered]@{
            timestampUtc          = $createdIso
            userPrincipalName     = if (-not [string]::IsNullOrWhiteSpace($upn)) { $upn } else { $userId }
            userDisplayName       = $displayName
            userId                = $userId
            promptText            = $promptText
            promptTextAvailable   = $hasPromptText
            promptLength          = $promptText.Length
            promptWordCount       = $wordCount
            hasResponse           = ($pairedResponses.Count -gt 0) -or ($null -ne $matchedAudit -and $matchedAudit.HasResponseInAudit)
            workload              = $workload
            appHost               = $hostInfo.AppHost
            appHostFriendly       = $hostInfo.AppHostFriendly
            appIdentity           = $rawIdentity
            appClass              = $appClass
            agentId               = $agentId
            agentName             = $agentName
            recordType            = if ($null -ne $matchedAudit -and -not [string]::IsNullOrWhiteSpace($matchedAudit.RecordType)) { $matchedAudit.RecordType } else { 'CopilotInteraction' }
            operation             = if ($null -ne $matchedAudit -and -not [string]::IsNullOrWhiteSpace($matchedAudit.Operation)) { $matchedAudit.Operation } else { 'CopilotInteraction' }
            promptSource          = if ($null -ne $matchedAudit) { 'PurviewAndInteractionHistory' } else { 'InteractionHistoryOnly' }
            messageId             = $msgId
            requestId             = $reqId
            sessionId             = $sessionId
            purviewAuditRecordId  = if ($null -ne $matchedAudit) { $matchedAudit.AuditRecordId } else { '' }
            webSearchUsed         = $webSearch
            plugins               = $plugins
            sensitivityLabels     = $sensLabels
            accessedResources     = $accessedRes
            contexts              = $combinedContexts
            links                 = [object[]]$linksList.ToArray()
            jailbreakDetected     = $jailbreak
            xpiaDetected          = $xpia
            policyBlocked         = $blocked
            dlpEvaluationDeferred = $dlpDeferred
            riskFlags             = [string[]]$riskFlags.ToArray()
            clientIp              = if ($null -ne $matchedAudit) { $matchedAudit.ClientIp } else { '' }
            clientRegion          = if ($null -ne $matchedAudit) { $matchedAudit.ClientRegion } else { '' }
        }
        if ($KeepResponses) {
            $recordProps['responseText'] = $responseText
        }
        $unified.Add([pscustomobject]$recordProps)
    }

    # Include unmatched Purview AI audit items (e.g., ConnectedAIApp, 3rd-party AIApp, Copilot Studio, or delegated-only runs)
    for ($i = 0; $i -lt $PurviewItems.Count; $i++) {
        if ($matchedAuditIndices.Contains($i)) {
            continue
        }
        $pItem = $PurviewItems[$i]
        $upn = $pItem.UserPrincipalName
        $userId = $pItem.UserId
        $displayName = ''
        if ($null -ne $UserDirectoryMap) {
            foreach ($lookupKey in @($userId, $upn)) {
                if (-not [string]::IsNullOrWhiteSpace($lookupKey) -and $UserDirectoryMap.ContainsKey($lookupKey.ToLowerInvariant())) {
                    $dirInfo = $UserDirectoryMap[$lookupKey.ToLowerInvariant()]
                    if ([string]::IsNullOrWhiteSpace($upn)) { $upn = [string]$dirInfo.UserPrincipalName }
                    if ([string]::IsNullOrWhiteSpace($displayName)) { $displayName = [string]$dirInfo.DisplayName }
                    if ([string]::IsNullOrWhiteSpace($userId)) { $userId = [string]$dirInfo.Id }
                }
            }
        }

        $hostInfo = Resolve-FriendlyAiHost `
            -AppHost $pItem.AppHost `
            -AppIdentity $pItem.AppIdentity `
            -AppClass '' `
            -Workload $pItem.Workload `
            -AgentName $pItem.AgentName

        $riskFlags = [System.Collections.Generic.List[string]]::new()
        if ($pItem.JailbreakDetected) { $riskFlags.Add('JailbreakDetected') }
        if ($pItem.XpiaDetected) { $riskFlags.Add('XPIADetected') }
        if ($pItem.PolicyBlocked) { $riskFlags.Add('PolicyBlocked') }
        if ($pItem.SensitivityLabels.Count -gt 0) { $riskFlags.Add('SensitiveResourceAccessed') }
        if ($pItem.WebSearchUsed) { $riskFlags.Add('PublicWebSearch') }

        $promptText = [string]$pItem.AuditPromptText
        $hasText = -not [string]::IsNullOrWhiteSpace($promptText)
        $wordCount = if ($hasText) {
            @($promptText -split '\s+' | Where-Object { $_ }).Count
        }
        else {
            0
        }

        $auditProps = [ordered]@{
            timestampUtc          = $pItem.TimestampUtc
            userPrincipalName     = if (-not [string]::IsNullOrWhiteSpace($upn)) { $upn } else { $userId }
            userDisplayName       = $displayName
            userId                = $userId
            promptText            = $promptText
            promptTextAvailable   = $hasText
            promptLength          = $promptText.Length
            promptWordCount       = $wordCount
            hasResponse           = [bool]$pItem.HasResponseInAudit
            workload              = $pItem.Workload
            appHost               = $hostInfo.AppHost
            appHostFriendly       = $hostInfo.AppHostFriendly
            appIdentity           = $pItem.AppIdentity
            appClass              = ''
            agentId               = $pItem.AgentId
            agentName             = $pItem.AgentName
            recordType            = if (-not [string]::IsNullOrWhiteSpace($pItem.RecordType)) { $pItem.RecordType } else { $pItem.Operation }
            operation             = $pItem.Operation
            promptSource          = 'PurviewAuditOnly'
            messageId             = $pItem.PromptMessageId
            requestId             = ''
            sessionId             = $pItem.ThreadId
            purviewAuditRecordId  = $pItem.AuditRecordId
            webSearchUsed         = [bool]$pItem.WebSearchUsed
            plugins               = [string[]]$pItem.Plugins
            sensitivityLabels     = [string[]]$pItem.SensitivityLabels
            accessedResources     = [object[]]$pItem.AccessedResources
            contexts              = [object[]]$pItem.Contexts
            links                 = [object[]]@()
            jailbreakDetected     = [bool]$pItem.JailbreakDetected
            xpiaDetected          = [bool]$pItem.XpiaDetected
            policyBlocked         = [bool]$pItem.PolicyBlocked
            dlpEvaluationDeferred = $pItem.DlpEvaluationDeferred
            riskFlags             = [string[]]$riskFlags.ToArray()
            clientIp              = $pItem.ClientIp
            clientRegion          = $pItem.ClientRegion
        }
        if ($KeepResponses) {
            $auditProps['responseText'] = ''
        }
        $unified.Add([pscustomobject]$auditProps)
    }

    $sorted = @(
        $unified | Sort-Object `
            @{ Expression = { $_.timestampUtc }; Descending = $true }, `
            userPrincipalName, `
            messageId
    )
    return [object[]]$sorted
}

# Builds structured summary aggregations for both the JSON file and the HTML report.
function Get-AiPromptSummaryObject {
    param([AllowEmptyCollection()][object[]]$Prompts)

    $total = $Prompts.Count
    $withText = @($Prompts | Where-Object { $_.promptTextAvailable }).Count
    $metadataOnly = $total - $withText
    $sensitiveCount = @($Prompts | Where-Object { @($_.sensitivityLabels).Count -gt 0 }).Count
    $webSearchCount = @($Prompts | Where-Object { $_.webSearchUsed }).Count
    $riskFlaggedCount = @($Prompts | Where-Object { $_.jailbreakDetected -or $_.xpiaDetected -or $_.policyBlocked }).Count

    $userGroups = @{}
    $hostCounts = @{}
    $workloadCounts = @{}

    foreach ($p in $Prompts) {
        $uKey = if (-not [string]::IsNullOrWhiteSpace($p.userPrincipalName)) { $p.userPrincipalName } else { '(Unknown user)' }
        if (-not $userGroups.ContainsKey($uKey)) {
            $userGroups[$uKey] = [pscustomobject]@{
                UserPrincipalName    = $uKey
                DisplayName          = [string]$p.userDisplayName
                PromptCount          = 0
                PromptsWithTextCount = 0
                AppsSet              = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                SensitiveAccessCount = 0
                WebSearchCount       = 0
                RiskFlagCount        = 0
                LastInteractionUtc   = ''
            }
        }
        $uStat = $userGroups[$uKey]
        $uStat.PromptCount++
        if ($p.promptTextAvailable) { $uStat.PromptsWithTextCount++ }
        if ([string]::IsNullOrWhiteSpace($uStat.DisplayName) -and -not [string]::IsNullOrWhiteSpace($p.userDisplayName)) {
            $uStat.DisplayName = [string]$p.userDisplayName
        }
        if (-not [string]::IsNullOrWhiteSpace($p.appHostFriendly)) {
            $uStat.AppsSet.Add([string]$p.appHostFriendly) | Out-Null
        }
        if (@($p.sensitivityLabels).Count -gt 0) { $uStat.SensitiveAccessCount++ }
        if ($p.webSearchUsed) { $uStat.WebSearchCount++ }
        if ($p.jailbreakDetected -or $p.xpiaDetected -or $p.policyBlocked) { $uStat.RiskFlagCount++ }
        if ([string]::IsNullOrWhiteSpace($uStat.LastInteractionUtc) -or ([string]::Compare($p.timestampUtc, $uStat.LastInteractionUtc, [System.StringComparison]::Ordinal) -gt 0)) {
            $uStat.LastInteractionUtc = [string]$p.timestampUtc
        }

        $hKey = if (-not [string]::IsNullOrWhiteSpace($p.appHostFriendly)) { [string]$p.appHostFriendly } else { 'Unknown' }
        if ($hostCounts.ContainsKey($hKey)) {
            $hostCounts[$hKey] = [int]$hostCounts[$hKey] + 1
        }
        else {
            $hostCounts[$hKey] = 1
        }

        $wKey = if (-not [string]::IsNullOrWhiteSpace($p.workload)) { [string]$p.workload } else { 'Copilot' }
        if ($workloadCounts.ContainsKey($wKey)) {
            $workloadCounts[$wKey] = [int]$workloadCounts[$wKey] + 1
        }
        else {
            $workloadCounts[$wKey] = 1
        }
    }

    $byUser = @(
        $userGroups.Values |
            Sort-Object -Property @{ Expression = { -$_.PromptCount } }, UserPrincipalName |
            ForEach-Object {
                [pscustomobject][ordered]@{
                    userPrincipalName    = $_.UserPrincipalName
                    displayName          = $_.DisplayName
                    promptCount          = $_.PromptCount
                    promptsWithTextCount = $_.PromptsWithTextCount
                    appsUsed             = [string[]]@($_.AppsSet | Sort-Object)
                    sensitiveAccessCount = $_.SensitiveAccessCount
                    webSearchCount       = $_.WebSearchCount
                    riskFlagCount        = $_.RiskFlagCount
                    lastInteractionUtc   = $_.LastInteractionUtc
                }
            }
    )

    $byAppHost = @(
        $hostCounts.GetEnumerator() |
            Sort-Object -Property @{ Expression = { -$_.Value } }, Name |
            ForEach-Object {
                [pscustomobject][ordered]@{
                    appHost     = [string]$_.Key
                    promptCount = [int]$_.Value
                }
            }
    )

    $byWorkload = @(
        $workloadCounts.GetEnumerator() |
            Sort-Object -Property @{ Expression = { -$_.Value } }, Name |
            ForEach-Object {
                [pscustomobject][ordered]@{
                    workload    = [string]$_.Key
                    promptCount = [int]$_.Value
                }
            }
    )

    return [pscustomobject][ordered]@{
        totalInteractions             = $total
        promptsWithTextCount          = $withText
        metadataOnlyCount             = $metadataOnly
        uniqueUsers                   = $byUser.Count
        uniqueApps                    = $byAppHost.Count
        sensitiveResourceInteractions = $sensitiveCount
        webSearchInteractions         = $webSearchCount
        riskFlaggedInteractions       = $riskFlaggedCount
        byWorkload                    = [object[]]$byWorkload
        byAppHost                     = [object[]]$byAppHost
        byUser                        = [object[]]$byUser
    }
}

# Generates a self-contained offline interactive HTML summary report.
function ConvertTo-AiPromptReportHtml {
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Prompts,
        [Parameter(Mandatory)][object]$Summary,
        [Parameter(Mandatory)][object]$Metadata,
        [Parameter(Mandatory)][string]$JsonLeafName
    )

    $encode = { param($value) [System.Net.WebUtility]::HtmlEncode([string]$value) }

    $userOptions = foreach ($u in @($Summary.byUser | Sort-Object userPrincipalName)) {
        $safeUpn = & $encode $u.userPrincipalName
        "<option value=`"$safeUpn`">$safeUpn ($($u.promptCount))</option>"
    }

    $appOptions = foreach ($a in @($Summary.byAppHost)) {
        $safeApp = & $encode $a.appHost
        "<option value=`"$safeApp`">$safeApp ($($a.promptCount))</option>"
    }

    $userSummaryRows = if (@($Summary.byUser).Count -gt 0) {
        foreach ($u in @($Summary.byUser)) {
            $uLabel = if (-not [string]::IsNullOrWhiteSpace($u.displayName)) {
                "<strong>$(& $encode $u.displayName)</strong><br><span class=`"muted`">$(& $encode $u.userPrincipalName)</span>"
            }
            else {
                "<strong>$(& $encode $u.userPrincipalName)</strong>"
            }
            $riskCell = if ($u.riskFlagCount -gt 0) {
                "<span class=`"badge badge-danger`">$($u.riskFlagCount)</span>"
            }
            else {
                "<span class=`"muted`">0</span>"
            }
            $sensCell = if ($u.sensitiveAccessCount -gt 0) {
                "<span class=`"badge badge-warn`">$($u.sensitiveAccessCount)</span>"
            }
            else {
                "<span class=`"muted`">0</span>"
            }
            "<tr><td>$uLabel</td><td class=`"num`">$($u.promptCount)</td><td class=`"num`">$($u.promptsWithTextCount)</td><td>$(& $encode ($u.appsUsed -join ', '))</td><td class=`"num`">$sensCell</td><td class=`"num`">$($u.webSearchCount)</td><td class=`"num`">$riskCell</td><td>$(& $encode $u.lastInteractionUtc)</td></tr>"
        }
    }
    else {
        @('<tr><td colspan="8" class="muted">No AI user interactions were returned for the selected window.</td></tr>')
    }

    $appSummaryRows = if (@($Summary.byAppHost).Count -gt 0) {
        foreach ($a in @($Summary.byAppHost)) {
            $pct = if ($Summary.totalInteractions -gt 0) {
                '{0:N1}%' -f (($a.promptCount / $Summary.totalInteractions) * 100)
            }
            else {
                '0.0%'
            }
            "<tr><td><strong>$(& $encode $a.appHost)</strong></td><td class=`"num`">$($a.promptCount)</td><td class=`"num`">$pct</td></tr>"
        }
    }
    else {
        @('<tr><td colspan="3" class="muted">No AI application hosts recorded.</td></tr>')
    }

    $promptTableRows = if ($Prompts.Count -gt 0) {
        foreach ($p in $Prompts) {
            $hasText = [bool]$p.promptTextAvailable
            $isRisk = [bool]($p.jailbreakDetected -or $p.xpiaDetected -or $p.policyBlocked)
            $isSensitive = (@($p.sensitivityLabels).Count -gt 0)
            $isResource = (@($p.accessedResources).Count -gt 0) -or $isSensitive
            $isWeb = [bool]$p.webSearchUsed
            $isAgent = (-not [string]::IsNullOrWhiteSpace($p.agentId)) -or (-not [string]::IsNullOrWhiteSpace($p.agentName)) -or ($p.appIdentity -match '(?i)^Copilot\.Studio\.')
            $isThirdParty = ($p.workload -in @('ConnectedAIApp', 'AIApp')) -or ($p.recordType -in @('ConnectedAIAppInteraction', 'AIAppInteraction'))

            $workloadCategory = if ($isThirdParty) {
                'third-party'
            }
            elseif ($isAgent) {
                'agent'
            }
            else {
                'm365-copilot'
            }

            $userCell = if (-not [string]::IsNullOrWhiteSpace($p.userDisplayName)) {
                "<strong>$(& $encode $p.userDisplayName)</strong><br><span class=`"muted`">$(& $encode $p.userPrincipalName)</span>"
            }
            else {
                "<strong>$(& $encode $p.userPrincipalName)</strong>"
            }

            $workloadBadge = switch ($workloadCategory) {
                'third-party'  { '<span class="badge badge-warn">Connected / 3rd-Party AI</span>' }
                'agent'        { '<span class="badge badge-ai">Copilot Agent</span>' }
                default        { '<span class="badge badge-success">M365 Copilot</span>' }
            }
            $hostCell = "<div><strong>$(& $encode $p.appHostFriendly)</strong></div><div style=`"margin-top:4px`">$workloadBadge</div>"

            # Prompt text cell (collapsible if long, plus optional AI response)
            $promptHtml = if ($hasText) {
                $rawPrompt = [string]$p.promptText
                $safePrompt = (& $encode $rawPrompt) -replace "`r?`n", '<br>'
                if ($rawPrompt.Length -gt 240) {
                    $previewText = $rawPrompt.Substring(0, 240).TrimEnd() + '...'
                    $safePreview = & $encode $previewText
                    "<details><summary class=`"prompt-summary`">$safePreview</summary><div class=`"prompt-full`">$safePrompt</div></details>"
                }
                else {
                    "<div class=`"prompt-text`">$safePrompt</div>"
                }
            }
            else {
                '<span class="muted"><em>[Prompt text not in Purview audit record &mdash; requires AiEnterpriseInteraction.Read.All app-only access or Purview DSPM for AI]</em></span>'
            }

            $respProp = Get-SafePropertyValue -InputObject $p -Name 'responseText'
            if (-not [string]::IsNullOrWhiteSpace([string]$respProp)) {
                $safeResp = (& $encode ([string]$respProp)) -replace "`r?`n", '<br>'
                $promptHtml += "<details class=`"response-details`"><summary class=`"muted`">View AI response</summary><div class=`"prompt-full`">$safeResp</div></details>"
            }

            # Accessed resources & context cell
            $resParts = [System.Collections.Generic.List[string]]::new()
            foreach ($res in @($p.accessedResources | Select-Object -First 5)) {
                $rName = if (-not [string]::IsNullOrWhiteSpace($res.name)) { $res.name } elseif (-not [string]::IsNullOrWhiteSpace($res.siteUrl)) { $res.siteUrl } else { $res.type }
                if (-not [string]::IsNullOrWhiteSpace($rName)) {
                    $suffix = if (-not [string]::IsNullOrWhiteSpace($res.action)) { " ($($res.action))" } else { '' }
                    $resParts.Add("<code>$(& $encode "$rName$suffix")</code>")
                }
            }
            if (@($p.accessedResources).Count -gt 5) {
                $extraCount = @($p.accessedResources).Count - 5
                $resParts.Add("<span class=`"muted`">+$extraCount more</span>")
            }
            if ($resParts.Count -eq 0) {
                foreach ($ctx in @($p.contexts | Select-Object -First 3)) {
                    $cLabel = if (-not [string]::IsNullOrWhiteSpace($ctx.displayName)) { $ctx.displayName } else { $ctx.reference }
                    if (-not [string]::IsNullOrWhiteSpace($cLabel)) {
                        $resParts.Add("<span class=`"muted`">Context: $(& $encode $cLabel)</span>")
                    }
                }
            }
            $resourcesCell = if ($resParts.Count -gt 0) { $resParts -join '<br>' } else { '<span class="muted">None recorded</span>' }

            # Governance & risk badges cell
            $govBadges = [System.Collections.Generic.List[string]]::new()
            if ($p.jailbreakDetected) {
                $govBadges.Add('<span class="badge badge-danger">Jailbreak detected</span>')
            }
            if ($p.xpiaDetected) {
                $govBadges.Add('<span class="badge badge-danger">XPIA detected</span>')
            }
            if ($p.policyBlocked) {
                $govBadges.Add('<span class="badge badge-danger">Policy restricted</span>')
            }
            foreach ($lbl in @($p.sensitivityLabels)) {
                $govBadges.Add("<span class=`"badge badge-warn`">Label: $(& $encode $lbl)</span>")
            }
            if ($isWeb) {
                $govBadges.Add('<span class="badge badge-ai">Web search</span>')
            }
            if ($govBadges.Count -eq 0) {
                $govBadges.Add('<span class="badge badge-muted">Standard</span>')
            }
            $govCell = $govBadges -join ' '

            $sourceLabel = switch ($p.promptSource) {
                'PurviewAndInteractionHistory' { '<span class="badge badge-success">Purview + Graph</span>' }
                'InteractionHistoryOnly'       { '<span class="badge badge-ai">Graph History</span>' }
                default                        { '<span class="badge badge-muted">Purview Audit</span>' }
            }

            $safeAttrUpn = & $encode $p.userPrincipalName
            $safeAttrApp = & $encode $p.appHostFriendly
            $safeSortTime = & $encode $p.timestampUtc

            "<tr data-upn=`"$safeAttrUpn`" data-app=`"$safeAttrApp`" data-wcat=`"$workloadCategory`" data-hastext=`"$($hasText.ToString().ToLowerInvariant())`" data-risk=`"$($isRisk.ToString().ToLowerInvariant())`" data-resource=`"$($isResource.ToString().ToLowerInvariant())`" data-web=`"$($isWeb.ToString().ToLowerInvariant())`"><td class=`"num`" data-sortval=`"$safeSortTime`">$(& $encode $p.timestampUtc)</td><td>$userCell</td><td>$hostCell</td><td class=`"col-prompt`">$promptHtml</td><td class=`"col-resources`">$resourcesCell</td><td>$govCell</td><td>$sourceLabel</td></tr>"
        }
    }
    else {
        @('<tr><td colspan="7" class="muted">No AI prompt interactions were found for the selected time range and filters.</td></tr>')
    }

    $warningItems = if (@($Metadata.warnings).Count -gt 0) {
        foreach ($w in @($Metadata.warnings)) {
            "<li>$(& $encode $w)</li>"
        }
    }
    else {
        @('<li>No operational warnings recorded during collection.</li>')
    }

    return @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Microsoft 365 &amp; Purview AI Prompt Report</title>
<script>
  (function () {
    const prefersDark = window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches;
    document.documentElement.setAttribute("data-theme", prefersDark ? "dark" : "light");
  })();
</script>
<style>
:root {
  color-scheme: light;
  --cp-bg: #f7f4ef;
  --cp-surface: #ffffff;
  --cp-surface-soft: #f5f5f5;
  --cp-border: #dedede;
  --cp-border-strong: #919191;
  --cp-text: #242424;
  --cp-text-muted: #5c5c5c;
  --cp-accent: #b11f4b;
  --cp-accent-hover: #9a1a41;
  --cp-accent-soft: rgba(177, 31, 75, 0.10);
  --cp-accent-fg: #ffffff;
  --cp-success-bg: rgba(22, 163, 74, 0.12);
  --cp-success-fg: #166534;
  --cp-danger-bg: rgba(220, 38, 38, 0.12);
  --cp-danger-fg: #991b1b;
  --cp-warn-bg: rgba(245, 158, 11, 0.16);
  --cp-warn-fg: #92400e;
  --cp-warning: #f59e0b;
}
html[data-theme="dark"] {
  color-scheme: dark;
  --cp-bg: #3d3b3a;
  --cp-surface: #292929;
  --cp-surface-soft: #2e2e2e;
  --cp-border: #474747;
  --cp-border-strong: #5f5f5f;
  --cp-text: #dedede;
  --cp-text-muted: #b0b0b0;
  --cp-accent: #fd8ea1;
  --cp-accent-hover: #fb7b91;
  --cp-accent-soft: rgba(253, 142, 161, 0.16);
  --cp-accent-fg: #1a1a1a;
  --cp-success-bg: rgba(74, 222, 128, 0.16);
  --cp-success-fg: #86efac;
  --cp-danger-bg: rgba(248, 113, 113, 0.18);
  --cp-danger-fg: #fca5a5;
  --cp-warn-bg: rgba(251, 191, 36, 0.18);
  --cp-warn-fg: #fde68a;
  --cp-warning: #fbbf24;
}
* { box-sizing: border-box; }
body { margin: 0; padding: 32px; background: var(--cp-bg); color: var(--cp-text); font-family: "Segoe UI", Aptos, Calibri, -apple-system, BlinkMacSystemFont, sans-serif; line-height: 1.5; overflow-wrap: anywhere; }
main { max-width: 1800px; margin: auto; }
h1 { margin: 0 0 8px 0; }
h2 { margin-top: 0; }
p { margin: 6px 0; }
.muted { color: var(--cp-text-muted); }
.cards { display: flex; flex-wrap: wrap; gap: 16px; margin: 24px 0; }
.card, section { background: var(--cp-surface); border: 1px solid var(--cp-border); border-radius: 16px; padding: 24px; }
.card { flex: 1; min-width: 185px; }
.number { display: block; font-size: 2rem; font-weight: 600; color: var(--cp-accent); }
section { margin-bottom: 24px; }
.grid-two { display: grid; grid-template-columns: 2fr 1fr; gap: 24px; margin-bottom: 24px; }
.grid-two > section { margin-bottom: 0; }
.scroll { overflow-x: auto; }
table { width: 100%; border-collapse: collapse; font-size: .875rem; }
th, td { padding: 12px; border-bottom: 1px solid var(--cp-border); text-align: left; vertical-align: top; overflow-wrap: break-word; }
th { background: var(--cp-surface-soft); white-space: nowrap; }
td.num { white-space: nowrap; font-variant-numeric: tabular-nums; }
td.col-prompt { min-width: 340px; max-width: 640px; }
td.col-resources { min-width: 210px; max-width: 360px; }
th[data-sort] { cursor: pointer; user-select: none; }
th[data-sort]:hover { background: var(--cp-accent-soft); }
tbody tr:hover { background: var(--cp-accent-soft); }
#prompts-table { min-width: 1280px; }
.badge { display: inline-block; padding: 2px 10px; border-radius: 999px; font-size: .78rem; font-weight: 600; white-space: nowrap; margin: 2px 2px 2px 0; }
.badge-ai { background: var(--cp-accent-soft); color: var(--cp-accent); }
.badge-success { background: var(--cp-success-bg); color: var(--cp-success-fg); }
.badge-danger { background: var(--cp-danger-bg); color: var(--cp-danger-fg); }
.badge-warn { background: var(--cp-warn-bg); color: var(--cp-warn-fg); }
.badge-muted { background: var(--cp-surface-soft); color: var(--cp-text-muted); }
code { font-family: Consolas, "Courier New", Courier, monospace; font-size: .84em; }
.prompt-text, .prompt-full { white-space: pre-wrap; word-break: break-word; }
.prompt-summary { cursor: pointer; font-weight: 500; }
.prompt-full { margin-top: 8px; padding: 10px 12px; background: var(--cp-surface-soft); border-radius: 8px; border: 1px solid var(--cp-border); }
.response-details { margin-top: 8px; }
input, select, button { max-width: 100%; min-width: 0; padding: 10px 12px; border: 1px solid var(--cp-border-strong); border-radius: .625rem; background: var(--cp-surface); color: var(--cp-text); font: inherit; }
button { background: var(--cp-accent); color: var(--cp-accent-fg); cursor: pointer; font-weight: 500; }
button:hover { background: var(--cp-accent-hover); }
button.secondary { background: var(--cp-surface-soft); color: var(--cp-text); }
button.secondary:hover { background: var(--cp-accent-soft); }
header { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: flex-start; gap: 16px; }
input:focus-visible, select:focus-visible, button:focus-visible, th[data-sort]:focus-visible { outline: 2px solid var(--cp-accent); outline-offset: 2px; }
.filters { display: flex; flex-wrap: wrap; align-items: center; gap: 12px; margin: 16px 0; }
.notice { border-left: 4px solid var(--cp-warning); }
li { margin-bottom: 6px; }
@media (max-width: 1024px) { .grid-two { grid-template-columns: 1fr; } }
@media (max-width: 600px) { body { padding: 16px; } section { padding: 16px; } }
@media print { .filters, button, #theme-toggle { display: none; } body { padding: 0; } .scroll { overflow: visible; } #prompts-table { min-width: 0; } th, td { padding: 4px; font-size: 8pt; } }
</style>
</head>
<body><main>
<header>
  <div>
    <h1>Microsoft 365 &amp; Purview AI Prompt Report</h1>
    <p class="muted">Tenant: $(& $encode $Metadata.tenantId) ($(& $encode $Metadata.environment)) | Auth: $(& $encode $Metadata.authenticationMode) ($(& $encode $Metadata.authenticatedAs)) | Window: $(& $encode $Metadata.filterStartDateTimeUtc) to $(& $encode $Metadata.filterEndDateTimeUtc)</p>
    <p class="muted">Purview Audit Status: $(& $encode $Metadata.purviewAuditStatus) | Prompt Content Coverage: $(& $encode $Metadata.promptContentAccess) | JSON Data File: <code>$(& $encode $JsonLeafName)</code></p>
  </div>
  <button type="button" id="theme-toggle" class="secondary">Toggle light / dark</button>
</header>

<div class="cards">
  <div class="card"><span class="number">$($Summary.totalInteractions)</span>AI Prompt Interactions</div>
  <div class="card"><span class="number">$($Summary.promptsWithTextCount)</span>Verbatim Prompts Captured</div>
  <div class="card"><span class="number">$($Summary.uniqueUsers)</span>Active AI Users</div>
  <div class="card"><span class="number">$($Summary.uniqueApps)</span>AI Apps &amp; Hosts</div>
  <div class="card"><span class="number">$($Summary.sensitiveResourceInteractions)</span>Labeled Resource Accesses</div>
  <div class="card"><span class="number">$($Summary.webSearchInteractions)</span>Web-Grounded Prompts</div>
  <div class="card"><span class="number">$($Summary.riskFlaggedInteractions)</span>Security / Policy Flags</div>
</div>

<section class="notice">
  <h2>How to interpret this report</h2>
  <p>Compliance &amp; activity metadata (users, AI host applications, accessed SharePoint/OneDrive files, sensitivity labels, web search plugins, and jailbreak/XPIA flags) are sourced from <strong>Microsoft Purview Unified Audit Logs</strong> via Microsoft Graph (<code>/beta/security/auditLog/queries</code>).</p>
  <p>Verbatim prompt text is correlated from the <strong>Microsoft Graph AI Interaction History API</strong> (<code>/v1.0/copilot/users/{id}/interactionHistory/getAllEnterpriseInteractions</code>), which requires the <code>AiEnterpriseInteraction.Read.All</code> application permission for tenant-wide export. Interactions with third-party AI apps audited via Purview browser/endpoint DLP or runs without app-only <code>AiEnterpriseInteraction.Read.All</code> display full Purview governance metadata with prompt text marked unavailable.</p>
</section>

<div class="grid-two">
  <section>
    <h2>AI prompt activity by user</h2>
    <div class="scroll">
      <table>
        <thead><tr><th>User</th><th>Prompts</th><th>Verbatim</th><th>AI apps / hosts used</th><th>Labeled access</th><th>Web search</th><th>Risk flags</th><th>Last interaction (UTC)</th></tr></thead>
        <tbody>$($userSummaryRows -join "`n")</tbody>
      </table>
    </div>
  </section>
  <section>
    <h2>AI prompt activity by app / host</h2>
    <div class="scroll">
      <table>
        <thead><tr><th>AI application / host</th><th>Prompts</th><th>Share</th></tr></thead>
        <tbody>$($appSummaryRows -join "`n")</tbody>
      </table>
    </div>
  </section>
</div>

<section>
  <h2>User AI prompts &amp; Purview compliance details</h2>
  <div class="filters">
    <label for="search">Search</label>
    <input id="search" type="search" placeholder="Prompt text, user, file, label...">
    <label for="workload-filter">Category</label>
    <select id="workload-filter">
      <option value="">All AI categories</option>
      <option value="m365-copilot">Microsoft 365 Copilot</option>
      <option value="agent">Copilot Studio / Agents</option>
      <option value="third-party">Connected &amp; 3rd-Party AI</option>
    </select>
    <label for="app-filter">App / host</label>
    <select id="app-filter"><option value="">All apps / hosts</option>$($appOptions -join '')</select>
    <label for="user-filter">User</label>
    <select id="user-filter"><option value="">All users</option>$($userOptions -join '')</select>
    <label for="gov-filter">Governance filter</label>
    <select id="gov-filter">
      <option value="">All interactions</option>
      <option value="with-text">With verbatim prompt text</option>
      <option value="risk">Security / policy flagged (Jailbreak / XPIA / Blocked)</option>
      <option value="resource">Accessed enterprise / labeled resources</option>
      <option value="web">Used public web search</option>
    </select>
    <button type="button" id="csv">Export visible to CSV</button>
    <button type="button" id="json" class="secondary">Export visible to JSON</button>
    <button type="button" id="print" class="secondary">Print / save PDF</button>
    <span id="row-count" class="muted" role="status" aria-live="polite"></span>
  </div>
  <div class="scroll">
    <table id="prompts-table">
      <thead>
        <tr>
          <th data-sort="0" tabindex="0">Timestamp (UTC)</th>
          <th data-sort="1" tabindex="0">User</th>
          <th data-sort="2" tabindex="0">AI app / host</th>
          <th data-sort="3" tabindex="0">Prompt</th>
          <th data-sort="4" tabindex="0">Accessed resources</th>
          <th data-sort="5" tabindex="0">Purview governance</th>
          <th data-sort="6" tabindex="0">Source</th>
        </tr>
      </thead>
      <tbody>$($promptTableRows -join "`n")</tbody>
    </table>
  </div>
</section>

<section class="notice">
  <h2>Warnings &amp; operational notes</h2>
  <ul>$($warningItems -join "`n")</ul>
</section>

<footer class="muted">CIAOPS | Microsoft 365 &amp; Purview AI Prompt Report v$(& $encode $Metadata.reportVersion) | Offline self-contained report</footer>
</main>
<script>
const tbody = document.querySelector("#prompts-table tbody");
const rows = [...tbody.querySelectorAll("tr")].filter(r => r.cells.length === 7);
const searchInput = document.getElementById("search");
const workloadFilter = document.getElementById("workload-filter");
const appFilter = document.getElementById("app-filter");
const userFilter = document.getElementById("user-filter");
const govFilter = document.getElementById("gov-filter");
let sortCol = -1;
let sortAsc = true;

function matchesGovernance(row, mode) {
  if (!mode) return true;
  if (mode === "with-text") return row.dataset.hastext === "true";
  if (mode === "risk") return row.dataset.risk === "true";
  if (mode === "resource") return row.dataset.resource === "true";
  if (mode === "web") return row.dataset.web === "true";
  return true;
}

function filterPrompts() {
  if (rows.length === 0) {
    document.getElementById("row-count").textContent = "0 prompt rows";
    return;
  }
  const q = searchInput.value.toLowerCase().trim();
  const wVal = workloadFilter.value;
  const aVal = appFilter.value;
  const uVal = userFilter.value;
  const gVal = govFilter.value;
  let visible = 0;

  for (const row of rows) {
    const ok =
      (!q || row.textContent.toLowerCase().includes(q)) &&
      (!wVal || row.dataset.wcat === wVal) &&
      (!aVal || row.dataset.app === aVal) &&
      (!uVal || row.dataset.upn === uVal) &&
      matchesGovernance(row, gVal);
    row.hidden = !ok;
    if (ok) visible++;
  }
  document.getElementById("row-count").textContent = visible + " of " + rows.length + " prompt rows shown";
}

function sortPrompts(col) {
  sortAsc = sortCol === col ? !sortAsc : true;
  sortCol = col;
  rows.sort((a, b) => {
    const left = (a.cells[col].dataset.sortval || a.cells[col].textContent).trim();
    const right = (b.cells[col].dataset.sortval || b.cells[col].textContent).trim();
    return sortAsc
      ? left.localeCompare(right, undefined, {numeric: true, sensitivity: "base"})
      : right.localeCompare(left, undefined, {numeric: true, sensitivity: "base"});
  });
  for (const row of rows) tbody.appendChild(row);
  for (const th of document.querySelectorAll("#prompts-table th[data-sort]")) {
    const active = Number(th.dataset.sort) === col;
    th.setAttribute("aria-sort", active ? (sortAsc ? "ascending" : "descending") : "none");
  }
}

for (const th of document.querySelectorAll("#prompts-table th[data-sort]")) {
  const idx = Number(th.dataset.sort);
  th.addEventListener("click", () => sortPrompts(idx));
  th.addEventListener("keydown", e => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      sortPrompts(idx);
    }
  });
}

document.getElementById("theme-toggle").addEventListener("click", () => {
  const next = document.documentElement.getAttribute("data-theme") === "dark" ? "light" : "dark";
  document.documentElement.setAttribute("data-theme", next);
});

searchInput.addEventListener("input", filterPrompts);
workloadFilter.addEventListener("change", filterPrompts);
appFilter.addEventListener("change", filterPrompts);
userFilter.addEventListener("change", filterPrompts);
govFilter.addEventListener("change", filterPrompts);
document.getElementById("print").addEventListener("click", () => window.print());

document.getElementById("csv").addEventListener("click", () => {
  const tableRows = [document.querySelector("#prompts-table thead tr"), ...rows.filter(r => !r.hidden)];
  const escapeCsv = val => {
    let text = val.trim().replace(/\s+/g, " ");
    if (/^[=+\-@]/.test(text)) text = "'" + text;
    return '"' + text.replace(/"/g, '""') + '"';
  };
  const csv = tableRows.map(r => [...r.cells].map(c => escapeCsv(c.textContent)).join(",")).join("\r\n");
  const link = document.createElement("a");
  const blob = new Blob(["\ufeff" + csv], {type: "text/csv;charset=utf-8"});
  link.href = URL.createObjectURL(blob);
  link.download = "ai-prompts-filtered.csv";
  link.click();
  URL.revokeObjectURL(link.href);
});

document.getElementById("json").addEventListener("click", () => {
  const headers = [...document.querySelectorAll("#prompts-table thead th")].map(th => th.textContent.trim());
  const records = rows.filter(r => !r.hidden).map(r => {
    const obj = {};
    [...r.cells].forEach((c, i) => { obj[headers[i]] = c.textContent.trim(); });
    return obj;
  });
  const link = document.createElement("a");
  const blob = new Blob([JSON.stringify(records, null, 2)], {type: "application/json;charset=utf-8"});
  link.href = URL.createObjectURL(blob);
  link.download = "ai-prompts-filtered.json";
  link.click();
  URL.revokeObjectURL(link.href);
});

filterPrompts();
</script>
</body></html>
"@
}

# Main orchestrator for Purview AI audit + Graph Interaction History collection and HTML/JSON report export.
function Invoke-AiPromptReport {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', '')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingUsernameAndPasswordParams', '')]
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [int]$ReportDays = 7,
        [AllowNull()][Nullable[datetime]]$WindowStart,
        [AllowNull()][Nullable[datetime]]$WindowEnd,
        [string[]]$TargetUsers,
        [string]$AuditKeyword,
        [switch]$WithResponses,
        [string]$TargetTenantId,
        [string]$AppClientId,
        [string]$CertThumbprint,
        [string]$CertPath,
        [string]$CertPasswordEnvVar,
        [string]$SecretEnvVar,
        [string]$GraphEnvironment = 'Global',
        [string]$DestinationDirectory,
        [string]$ExplicitHtmlPath,
        [string]$ExplicitJsonPath,
        [string]$ExistingAuditQueryId,
        [switch]$AlwaysCreateAuditQuery,
        [switch]$OmitPurviewAudit,
        [switch]$OmitInteractionHistory,
        [int]$UserCap = 500,
        [int]$PollSeconds = 5,
        [int]$TimeoutSeconds = 1800,
        [switch]$SkipLaunch,
        [switch]$EmitResult
    )

    if ($DebugPreference -eq 'Inquire' -and -not $PSBoundParameters.ContainsKey('Confirm')) {
        $DebugPreference = 'Continue'
    }

    if ($OmitPurviewAudit -and $OmitInteractionHistory) {
        throw 'Cannot specify both -SkipPurviewAudit and -SkipInteractionHistory; at least one data source must be enabled.'
    }

    $endUtc = if ($null -ne $WindowEnd) {
        ([datetime]$WindowEnd).ToUniversalTime()
    }
    else {
        [datetime]::UtcNow
    }
    $startUtc = if ($null -ne $WindowStart) {
        ([datetime]$WindowStart).ToUniversalTime()
    }
    else {
        $endUtc.AddDays(-$ReportDays)
    }
    if ($startUtc -ge $endUtc) {
        throw "StartDate ($($startUtc.ToString('u'))) must be earlier than EndDate ($($endUtc.ToString('u')))."
    }

    $graphEndpoints = @{
        Global   = 'https://graph.microsoft.com'
        USGov    = 'https://graph.microsoft.us'
        USGovDoD = 'https://dod-graph.microsoft.us'
    }
    $graphRoot = $graphEndpoints[$GraphEnvironment]
    $graphHost = ([uri]$graphRoot).Host

    $started = Get-Date
    $reportWarnings = [System.Collections.Generic.List[string]]::new()
    $stagedFiles = [System.Collections.Generic.List[string]]::new()
    $publishedFiles = [System.Collections.Generic.List[string]]::new()
    $reportPublished = $false
    $graphConnectedByScript = $false

    try {
        $resolvedOutDir = (Resolve-Path -LiteralPath $DestinationDirectory -ErrorAction Stop).ProviderPath
        $stamp = Get-Date -Format 'yyyyMMdd-HHmmss-fff'

        $htmlFile = if (-not [string]::IsNullOrWhiteSpace($ExplicitHtmlPath)) {
            $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExplicitHtmlPath)
        }
        else {
            Join-Path $resolvedOutDir "ai-prompt-report-$stamp.html"
        }

        $jsonFile = if (-not [string]::IsNullOrWhiteSpace($ExplicitJsonPath)) {
            $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExplicitJsonPath)
        }
        else {
            Join-Path $resolvedOutDir "ai-prompt-report-$stamp.json"
        }

        foreach ($targetPath in @($htmlFile, $jsonFile)) {
            $parentDir = Split-Path -Parent $targetPath
            if (-not [string]::IsNullOrWhiteSpace($parentDir) -and -not (Test-Path -LiteralPath $parentDir -PathType Container)) {
                throw "Parent directory '$parentDir' for output file '$targetPath' does not exist."
            }
            if (Test-Path -LiteralPath $targetPath) {
                throw "Refusing to overwrite existing output file '$targetPath'."
            }
        }

        $actionTarget = "Microsoft 365 Purview AI prompts ($($startUtc.ToString('yyyy-MM-dd HH:mm'))Z to $($endUtc.ToString('yyyy-MM-dd HH:mm'))Z, $GraphEnvironment) -> '$htmlFile' & '$jsonFile'"
        if (-not $PSCmdlet.ShouldProcess($actionTarget, 'Query Microsoft Purview / Graph AI prompt data and export HTML and JSON reports')) {
            Write-Debug 'Execution skipped because ShouldProcess returned false.'
            return
        }

        $cleanTargetUsers = @(
            $TargetUsers |
                Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } |
                ForEach-Object { ([string]$_).Trim() } |
                Select-Object -Unique
        )

        Write-PromptConsole ''
        Write-PromptConsole '  ============================================================' -Color Cyan
        Write-PromptConsole '  MICROSOFT 365 & PURVIEW AI PROMPT REPORT' -Color Cyan
        Write-PromptConsole '  ============================================================' -Color Cyan
        Write-PromptConsole '  Read-only Microsoft Purview Audit & Graph AI Interaction export.' -Color Gray
        Write-PromptField -Label 'Graph environment' -Value "$GraphEnvironment ($graphRoot)"
        Write-PromptField -Label 'Query window (UTC)' -Value "$($startUtc.ToString('yyyy-MM-dd HH:mm:ss'))Z -> $($endUtc.ToString('yyyy-MM-dd HH:mm:ss'))Z"
        Write-PromptField -Label 'User filter' -Value $(if ($cleanTargetUsers.Count -gt 0) { $cleanTargetUsers -join ', ' } else { 'All users' })
        Write-PromptField -Label 'Include AI responses' -Value $WithResponses.IsPresent
        Write-PromptField -Label 'HTML destination' -Value $htmlFile
        Write-PromptField -Label 'JSON destination' -Value $jsonFile

        # [1/4] Authenticate to Microsoft Graph
        Write-PromptConsole "`n  [1/4] Authenticating with Microsoft Graph" -Color Cyan
        $connResult = Connect-PromptReportGraph `
            -TargetTenantId $TargetTenantId `
            -AppClientId $AppClientId `
            -CertThumbprint $CertThumbprint `
            -CertPath $CertPath `
            -CertPasswordEnvVar $CertPasswordEnvVar `
            -SecretEnvVar $SecretEnvVar `
            -GraphEnvironment $GraphEnvironment `
            -OmitPurviewAudit:$OmitPurviewAudit

        $graphConnectedByScript = [bool]$connResult.OpenedNewSession
        $context = $connResult.Context
        $activeTenantId = [string](Get-SafePropertyValue -InputObject $context -Name 'TenantId')
        $activeAuthType = [string](Get-SafePropertyValue -InputObject $context -Name 'AuthType')
        $activeAccount = [string](Get-SafePropertyValue -InputObject $context -Name 'Account')
        $activeClientId = [string](Get-SafePropertyValue -InputObject $context -Name 'ClientId')
        $activeScopes = @(Get-SafePropertyValue -InputObject $context -Name 'Scopes' | Where-Object { $_ } | ForEach-Object { [string]$_ })

        $isAppOnly = ($activeAuthType -ieq 'AppOnly') -or
            ([string]::IsNullOrWhiteSpace($activeAccount) -and ($activeScopes -contains 'AiEnterpriseInteraction.Read.All'))
        $authModeLabel = if ($isAppOnly) { 'AppOnly' } else { 'Delegated' }
        $identityLabel = if (-not [string]::IsNullOrWhiteSpace($activeAccount)) {
            $activeAccount
        }
        elseif (-not [string]::IsNullOrWhiteSpace($activeClientId)) {
            "AppId:$activeClientId"
        }
        else {
            'Active Graph Session'
        }

        Write-PromptField -Label 'Session status' -Value $(if ($connResult.ReusedSession) { 'Reusing active Microsoft Graph session' } else { 'Connected to Microsoft Graph' }) -Color Green
        Write-PromptField -Label 'Tenant ID' -Value $activeTenantId
        Write-PromptField -Label 'Authentication mode' -Value "$authModeLabel ($identityLabel)"

        $hasAppInteractionScope = $isAppOnly -or ($activeScopes -contains 'AiEnterpriseInteraction.Read.All')

        # [2/4] Query Microsoft Purview Unified Audit Logs
        Write-PromptConsole "`n  [2/4] Querying Microsoft Purview AI Audit Logs" -Color Cyan
        $purviewAuditStatus = 'Skipped'
        $purviewQueryId = ''
        $purviewLimitExceeded = $false
        $purviewItems = @()
        $purviewSucceeded = $false

        if ($OmitPurviewAudit) {
            Write-PromptField -Label 'Purview audit query' -Value 'Skipped (-SkipPurviewAudit)'
        }
        else {
            try {
                $auditResult = Invoke-PurviewAiAuditQuery `
                    -GraphRoot $graphRoot `
                    -AllowedHost $graphHost `
                    -StartUtc $startUtc `
                    -EndUtc $endUtc `
                    -UserFilters $cleanTargetUsers `
                    -Keyword $AuditKeyword `
                    -ExistingQueryId $ExistingAuditQueryId `
                    -CreateNewQuery:$AlwaysCreateAuditQuery `
                    -PollSeconds $PollSeconds `
                    -TimeoutSeconds $TimeoutSeconds `
                    -WarningList $reportWarnings

                $purviewQueryId = $auditResult.QueryId
                $purviewAuditStatus = "Succeeded ($($auditResult.Records.Count) raw audit record(s))"
                $purviewLimitExceeded = [bool]$auditResult.RecordCountLimitExceeded
                $purviewSucceeded = $true

                $labelLookup = @{}
                if ($auditResult.Records.Count -gt 0) {
                    $labelLookup = Get-SensitivityLabelLookup -GraphRoot $graphRoot -AllowedHost $graphHost
                }
                $purviewItems = @(ConvertFrom-PurviewAuditRecord -Records $auditResult.Records -SensitivityLabelMap $labelLookup)
                Write-PromptField -Label 'Purview prompt events' -Value "$($purviewItems.Count) AI prompt event(s) parsed" -Color Green
            }
            catch {
                $errCode = Get-GraphErrorStatusCode -ErrorRecord $_
                $purviewAuditStatus = "Failed ($($_.Exception.Message))"
                # Do not continue to an empty report if no app-only Interaction History fallback is available.
                if ($OmitInteractionHistory -or -not $hasAppInteractionScope) {
                    throw
                }
                $codeSuffix = if ($null -ne $errCode) { " (HTTP $errCode)" } else { '' }
                Write-PromptWarning -Indent 4 -WarningList $reportWarnings -Message "Purview AI audit query could not complete${codeSuffix}: $($_.Exception.Message). Continuing with Graph AI Interaction History."
            }
        }

        # [3/4] Query Microsoft Graph AI Interaction History for verbatim prompt text
        Write-PromptConsole "`n  [3/4] Retrieving Verbatim Prompts via Graph AI Interaction History" -Color Cyan
        $interactionEntries = [System.Collections.Generic.List[object]]::new()
        $userDirectoryMap = @{}
        $promptContentAccess = 'Skipped'
        $interactionSucceededForAny = $false

        if ($OmitInteractionHistory) {
            Write-PromptField -Label 'Interaction history' -Value 'Skipped (-SkipInteractionHistory)'
            $promptContentAccess = 'Skipped (-SkipInteractionHistory)'
        }
        elseif (-not $hasAppInteractionScope) {
            # Microsoft Graph getAllEnterpriseInteractions only supports Application permission AiEnterpriseInteraction.Read.All
            $delegatedMsg = 'Connected with Delegated permissions: Microsoft Graph getAllEnterpriseInteractions only supports Application permission AiEnterpriseInteraction.Read.All (and a Microsoft 365 Copilot license on queried users). Purview AI audit records were collected; use -ClientId, -TenantId, and -CertificateThumbprint / -CertificatePath to include verbatim prompt text.'
            Write-PromptField -Label 'Interaction history' -Value 'Skipped (requires App-Only AiEnterpriseInteraction.Read.All)' -Color Yellow
            Write-PromptWarning -Indent 4 -WarningList $reportWarnings -Message $delegatedMsg
            $promptContentAccess = 'PurviewMetadataOnly (Delegated session; AiEnterpriseInteraction.Read.All requires App-Only auth)'
        }
        else {
            # Build target user queue from Purview active AI users + explicit -UserPrincipalName
            $candidateUsers = [System.Collections.Generic.List[object]]::new()
            $seenUserKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

            foreach ($pItem in $purviewItems) {
                $uid = [string]$pItem.UserId
                $upn = [string]$pItem.UserPrincipalName
                $dedupKey = if (-not [string]::IsNullOrWhiteSpace($uid)) { $uid } else { $upn }
                if (-not [string]::IsNullOrWhiteSpace($dedupKey) -and $seenUserKeys.Add($dedupKey)) {
                    $candidateUsers.Add([pscustomobject]@{
                        UserId            = $uid
                        UserPrincipalName = $upn
                        DisplayName       = ''
                    })
                }
            }

            foreach ($explicitUpn in $cleanTargetUsers) {
                $alreadyQueued = $false
                foreach ($existingU in $candidateUsers) {
                    if ($existingU.UserPrincipalName -ieq $explicitUpn -or $existingU.UserId -ieq $explicitUpn) {
                        $alreadyQueued = $true
                        break
                    }
                }
                if (-not $alreadyQueued -and $seenUserKeys.Add($explicitUpn)) {
                    $candidateUsers.Add([pscustomobject]@{
                        UserId            = ''
                        UserPrincipalName = $explicitUpn
                        DisplayName       = ''
                    })
                }
            }

            # If Purview did not provide users (e.g. skipped or failed) and no explicit UPN was passed, enumerate enabled members
            if ($candidateUsers.Count -eq 0 -and -not $purviewSucceeded) {
                Write-PromptConsole "    Enumerating enabled tenant users (up to $UserCap)..." -Color Gray
                try {
                    $usersUri = "$graphRoot/v1.0/users?`$select=id,userPrincipalName,displayName&`$filter=" + [uri]::EscapeDataString("accountEnabled eq true and userType eq 'Member'") + "&`$top=100"
                    foreach ($uObj in @(Get-GraphCollection -Uri $usersUri -AllowedHost $graphHost | Select-Object -First $UserCap)) {
                        $uid = [string](Get-SafePropertyValue -InputObject $uObj -Name 'id')
                        $upn = [string](Get-SafePropertyValue -InputObject $uObj -Name 'userPrincipalName')
                        $dName = [string](Get-SafePropertyValue -InputObject $uObj -Name 'displayName')
                        if (-not [string]::IsNullOrWhiteSpace($uid) -and $seenUserKeys.Add($uid)) {
                            $candidateUsers.Add([pscustomobject]@{
                                UserId            = $uid
                                UserPrincipalName = $upn
                                DisplayName       = $dName
                            })
                            $userDirectoryMap[$uid.ToLowerInvariant()] = $uObj
                            if (-not [string]::IsNullOrWhiteSpace($upn)) {
                                $userDirectoryMap[$upn.ToLowerInvariant()] = $uObj
                            }
                        }
                    }
                }
                catch {
                    Write-PromptWarning -Indent 4 -WarningList $reportWarnings -Message "Could not enumerate tenant users from /v1.0/users: $($_.Exception.Message). Supply -UserPrincipalName or enable AuditLogsQuery.Read.All."
                }
            }

            if ($candidateUsers.Count -gt 0) {
                Write-PromptField -Label 'Target AI users' -Value "$($candidateUsers.Count) user(s) to query for prompt history"
                $filterClause = "createdDateTime gt $($startUtc.ToString('yyyy-MM-ddTHH:mm:ssZ', [System.Globalization.CultureInfo]::InvariantCulture)) and createdDateTime lt $($endUtc.ToString('yyyy-MM-ddTHH:mm:ssZ', [System.Globalization.CultureInfo]::InvariantCulture))"
                $escapedFilter = [uri]::EscapeDataString($filterClause)
                $unlicensedSkippedUsers = [System.Collections.Generic.List[string]]::new()

                $uIndex = 0
                foreach ($targetUser in $candidateUsers) {
                    $uIndex++
                    $resolvedId = [string]$targetUser.UserId
                    $resolvedUpn = [string]$targetUser.UserPrincipalName
                    $resolvedDisplay = [string]$targetUser.DisplayName

                    # Resolve Entra object GUID and display name when possible
                    $lookupIdentifier = if (-not [string]::IsNullOrWhiteSpace($resolvedId)) { $resolvedId } else { $resolvedUpn }
                    $isGuid = $resolvedId -match '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$'
                    if ((-not $isGuid -or [string]::IsNullOrWhiteSpace($resolvedDisplay)) -and -not [string]::IsNullOrWhiteSpace($lookupIdentifier)) {
                        try {
                            $escapedLookup = [uri]::EscapeDataString($lookupIdentifier)
                            $uInfo = Invoke-GraphRequestWithRetry -Uri "${graphRoot}/v1.0/users/${escapedLookup}?`$select=id,userPrincipalName,displayName" -Method 'GET' -AllowedHost $graphHost
                            $fetchedId = [string](Get-SafePropertyValue -InputObject $uInfo -Name 'id')
                            $fetchedUpn = [string](Get-SafePropertyValue -InputObject $uInfo -Name 'userPrincipalName')
                            $fetchedDisplay = [string](Get-SafePropertyValue -InputObject $uInfo -Name 'displayName')
                            if (-not [string]::IsNullOrWhiteSpace($fetchedId)) { $resolvedId = $fetchedId }
                            if (-not [string]::IsNullOrWhiteSpace($fetchedUpn)) { $resolvedUpn = $fetchedUpn }
                            if (-not [string]::IsNullOrWhiteSpace($fetchedDisplay)) { $resolvedDisplay = $fetchedDisplay }

                            $dirRecord = [pscustomobject]@{
                                Id                = $resolvedId
                                UserPrincipalName = $resolvedUpn
                                DisplayName       = $resolvedDisplay
                            }
                            if (-not [string]::IsNullOrWhiteSpace($resolvedId)) { $userDirectoryMap[$resolvedId.ToLowerInvariant()] = $dirRecord }
                            if (-not [string]::IsNullOrWhiteSpace($resolvedUpn)) { $userDirectoryMap[$resolvedUpn.ToLowerInvariant()] = $dirRecord }
                        }
                        catch {
                            Write-Debug "Optional user profile lookup for '$lookupIdentifier' skipped: $($_.Exception.Message)"
                        }
                    }

                    $effectiveUserPathId = if (-not [string]::IsNullOrWhiteSpace($resolvedId)) { $resolvedId } else { $resolvedUpn }
                    if ([string]::IsNullOrWhiteSpace($effectiveUserPathId)) {
                        continue
                    }

                    $escapedUserPath = [uri]::EscapeDataString($effectiveUserPathId)
                    $ihUri = "$graphRoot/v1.0/copilot/users/$escapedUserPath/interactionHistory/getAllEnterpriseInteractions?`$top=100&`$filter=$escapedFilter"

                    try {
                        $items = @(Get-GraphCollection -Uri $ihUri -AllowedHost $graphHost)
                        $interactionSucceededForAny = $true
                        foreach ($item in $items) {
                            $interactionEntries.Add([pscustomobject]@{
                                UserId            = $resolvedId
                                UserPrincipalName = $resolvedUpn
                                UserDisplayName   = $resolvedDisplay
                                Interaction       = $item
                            })
                        }
                    }
                    catch {
                        $statusCode = Get-GraphErrorStatusCode -ErrorRecord $_
                        $uLabel = if (-not [string]::IsNullOrWhiteSpace($resolvedUpn)) { $resolvedUpn } else { $effectiveUserPathId }
                        if ($statusCode -in @(401, 403) -and -not $interactionSucceededForAny) {
                            Write-PromptWarning -Indent 4 -WarningList $reportWarnings -Message "Graph AI Interaction History returned HTTP $statusCode (missing AiEnterpriseInteraction.Read.All application permission). Continuing with Purview Audit metadata."
                            $promptContentAccess = "PurviewMetadataOnly (HTTP $statusCode from Interaction History)"
                            break
                        }
                        if ($statusCode -in @(404, 412)) {
                            $unlicensedSkippedUsers.Add($uLabel)
                            Write-Debug "Skipping Interaction History for '$uLabel' (HTTP $statusCode - no Microsoft 365 Copilot license or Exchange Online mailbox)."
                            continue
                        }
                        Write-PromptWarning -Indent 6 -WarningList $reportWarnings -Message "Interaction history lookup skipped for '$uLabel': $($_.Exception.Message)"
                    }
                }

                if ($unlicensedSkippedUsers.Count -gt 0) {
                    $sampleUsers = ($unlicensedSkippedUsers | Select-Object -First 5) -join ', '
                    $moreCount = if ($unlicensedSkippedUsers.Count -gt 5) { " (+$($unlicensedSkippedUsers.Count - 5) more)" } else { '' }
                    Write-PromptWarning -Indent 4 -WarningList $reportWarnings -Message "Skipped Graph AI Interaction History for $($unlicensedSkippedUsers.Count) user(s) without an active Microsoft 365 Copilot license or Exchange Online mailbox (HTTP 412/404: $sampleUsers$moreCount)."
                }

                if ($interactionSucceededForAny) {
                    $promptContentAccess = 'FullTenantAppOnly'
                }
                elseif ($promptContentAccess -eq 'Skipped') {
                    $promptContentAccess = if ($unlicensedSkippedUsers.Count -gt 0) {
                        'NoCopilotLicensedMailboxes (HTTP 412/404)'
                    }
                    else {
                        'NoInteractionsReturned'
                    }
                }
            }
            else {
                $promptContentAccess = 'FullTenantAppOnly (0 active AI users in window)'
            }

            Write-PromptField -Label 'Interaction items' -Value "$($interactionEntries.Count) raw interaction item(s) retrieved"
        }

        if (-not $purviewSucceeded -and -not $interactionSucceededForAny -and -not ($purviewAuditStatus -like 'Succeeded*') -and $promptContentAccess -like '*HTTP 40*') {
            throw 'Neither Microsoft Purview Audit Logs nor Graph AI Interaction History could be accessed with the current permissions. Grant AuditLogsQuery.Read.All and/or AiEnterpriseInteraction.Read.All.'
        }

        # [4/4] Correlate & write JSON + HTML summary reports
        Write-PromptConsole "`n  [4/4] Correlating AI prompts and writing JSON & HTML reports" -Color Cyan
        $unifiedPrompts = @(
            Merge-PurviewAndInteractionPrompt `
                -PurviewItems $purviewItems `
                -InteractionEntries $interactionEntries.ToArray() `
                -KeepResponses:$WithResponses `
                -UserDirectoryMap $userDirectoryMap
        )
        $summaryObj = Get-AiPromptSummaryObject -Prompts $unifiedPrompts

        $finished = Get-Date
        $durationSeconds = [Math]::Max(0, [Math]::Round(($finished - $started).TotalSeconds, 1))

        $metadataObj = [pscustomobject][ordered]@{
            reportVersion                   = $script:AiPromptReportVersion
            generatedAtUtc                  = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ss.fffZ', [System.Globalization.CultureInfo]::InvariantCulture)
            startedAt                       = $started.ToString('yyyy-MM-ddTHH:mm:sszzz', [System.Globalization.CultureInfo]::InvariantCulture)
            finishedAt                      = $finished.ToString('yyyy-MM-ddTHH:mm:sszzz', [System.Globalization.CultureInfo]::InvariantCulture)
            durationSeconds                 = $durationSeconds
            tenantId                        = $activeTenantId
            environment                     = $GraphEnvironment
            authenticationMode              = $authModeLabel
            authenticatedAs                 = $identityLabel
            periodDays                      = $ReportDays
            filterStartDateTimeUtc          = $startUtc.ToString('yyyy-MM-ddTHH:mm:ssZ', [System.Globalization.CultureInfo]::InvariantCulture)
            filterEndDateTimeUtc            = $endUtc.ToString('yyyy-MM-ddTHH:mm:ssZ', [System.Globalization.CultureInfo]::InvariantCulture)
            userFilter                      = [string[]]$cleanTargetUsers
            includeResponses                = [bool]$WithResponses.IsPresent
            purviewAuditQueryId             = $purviewQueryId
            purviewAuditStatus              = $purviewAuditStatus
            purviewRecordCountLimitExceeded = $purviewLimitExceeded
            promptContentAccess             = $promptContentAccess
            warnings                        = [string[]]$reportWarnings.ToArray()
        }

        $jsonPayloadObj = [pscustomobject][ordered]@{
            metadata = $metadataObj
            summary  = $summaryObj
            prompts  = [object[]]$unifiedPrompts
        }

        $stagedJsonFile = "$jsonFile.$([guid]::NewGuid().ToString('N')).tmp"
        $stagedHtmlFile = "$htmlFile.$([guid]::NewGuid().ToString('N')).tmp"
        $stagedFiles.Add($stagedJsonFile)
        $stagedFiles.Add($stagedHtmlFile)

        $jsonContent = ConvertTo-Json -InputObject $jsonPayloadObj -Depth 10
        [System.IO.File]::WriteAllText($stagedJsonFile, $jsonContent, [System.Text.UTF8Encoding]::new($false))

        $htmlContent = ConvertTo-AiPromptReportHtml `
            -Prompts $unifiedPrompts `
            -Summary $summaryObj `
            -Metadata $metadataObj `
            -JsonLeafName (Split-Path -Leaf $jsonFile)
        [System.IO.File]::WriteAllText($stagedHtmlFile, $htmlContent, [System.Text.UTF8Encoding]::new($true))

        Publish-StagedFile -StagedPath $stagedJsonFile -DestinationPath $jsonFile
        $stagedFiles.Remove($stagedJsonFile) | Out-Null
        $publishedFiles.Add($jsonFile)

        Publish-StagedFile -StagedPath $stagedHtmlFile -DestinationPath $htmlFile
        $stagedFiles.Remove($stagedHtmlFile) | Out-Null
        $publishedFiles.Add($htmlFile)
        $reportPublished = $true

        Write-PromptConsole "`n    Report summary:" -Color Cyan
        Write-PromptField -Indent 6 -Label 'Total AI interactions' -Value $summaryObj.totalInteractions -Color Green
        Write-PromptField -Indent 6 -Label 'Verbatim prompts' -Value $summaryObj.promptsWithTextCount -Color $(if ($summaryObj.promptsWithTextCount -gt 0) { [System.ConsoleColor]::Green } else { [System.ConsoleColor]::Gray })
        Write-PromptField -Indent 6 -Label 'Metadata-only events' -Value $summaryObj.metadataOnlyCount
        Write-PromptField -Indent 6 -Label 'Active AI users' -Value $summaryObj.uniqueUsers
        Write-PromptField -Indent 6 -Label 'AI apps / hosts' -Value $summaryObj.uniqueApps
        Write-PromptField -Indent 6 -Label 'Labeled resource hits' -Value $summaryObj.sensitiveResourceInteractions -Color $(if ($summaryObj.sensitiveResourceInteractions -gt 0) { [System.ConsoleColor]::Yellow } else { [System.ConsoleColor]::Gray })
        Write-PromptField -Indent 6 -Label 'Web-grounded prompts' -Value $summaryObj.webSearchInteractions
        Write-PromptField -Indent 6 -Label 'Security / policy flags' -Value $summaryObj.riskFlaggedInteractions -Color $(if ($summaryObj.riskFlaggedInteractions -gt 0) { [System.ConsoleColor]::Yellow } else { [System.ConsoleColor]::Green })
        Write-PromptField -Indent 6 -Label 'Operational warnings' -Value $reportWarnings.Count -Color $(if ($reportWarnings.Count -gt 0) { [System.ConsoleColor]::Yellow } else { [System.ConsoleColor]::Green })
        Write-PromptField -Indent 6 -Label 'Elapsed time' -Value "${durationSeconds}s"

        Write-PromptConsole "`n    Saved report files:" -Color Cyan
        Write-PromptField -Indent 6 -Label 'HTML summary report' -Value $htmlFile -Color Green
        Write-PromptField -Indent 6 -Label 'JSON analysis file' -Value $jsonFile -Color Green

        if (-not $SkipLaunch) {
            Write-PromptConsole "`n  Opening HTML summary report in your default browser..." -Color Cyan
            try {
                Start-Process -FilePath $htmlFile -ErrorAction Stop | Out-Null
            }
            catch {
                $launchWarn = "HTML report saved to '$htmlFile', but automatic browser launch failed: $($_.Exception.Message)"
                Write-PromptWarning -Indent 2 -WarningList $reportWarnings -Message $launchWarn
            }
        }

        Write-PromptConsole "  Report complete.`n" -Color Cyan

        if ($EmitResult) {
            return [pscustomobject]@{
                HtmlReportPath                = $htmlFile
                JsonReportPath                = $jsonFile
                TenantId                      = $activeTenantId
                Environment                   = $GraphEnvironment
                AuthenticationMode            = $authModeLabel
                FilterStartDateTimeUtc        = $metadataObj.filterStartDateTimeUtc
                FilterEndDateTimeUtc          = $metadataObj.filterEndDateTimeUtc
                PurviewAuditQueryId           = $purviewQueryId
                PurviewAuditStatus            = $purviewAuditStatus
                TotalInteractions             = $summaryObj.totalInteractions
                PromptsWithTextCount          = $summaryObj.promptsWithTextCount
                MetadataOnlyCount             = $summaryObj.metadataOnlyCount
                UniqueUsers                   = $summaryObj.uniqueUsers
                UniqueApps                    = $summaryObj.uniqueApps
                SensitiveResourceInteractions = $summaryObj.sensitiveResourceInteractions
                WebSearchInteractions         = $summaryObj.webSearchInteractions
                RiskFlaggedInteractions       = $summaryObj.riskFlaggedInteractions
                Warnings                      = [string[]]$reportWarnings.ToArray()
            }
        }
    }
    catch {
        Write-PromptConsole "`n  [ERROR] AI Prompt Report failed: $($_.Exception.Message)`n" -Color Red
        throw "AI Prompt Report failed: $($_.Exception.Message)"
    }
    finally {
        if ($graphConnectedByScript) {
            try {
                Disconnect-MgGraph -ErrorAction Stop | Out-Null
            }
            catch {
                Write-PromptWarning -Indent 2 -Message "Unable to disconnect from Microsoft Graph: $($_.Exception.Message)"
            }
        }
        if (-not $reportPublished) {
            foreach ($pub in $publishedFiles) {
                if (Test-Path -LiteralPath $pub) {
                    Remove-Item -LiteralPath $pub -Force -ErrorAction SilentlyContinue
                }
            }
        }
        foreach ($stg in $stagedFiles) {
            if (Test-Path -LiteralPath $stg) {
                Remove-Item -LiteralPath $stg -Force -ErrorAction SilentlyContinue
            }
        }
    }
}

if ($MyInvocation.InvocationName -ne '.') {
    if ($DebugPreference -eq 'Inquire' -and -not $PSBoundParameters.ContainsKey('Confirm')) {
        $DebugPreference = 'Continue'
    }
    $invokeParams = @{
        ReportDays            = $Days
        WindowStart           = $StartDate
        WindowEnd             = $EndDate
        TargetUsers           = $UserPrincipalName
        AuditKeyword          = $KeywordFilter
        WithResponses         = $IncludeResponses
        TargetTenantId        = $TenantId
        AppClientId           = $ClientId
        CertThumbprint        = $CertificateThumbprint
        CertPath              = $CertificatePath
        CertPasswordEnvVar    = $CertificatePasswordEnvironmentVariable
        SecretEnvVar          = $ClientSecretEnvironmentVariable
        GraphEnvironment      = $Environment
        DestinationDirectory  = $OutputDirectory
        ExplicitHtmlPath       = $HtmlOutputPath
        ExplicitJsonPath       = $JsonOutputPath
        ExistingAuditQueryId   = $AuditQueryId
        AlwaysCreateAuditQuery = $ForceNewAuditQuery
        OmitPurviewAudit       = $SkipPurviewAudit
        OmitInteractionHistory = $SkipInteractionHistory
        UserCap               = $MaxUsers
        PollSeconds           = $PollIntervalSeconds
        TimeoutSeconds        = $QueryTimeoutSeconds
        SkipLaunch            = $NoLaunch
        EmitResult            = $PassThru
    }
    if ($PSBoundParameters.ContainsKey('WhatIf')) {
        $invokeParams['WhatIf'] = $WhatIfPreference
    }
    if ($PSBoundParameters.ContainsKey('Confirm')) {
        $invokeParams['Confirm'] = $ConfirmPreference
    }
    Invoke-AiPromptReport @invokeParams
}
