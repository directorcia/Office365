<#
.SYNOPSIS
    Reports prompts entered by users into Microsoft 365 AI and Copilot using Microsoft Purview and Graph APIs.
.DESCRIPTION
    Lists Copilot-licensed users and exports their prompts from the Microsoft
    Graph AI Interaction History API
    (/v1.0/copilot/users/{id}/interactionHistory/getAllEnterpriseInteractions),
    the same prompt/response store that Purview DSPM for AI Activity explorer
    style views are built on. Users are enumerated in one call, then each
    user's prompts are pulled in parallel (ForEach-Object -Parallel,
    PowerShell 7+) with server-side createdDateTime filtering, `$top=100`
    paging, and Retry-After aware 429 handling (plus jitter). A typical run
    takes seconds to a couple of minutes.

    The Purview audit search is opt-in (-IncludePurviewAudit). When requested
    it is submitted first and runs in the background while prompts are
    retrieved, so total time is the longer of the two instead of one after
    the other. It queries Microsoft Purview Unified Audit Logs via Microsoft
    Graph (/beta/security/auditLog/queries) for AI interactions across
    Microsoft 365 Copilot, Copilot Chat, Copilot Studio agents, Security
    Copilot, Connected AI apps, and browser/network audited AI apps
    (CopilotInteraction, ConnectedAIAppInteraction, AIAppInteraction,
    TeamCopilotMsgInteraction).

    Purview Unified Audit records capture compliance metadata (user, AI
    app/host, message IDs, accessed files, sensitivity labels, public web
    search usage, and jailbreak/XPIA detections) without storing verbatim
    prompt strings inside auditData. When audit results are collected, the
    script correlates them with Graph AI Interaction History so the report
    includes verbatim user prompts (and optional AI responses).

    Outputs (all written together, unless noted):
      1. A structured JSON report for downstream SIEM, Power BI, or script analysis.
      2. A self-contained interactive HTML summary dashboard (with light/dark mode,
         search, workload/app/user/risk filters, and CSV/JSON/PDF export) that
         opens automatically in the default browser unless -NoLaunch is specified.
      3. A prompts-only CSV (<base>-prompts.csv) for Excel, written next to the
         JSON file: DateTime (Australia/Sydney local time with offset),
         DateTimeUtc, User (UPN), DisplayName, App/Host, and Prompt. One row per
         user prompt (not Copilot responses), sorted by time (oldest first),
         UTF-8 with BOM, and properly quoted so line breaks inside a prompt are
         kept. Leading = + - @ in a cell are prefixed with an apostrophe so
         Excel does not treat them as formulas; the text is not otherwise
         flattened.
      4. A plain-text file (<base>-prompts.txt): one block per prompt with a
         short header line (Sydney date/time | user | app), the prompt verbatim,
         a blank line and a separator. Easy to copy and paste.

    Add -NoPromptExport to skip the CSV and plain-text files (HTML and JSON are
    still written).

    Finding an app you already have (read-only): prompt text needs an Entra app
    with a certificate. By default, when this run cannot already read prompt
    text, the script scans without asking first. That is when no certificate
    or secret is supplied, when the current Microsoft Graph session is
    delegated, or when an app-only session does not have
    AiEnterpriseInteraction.Read.All. It signs in read-only
    (Application.Read.All) only when the current session cannot list apps,
    lists the app registrations, checks which ones already have the Graph
    application roles the report needs, and matches each app's registered
    certificates against certificates on this computer (Windows certificate
    stores, the script folder, plus any folder given in
    -CertificateSearchPath). A ready app is used automatically: read-only and
    least-privilege apps are preferred, and a high-privilege app is never
    chosen unless you confirm it. The report then continues app-only in the
    same run. -DiscoverApp still stops after the scan unless you accept an
    app. -NoAutoDiscover restores the previous yes/no question.
    -SkipInteractionHistory skips the scan. Outcomes:
      A - an app with every prompt role and a certificate you hold: use it now.
      C - an app with every prompt role whose certificate is not on this
          computer: listed first, as ready once that certificate is here
          (import the PFX, pass -CertificatePath, or -AddCertificateToApp).
      B - secondary when C exists. An app that uses your certificate but lacks
          roles, or whose roles are configured and only admin consent is
          missing (-GrantMissingPermissions, or Grant admin consent).
      D - nothing usable: -CreateApp.
    With -IncludePurviewAudit the prompt-text roles are scored first
    (Directory.Read.All already covers User.Read.All and
    LicenseAssignment.Read.All). Audit roles are optional extras.
    An app that lists the roles in requiredResourceAccess but has no admin
    consent stays in the list, for example "0/3 granted (3 configured,
    consent pending)", even with no local certificate, and ranks above an
    app that needs new roles.
    Discovery never changes the tenant. -GrantMissingPermissions and
    -AddCertificateToApp are separate, explicit modes that show exactly what
    will change and need you to type YES (or -WhatIf to preview).

    Setup, parameters, output files, and troubleshooting:
    https://github.com/directorcia/Office365/blob/master/docs/ai-prompt-report.md

    Permissions:
      - AiEnterpriseInteraction.Read.All (Application / app-only only; delegated
        is not supported): Required to export verbatim prompt text. Use -ClientId
        with -CertificateThumbprint, -CertificatePath, or
        -ClientSecretEnvironmentVariable, or an existing app-only Connect-MgGraph
        session. -CreateApp can register a read-only app and certificate;
        -DiscoverApp finds an existing one.
      - User.Read.All and LicenseAssignment.Read.All (Application): Used to list
        users and select Copilot-licensed accounts. Organization.Read.All is used
        if LicenseAssignment.Read.All is unavailable. Pass -UserPrincipalName to
        skip directory enumeration.
      - AuditLogsQuery.Read.All (Delegated or Application): Required only when
        -IncludePurviewAudit (or a switch that implies it) queries Purview.
      - InformationProtectionPolicy.Read.All (Optional): Resolves sensitivity
        label GUIDs when Purview audit results are collected.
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
    Existing directory where timestamped HTML, JSON, prompts CSV and prompts
    text files are written when explicit file paths are not supplied. Defaults
    to the script directory.
.PARAMETER HtmlOutputPath
    Optional explicit destination path for the HTML summary report.
.PARAMETER JsonOutputPath
    Optional explicit destination path for the JSON analysis file. The prompts
    CSV and text files are named from this file (or the default JSON path):
    <json-base>-prompts.csv and <json-base>-prompts.txt.
.PARAMETER NoPromptExport
    Skip writing the prompts-only CSV and plain-text files. HTML and JSON are
    still written. Export of both files is on by default.
.PARAMETER AuditQueryId
    Optional existing Purview auditLogQuery GUID to read records from instead of
    submitting a new Purview audit query.
.PARAMETER ForceNewAuditQuery
    Always submits a fresh Purview audit query instead of reusing a matching
    in-progress or recently completed AI Prompt Report query.
.PARAMETER CreateApp
    One-off setup mode (nothing else runs). Creates, or reuses, an Entra app
    registration and service principal; generates a self-signed certificate (the
    pfx password is typed in at a masked prompt and is never displayed, logged
    or stored); uploads the public key; and grants admin consent for the Graph
    application permissions the report uses: AiEnterpriseInteraction.Read.All
    (prompt text), User.Read.All and LicenseAssignment.Read.All (find Copilot
    users; Organization.Read.All is used if that role is unavailable), plus
    AuditLogsQuery.Read.All and InformationProtectionPolicy.Read.All when
    -IncludePurviewAudit is also given. Idempotent: an existing app of the same
    name, its registered certificate and already-granted roles are reused and
    only missing items are added. Signs in interactively as an admin (add
    -UseDeviceCode on headless machines). Supports -WhatIf, which previews the
    plan with NO sign-in and NO change; a real run asks you to type YES before
    anything is created (skip with -Confirm:$false). Why an app is needed:
    Microsoft offers AiEnterpriseInteraction.Read.All only as an application
    permission (delegated sign-in is "Not supported" for
    getAllEnterpriseInteractions), so every tenant that wants prompt text needs
    an app registration with a certificate or secret. The admin needs rights to
    create apps and to grant Graph application permissions (for example Global
    Administrator, or Privileged Role Administrator with Application
    Administrator).
.PARAMETER AppName
    Display name of the app used by -CreateApp. Defaults to
    'CIAOPS-AIPromptReport-ReadOnly'.
.PARAMETER CertificateOutputPath
    Where -CreateApp writes the private-key .pfx (a matching .cer public file is
    written beside it). Defaults to '<AppName>.pfx' next to this script. Existing
    files are never overwritten.
.PARAMETER UseDeviceCode
    Use device-code sign-in for -CreateApp (for machines without a browser).
.PARAMETER DiscoverApp
    Scan the tenant for an existing Entra app that already has the roles this
    report needs and a certificate you hold locally, then stop (or, when an app
    in outcome A is accepted, carry on and run the report as that app).
    Read-only: needs Application.Read.All (or Directory.Read.All) sign-in, or an
    existing Graph session with it. The normal report run already scans
    automatically when prompt text is not available; this switch is the
    explicit scan that does not continue unless you accept an app.
.PARAMETER NoAutoDiscover
    Do not search for an existing app automatically. Restores the previous
    behaviour: an interactive host is asked whether to run discovery, and a
    non-interactive host does not discover on its own. -SkipInteractionHistory
    also skips automatic discovery.
.PARAMETER CertificateSearchPath
    One or more folders (or single .pfx/.cer/.pem files) searched for certificates
    during discovery, in addition to the Windows CurrentUser\My and
    LocalMachine\My stores. When this is omitted, the script folder is searched
    too. Use 'Default' for ~/.local/share and the current folder (the script
    folder is still included). Password-protected .pfx files are never opened
    during the scan: they are matched through a .cer/.pem with the same name
    beside them, or by a thumbprint file name, and the password is requested
    (masked, once) only after an app that needs that file is chosen. The
    password is never printed or logged.
.PARAMETER GrantMissingPermissions
    Mode (nothing else runs). Adds the missing report roles to the existing app
    given by -AppId: updates its requested permissions and grants admin consent.
    Existing permissions are never removed and other APIs are preserved;
    idempotent. Needs an admin sign-in (AppRoleAssignment.ReadWrite.All and
    Application.ReadWrite.All). -WhatIf previews with no sign-in; a real run
    shows the plan and needs YES (skip with -Confirm:$false). Add
    -IncludePurviewAudit to include the audit roles.
.PARAMETER AddCertificateToApp
    Mode (nothing else runs). Creates a new self-signed certificate (masked
    password prompt, never displayed or stored) and appends its public key to the
    existing app given by -AppId. Existing certificates and secrets are kept; the
    result is read back to prove none were lost. Existing files are never
    overwritten. -WhatIf previews with no sign-in; a real run needs YES.
.PARAMETER AppId
    Application (client) ID of the existing app that -GrantMissingPermissions or
    -AddCertificateToApp should modify (required with either).
.PARAMETER IncludePurviewAudit
    Also run the Purview audit search (accessed files, sensitivity labels,
    jailbreak/XPIA flags, non-Copilot AI apps, Copilot Studio agents). Submitted
    first and collected last so it overlaps with prompt retrieval. Implied by
    -AuditQueryId, -KeywordFilter, -ForceNewAuditQuery, and by delegated sessions
    (which cannot read prompt text). Cannot be combined with -SkipPurviewAudit.
.PARAMETER AllUsers
    Query every enabled member user instead of only Copilot-licensed users.
.PARAMETER ThrottleLimit
    Maximum parallel Graph requests (1-30, default 8). Microsoft allows 30 rps
    per app per tenant for getAllEnterpriseInteractions; keep this at 8-12.
    Ignored (serial) on Windows PowerShell 5.1.
.PARAMETER ChunkDays
    Size in days of each parallel date slice. 0 (default) = automatic: only
    slices the window when there are fewer users than parallel workers. Use a
    large value (e.g. 180) to disable slicing.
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
    Saves the reports without launching the default browser.
.PARAMETER PassThru
    Emits a structured summary object with report paths (including the prompts
    CSV and text files), counts, and warnings.
.EXAMPLE
    .\ai-prompt-report.ps1 -CreateApp -WhatIf
    Previews what -CreateApp would do. No sign-in, nothing is created.
.EXAMPLE
    .\ai-prompt-report.ps1 -CreateApp -AppName 'Contoso-AIPromptReport' -UseDeviceCode
    Signs in as an admin with a device code, creates the app, certificate and
    permissions, then prints the exact command line to run the report.
.EXAMPLE
    .\ai-prompt-report.ps1 -Days 7
    Tries to obtain verbatim prompt text. When no certificate or secret is
    available, searches for an existing app and local certificate without
    asking first, connects app-only when a ready app is found, and writes the
    report. If none is usable, asks "Continue without prompt text?" (default
    No). A non-interactive host that cannot sign in for that search stops
    without writing a metadata-only report. Pass -NoAutoDiscover to be asked
    before the search, or -SkipInteractionHistory for Purview metadata only.
.EXAMPLE
    .\ai-prompt-report.ps1 -Days 7 -NoLaunch -NoPromptExport
    Writes only the HTML and JSON reports (no prompts CSV or text file) and
    does not open a browser.
.EXAMPLE
    .\ai-prompt-report.ps1 -Days 14 -IncludePurviewAudit -TenantId contoso.onmicrosoft.com -ClientId 11111111-2222-3333-4444-555555555555 -CertificateThumbprint 0123456789ABCDEF0123456789ABCDEF01234567 -IncludeResponses
    Connects using app-only certificate authentication to retrieve both Purview
    AI compliance metadata and verbatim user prompts + AI responses across the tenant.
.EXAMPLE
    .\ai-prompt-report.ps1 -UserPrincipalName 'alice@contoso.com','bob@contoso.com' -Days 30 -NoLaunch -PassThru
    Scopes collection to specific users for 30 days without launching a browser.
.EXAMPLE
    .\ai-prompt-report.ps1 -DiscoverApp -CertificateSearchPath ~/.local/share/ciaops
    Read-only scan of the tenant for an app that already has the report roles and
    a certificate found in that folder. Recommends one, with the exact commands
    to use or fix it. Nothing is changed.
.EXAMPLE
    .\ai-prompt-report.ps1 -GrantMissingPermissions -AppId 11111111-2222-3333-4444-555555555555 -WhatIf
    Previews which Graph application roles would be added to that app. No sign-in,
    nothing changed. Remove -WhatIf to sign in as an admin, review and type YES.
.EXAMPLE
    .\ai-prompt-report.ps1 -AddCertificateToApp -AppId 11111111-2222-3333-4444-555555555555 -TenantId contoso.onmicrosoft.com
    Adds a new certificate to an existing app (existing certificates are kept)
    and prints the report command that uses it.
.LINK
    https://github.com/directorcia/Office365/blob/master/docs/ai-prompt-report.md
.LINK
    https://github.com/directorcia/Office365/wiki/AI-Prompt-Report
.LINK
    https://learn.microsoft.com/en-us/purview/audit-copilot
.LINK
    https://learn.microsoft.com/en-us/graph/api/resources/security-auditlogquery
.LINK
    https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/api/ai-services/interaction-export/aiinteractionhistory-getallenterpriseinteractions
.NOTES
    CIAOPS - Provided as is, without warranty.
    Source - https://github.com/directorcia/Office365/blob/master/ai-prompt-report.ps1
    PowerShell 7+ recommended (parallel retrieval); Windows PowerShell 5.1 works
    serially. Requires Microsoft.Graph.Authentication.
    Prompt text needs the AiEnterpriseInteraction.Read.All APPLICATION permission
    (delegated is not supported by this API) and a Microsoft 365 Copilot licence
    on each queried user. Copilot Studio agent conversations are not returned by
    this API; use -IncludePurviewAudit for their metadata.

    Version 1.6.0
    - The default is to obtain verbatim prompt text. When no certificate or
      secret is supplied, or the current Graph session is delegated, or an
      app-only session does not list AiEnterpriseInteraction.Read.All, the
      script runs app and certificate discovery without asking first.
      Windows certificate stores, the script folder, and -CertificateSearchPath
      are searched.
    - One or more ready apps (every prompt role and a local certificate) are
      ranked read-only / least-privilege first. The best one is used
      automatically, any delegated session is disconnected, and the report
      continues app-only in the same run. The app and the reason are printed.
      A high-privilege app is never auto-selected; an interactive host is
      asked, and the default answer is No.
    - If nothing is usable, discovery results and the ACTION NEEDED notice are
      printed, then "Continue without prompt text?" (default No), as in 1.5.0.
    - -NoAutoDiscover restores the 1.5.0 discovery question.
      -SkipInteractionHistory skips discovery. -DiscoverApp still stops after
      the scan unless you accept an app. -UseDeviceCode is still supported for
      the read-only discovery sign-in.
    - A non-interactive host still discovers when the current session can read
      app registrations, or when -UseDeviceCode is passed. If discovery needs
      an interactive sign-in that cannot happen, the script exits 1 and does
      not write a metadata-only report.
    - Discovery sign-in stays read-only (Application.Read.All). -CreateApp,
      -GrantMissingPermissions and -AddCertificateToApp stay explicit and are
      never invoked automatically.
    - metadata.appSelection is Supplied, AutoDiscovered, ReusedSession, or
      Delegated. Certificate passwords and client secrets are never printed.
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

    [switch]$IncludePurviewAudit,

    [switch]$SkipInteractionHistory,

    [switch]$AllUsers,

    [ValidateRange(1, 30)]
    [int]$ThrottleLimit = 8,

    [ValidateRange(0, 180)]
    [int]$ChunkDays = 0,

    [ValidateRange(1, 10000)]
    [int]$MaxUsers = 500,

    [ValidateRange(1, 60)]
    [int]$PollIntervalSeconds = 5,

    [ValidateRange(0, 86400)]
    [int]$QueryTimeoutSeconds = 1800,

    [switch]$CreateApp,

    [ValidatePattern('\S')]
    [string]$AppName = 'CIAOPS-AIPromptReport-ReadOnly',

    [ValidatePattern('\S')]
    [string]$CertificateOutputPath,

    [switch]$UseDeviceCode,

    [switch]$DiscoverApp,

    [switch]$NoAutoDiscover,

    [string[]]$CertificateSearchPath,

    [switch]$GrantMissingPermissions,

    [switch]$AddCertificateToApp,

    [ValidatePattern('^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$')]
    [string]$AppId,

    [switch]$NoLaunch,

    [switch]$NoPromptExport,

    [switch]$PassThru
)

$script:AiPromptReportVersion = '1.6.0'
$script:AiPromptReportDirectory = if (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) { $PSScriptRoot } else { (Get-Location).ProviderPath }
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

            Write-PromptNote -Indent 6 -Message "Graph asked us to slow down; waiting $retrySeconds s, then retrying (attempt $attempt of $MaxAttempts)."
            # Jitter stops parallel workers retrying in lock-step after a shared 429.
            Invoke-ReportWait -Seconds $retrySeconds -Milliseconds (Get-Random -Minimum 0 -Maximum 750)
        }
    }
}

# Follows Microsoft Graph OData @odata.nextLink pagination with loop and host protection.
function Get-GraphCollection {
    param(
        [Parameter(Mandatory)][string]$Uri,
        [ValidatePattern('\S')]
        [string]$AllowedHost = 'graph.microsoft.com',
        [ValidateRange(1, 10)]
        [int]$MaxAttempts = 4
    )

    $visitedUris = [System.Collections.Generic.HashSet[string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )

    do {
        if (-not $visitedUris.Add($Uri)) {
            throw "Microsoft Graph returned a repeated pagination URL: $Uri"
        }

        Assert-SafeGraphUri -Uri $Uri -AllowedHost $AllowedHost

        $response = Invoke-GraphRequestWithRetry -Uri $Uri -Method 'GET' -AllowedHost $AllowedHost -MaxAttempts $MaxAttempts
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
    $pemExtension = [System.IO.Path]::GetExtension($resolvedPath).ToLowerInvariant()
    if ($pemExtension -in @('.pem', '.crt')) {
        $x509Type = [System.Security.Cryptography.X509Certificates.X509Certificate2]
        if (-not $x509Type.GetMethod('CreateFromPemFile')) { throw "PEM certificate files ('$resolvedPath') need PowerShell 7 or later." }
        $pemSecret = if (-not [string]::IsNullOrWhiteSpace($PasswordEnvironmentVariable)) { [Environment]::GetEnvironmentVariable($PasswordEnvironmentVariable) } else { $null }
        $pemCert = if ([string]::IsNullOrEmpty($pemSecret)) { $x509Type::CreateFromPemFile($resolvedPath) } else { $x509Type::CreateFromEncryptedPemFile($resolvedPath, $pemSecret) }
        # Re-import through PKCS#12 so the private key is persisted and usable for sign-in on every platform.
        $pemFlags = [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable
        return $x509Type::new($pemCert.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Pfx, ''), '', $pemFlags)
    }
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
        [System.Security.Cryptography.X509Certificates.X509Certificate2]$CertObject,
        [switch]$OmitPurviewAudit,
        [switch]$DeviceCode
    )

    $requiredCommands = @('Connect-MgGraph', 'Invoke-MgGraphRequest', 'Get-MgContext', 'Disconnect-MgGraph')
    $missingCommands = @(
        $requiredCommands | Where-Object { -not (Get-Command $_ -ErrorAction SilentlyContinue) }
    )
    if ($missingCommands.Count -gt 0) {
        throw "Microsoft.Graph.Authentication is required (missing: $($missingCommands -join ', ')). Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser"
    }

    $wantsAppOnly = ($null -ne $CertObject) -or
        (-not [string]::IsNullOrWhiteSpace($CertThumbprint)) -or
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
        if ($null -ne $CertObject) {
            $connectParams.Certificate = $CertObject
        }
        elseif (-not [string]::IsNullOrWhiteSpace($CertThumbprint)) {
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
        if ($DeviceCode) { $connectParams.UseDeviceCode = $true }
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
        [switch]$SubmitOnly,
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

    if ($SubmitOnly) {
        return [pscustomobject]@{
            QueryId = $queryId
            Status  = [string](Get-SafePropertyValue -InputObject $queryObj -Name 'status')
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
    <p class="muted">Tenant: $(& $encode $Metadata.tenantId) ($(& $encode $Metadata.environment)) | Auth: $(& $encode $Metadata.authenticationMode) ($(& $encode $Metadata.authenticatedAs)) | App: $(& $encode $Metadata.applicationName) | App selection: $(& $encode $Metadata.appSelection) | Prompt text collected: $(& $encode $Metadata.promptTextCollected) | Window: $(& $encode $Metadata.filterStartDateTimeUtc) to $(& $encode $Metadata.filterEndDateTimeUtc)</p>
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
# ---------------------------------------------------------------------------
# Console presentation helpers (consistent headers, status lines and notices)
# ---------------------------------------------------------------------------

# Prints a section header such as "[2/4] Retrieve prompts" followed by a thin rule.
function Write-PromptHeader {
    param(
        [Parameter(Mandatory)][string]$Title,
        [string]$Step
    )
    Clear-PromptInlineStatus
    $text = if ($Step) { "[$Step] $Title" } else { $Title }
    Write-PromptConsole ''
    Write-PromptConsole "  $text" -Color Cyan
    Write-PromptConsole ("  " + ('-' * [Math]::Min(66, [Math]::Max(20, $text.Length + 2)))) -Color DarkCyan
}

# Prints a green success line.
function Write-PromptOk {
    param([Parameter(Mandatory)][string]$Message, [int]$Indent = 4)
    Clear-PromptInlineStatus
    Write-PromptConsole ("{0}[OK] {1}" -f (' ' * $Indent), $Message) -Color Green
}

# Prints a red error line.
function Write-PromptError {
    param([Parameter(Mandatory)][string]$Message, [int]$Indent = 4)
    Clear-PromptInlineStatus
    Write-PromptConsole ("{0}[X] {1}" -f (' ' * $Indent), $Message) -Color Red
}

# Prints a dim informational line (hints, secondary detail).
function Write-PromptNote {
    param([Parameter(Mandatory)][string]$Message, [int]$Indent = 4)
    Clear-PromptInlineStatus
    Write-PromptConsole ("{0}{1}" -f (' ' * $Indent), $Message) -Color DarkGray
}

# Prints a framed banner (title and optional subtitle).
function Write-PromptBanner {
    param([Parameter(Mandatory)][string]$Title, [string]$Subtitle, [System.ConsoleColor]$Color = [System.ConsoleColor]::Cyan)
    $rule = '  ' + ('=' * 66)
    Write-PromptConsole ''
    Write-PromptConsole $rule -Color $Color
    Write-PromptConsole "   $Title" -Color $Color
    Write-PromptConsole $rule -Color $Color
    if ($Subtitle) { Write-PromptConsole "   $Subtitle" -Color Gray }
}

# Formats a UTC timestamp as local time (with offset) plus UTC, e.g. "2026-12-02 09:31 +11:00 (2026-12-01 22:31 UTC)".
function Format-PromptWindowTime {
    param([Parameter(Mandatory)][datetime]$Utc)
    $local = $Utc.ToLocalTime()
    return '{0} {1} ({2} UTC)' -f $local.ToString('yyyy-MM-dd HH:mm'), $local.ToString('zzz'), $Utc.ToString('yyyy-MM-dd HH:mm')
}

# Shows a clear, numbered "what is missing / why / how to fix" notice when prompt text cannot be read.
# Returns the Australia/Sydney time zone (IANA name on Linux / PowerShell 7; Windows Id on Windows PowerShell 5.1).
function Get-PromptReportSydneyTimeZone {
    if ($null -ne $script:PromptReportSydneyTimeZone) {
        return $script:PromptReportSydneyTimeZone
    }
    $errors = [System.Collections.Generic.List[string]]::new()
    foreach ($id in @('Australia/Sydney', 'AUS Eastern Standard Time')) {
        try {
            $script:PromptReportSydneyTimeZone = [TimeZoneInfo]::FindSystemTimeZoneById($id)
            return $script:PromptReportSydneyTimeZone
        }
        catch {
            $errors.Add("${id}: $($_.Exception.Message)")
        }
    }
    throw "Cannot resolve the Australia/Sydney time zone on this computer. Tried: $($errors -join '; ')."
}

# Converts a UTC ISO timestamp into Sydney-local and UTC display strings used in the prompt exports.
function ConvertTo-PromptExportTime {
    param([string]$UtcIso)

    $blank = [pscustomobject]@{
        Sydney  = ''
        Utc     = ''
        SortUtc = [datetime]::MinValue
    }
    if ([string]::IsNullOrWhiteSpace($UtcIso)) {
        return $blank
    }

    [DateTimeOffset]$dto = [DateTimeOffset]::MinValue
    $styles = [System.Globalization.DateTimeStyles]::AssumeUniversal -bor [System.Globalization.DateTimeStyles]::AdjustToUniversal
    if (-not [DateTimeOffset]::TryParse($UtcIso.Trim(), [System.Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$dto)) {
        return [pscustomobject]@{
            Sydney  = ''
            Utc     = $UtcIso.Trim()
            SortUtc = [datetime]::MinValue
        }
    }

    $utc = $dto.ToUniversalTime()
    $local = [TimeZoneInfo]::ConvertTime($utc, (Get-PromptReportSydneyTimeZone))
    $sydney = '{0} {1}' -f $local.ToString('yyyy-MM-dd HH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture), $local.ToString('zzz')
    $utcText = $utc.ToString('yyyy-MM-dd HH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture) + ' UTC'
    return [pscustomobject]@{
        Sydney  = $sydney
        Utc     = $utcText
        SortUtc = $utc.UtcDateTime
    }
}

# Prefixes a leading Excel formula character so the cell is treated as text. Does not otherwise change the value.
function Protect-CsvFormulaValue {
    param([AllowNull()][string]$Value)
    if ([string]::IsNullOrEmpty($Value)) {
        return [string]$Value
    }
    $first = $Value[0]
    if ($first -eq '=' -or $first -eq '+' -or $first -eq '-' -or $first -eq '@') {
        return "'" + $Value
    }
    return $Value
}

# Returns an RFC 4180 quoted CSV field (embedded quotes are doubled). The value is not flattened or trimmed.
function ConvertTo-QuotedCsvField {
    param([AllowNull()][string]$Value)
    $text = if ($null -eq $Value) { '' } else { [string]$Value }
    return '"' + $text.Replace('"', '""') + '"'
}

# Writes the prompts-only CSV and plain-text files. Returns the number of user prompts written.
function Export-AiPromptTextFiles {
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][AllowNull()][object[]]$Prompts,
        [Parameter(Mandatory)][string]$CsvPath,
        [Parameter(Mandatory)][string]$TxtPath
    )

    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($p in @($Prompts)) {
        if ($null -eq $p) { continue }
        $available = if ($null -ne $p.PSObject.Properties['promptTextAvailable']) {
            [bool]$p.promptTextAvailable
        }
        else {
            -not [string]::IsNullOrWhiteSpace([string]$p.promptText)
        }
        if (-not $available) { continue }

        $when = ConvertTo-PromptExportTime -UtcIso ([string]$p.timestampUtc)
        $app = [string]$p.appHostFriendly
        if ([string]::IsNullOrWhiteSpace($app)) { $app = [string]$p.appHost }
        if ([string]::IsNullOrWhiteSpace($app)) { $app = [string]$p.workload }

        $rows.Add([pscustomobject]@{
                SortUtc     = $when.SortUtc
                DateTime    = $when.Sydney
                DateTimeUtc = $when.Utc
                User        = [string]$p.userPrincipalName
                DisplayName = [string]$p.userDisplayName
                AppHost     = $app
                Prompt      = [string]$p.promptText
            })
    }

    $ordered = @($rows | Sort-Object SortUtc, User)
    $utf8Bom = [System.Text.UTF8Encoding]::new($true)
    $crlf = "`r`n"

    $csv = [System.Text.StringBuilder]::new()
    $headers = @('DateTime', 'DateTimeUtc', 'User', 'DisplayName', 'App/Host', 'Prompt')
    [void]$csv.Append((($headers | ForEach-Object { ConvertTo-QuotedCsvField $_ }) -join ','))
    foreach ($r in $ordered) {
        $fields = @(
            (ConvertTo-QuotedCsvField -Value $r.DateTime),
            (ConvertTo-QuotedCsvField -Value $r.DateTimeUtc),
            (ConvertTo-QuotedCsvField -Value (Protect-CsvFormulaValue -Value $r.User)),
            (ConvertTo-QuotedCsvField -Value (Protect-CsvFormulaValue -Value $r.DisplayName)),
            (ConvertTo-QuotedCsvField -Value (Protect-CsvFormulaValue -Value $r.AppHost)),
            (ConvertTo-QuotedCsvField -Value (Protect-CsvFormulaValue -Value $r.Prompt))
        )
        [void]$csv.Append($crlf)
        [void]$csv.Append(($fields -join ','))
    }
    [void]$csv.Append($crlf)
    [System.IO.File]::WriteAllText($CsvPath, $csv.ToString(), $utf8Bom)

    $txt = [System.Text.StringBuilder]::new()
    $separator = ('-' * 72)
    $blockIndex = 0
    foreach ($r in $ordered) {
        if ($blockIndex -gt 0) { [void]$txt.Append($crlf) }
        $blockIndex++
        [void]$txt.Append(('{0} | {1} | {2}' -f $r.DateTime, $r.User, $r.AppHost))
        [void]$txt.Append($crlf)
        [void]$txt.Append([string]$r.Prompt)
        [void]$txt.Append($crlf)
        [void]$txt.Append($crlf)
        [void]$txt.Append($separator)
        [void]$txt.Append($crlf)
    }
    [System.IO.File]::WriteAllText($TxtPath, $txt.ToString(), $utf8Bom)

    return $ordered.Count
}

function Write-PromptAppPermissionNotice {
    param(
        [Parameter(Mandatory)][ValidateSet('NoApp', 'Delegated', 'MissingRole', 'Forbidden')][string]$Reason,
        [string]$TenantId,
        [string]$ClientId,
        [AllowNull()][System.Collections.Generic.List[string]]$WarningList,
        [switch]$DiscoveryAlreadyRan
    )

    $missing = switch ($Reason) {
        'NoApp'       { 'No app / certificate supplied - would sign in as a user.' }
        'Delegated'   { 'This is a signed-in user (delegated) session.' }
        'MissingRole' { 'The app has no AiEnterpriseInteraction.Read.All permission.' }
        'Forbidden'   { 'Graph refused access (403, not a licence error).' }
    }
    if ($null -ne $WarningList) {
        $summary = "Prompt text unavailable: $missing"
        if (-not $WarningList.Contains($summary)) { $WarningList.Add($summary) }
    }

    $rule = '  ' + ('-' * 66)
    Write-PromptConsole ''
    Write-PromptConsole $rule -Color Yellow
    Write-PromptConsole '  [!] ACTION NEEDED - prompt text cannot be read with this sign-in' -Color Yellow
    Write-PromptConsole $rule -Color Yellow
    Write-PromptField -Indent 4 -Label 'What is missing' -Value $missing -Color Yellow
    if (-not [string]::IsNullOrWhiteSpace($ClientId)) { Write-PromptField -Indent 4 -Label 'App (client) ID' -Value $ClientId }
    if (-not [string]::IsNullOrWhiteSpace($TenantId)) { Write-PromptField -Indent 4 -Label 'Tenant ID' -Value $TenantId }
    Write-PromptField -Indent 4 -Label 'Why' -Value 'Microsoft only offers AiEnterpriseInteraction.Read.All as an APPLICATION'
    Write-PromptConsole '                               permission. Signed-in (delegated) access is not supported for' -Color Gray
    Write-PromptConsole '                               this API, so an app registration with a certificate is needed.' -Color Gray
    Write-PromptConsole ''
    Write-PromptConsole '    How to fix (choose one):' -Color White
    Write-PromptConsole '      1. Look for an app and certificate you already have (read-only, nothing is changed):' -Color Gray
    Write-PromptConsole '           .\ai-prompt-report.ps1 -DiscoverApp -CertificateSearchPath <folder with .pfx/.cer files>' -Color Cyan
    Write-PromptConsole '      2. Let this script create the app for you (one-off, needs an admin sign-in):' -Color Gray
    Write-PromptConsole '           .\ai-prompt-report.ps1 -CreateApp -WhatIf    # preview only' -Color Cyan
    Write-PromptConsole '           .\ai-prompt-report.ps1 -CreateApp            # create it' -Color Cyan
    Write-PromptConsole '      3. Or add the permission to an app you already have (Entra admin center):' -Color Gray
    Write-PromptConsole '           App registrations > your app > API permissions > Add a permission >' -Color Gray
    Write-PromptConsole '           Microsoft Graph > Application permissions > AiEnterpriseInteraction.Read.All' -Color Gray
    Write-PromptConsole '           > Grant admin consent for the tenant' -Color Gray
    if (-not [string]::IsNullOrWhiteSpace($ClientId)) {
        Write-PromptConsole "           https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationMenuBlade/~/CallAnAPI/appId/$ClientId" -Color Cyan
    }
    Write-PromptConsole '      4. Then run the report with that app:' -Color Gray
    Write-PromptConsole '           .\ai-prompt-report.ps1 -TenantId <tenant> -ClientId <app id> `' -Color Cyan
    Write-PromptConsole '               -CertificatePath <file.pfx> -CertificatePasswordEnvironmentVariable <ENVVAR>' -Color Cyan
    Write-PromptConsole ''
    Write-PromptNote 'Also required: a Microsoft 365 Copilot licence on every user you want to report on.'
    if ($DiscoveryAlreadyRan) {
        Write-PromptNote 'Discovery already ran in this session. The result is printed above. Nothing in the tenant was changed.'
    }
    Write-PromptNote 'Prompt text will not be collected with this sign-in. The script stops unless you confirm a metadata-only report, or you passed -SkipInteractionHistory.'
    Write-PromptConsole $rule -Color Yellow
}

# ---------------------------------------------------------------------------
# Parallel retrieval helpers (Graph AI Interaction History export)
# ---------------------------------------------------------------------------

# Fetches every interaction for ONE user and ONE date window. Safe to run inside a ForEach-Object -Parallel runspace.
function Get-UserInteractionResult {
    param(
        [Parameter(Mandatory)][string]$GraphRoot,
        [Parameter(Mandatory)][string]$AllowedHost,
        [Parameter(Mandatory)][string]$PathId,
        [Parameter(Mandatory)][string]$EncodedFilter,
        [int]$MaxAttempts = 8
    )

    $uri = "$GraphRoot/v1.0/copilot/users/$([uri]::EscapeDataString($PathId))/interactionHistory/getAllEnterpriseInteractions?`$top=100&`$filter=$EncodedFilter"
    try {
        $items = @(Get-GraphCollection -Uri $uri -AllowedHost $AllowedHost -MaxAttempts $MaxAttempts)
        return [pscustomobject]@{ Items = $items; StatusCode = $null; Error = ''; Unlicensed = $false }
    }
    catch {
        $details = if ($null -ne $_.ErrorDetails) { [string]$_.ErrorDetails.Message } else { '' }
        $code = Get-GraphErrorStatusCode -ErrorRecord $_
        # Graph answers HTTP 403 "does not have a valid Copilot license" for unlicensed users, so a 403 alone is NOT a permission problem.
        $noLicence = ($code -in @(403, 404, 412)) -and (("$($_.Exception.Message) $details") -match 'valid Copilot license|Copilot license|no mailbox|mailbox')
        return [pscustomobject]@{
            Items      = @()
            StatusCode = $code
            Error      = [string]$_.Exception.Message
            Unlicensed = [bool]$noLicence
        }
    }
}

# Resolves one UPN / object id to its directory record. Safe inside ForEach-Object -Parallel runspaces.
function Get-UserDirectoryRecord {
    param(
        [Parameter(Mandatory)][string]$GraphRoot,
        [Parameter(Mandatory)][string]$AllowedHost,
        [Parameter(Mandatory)][string]$Identity
    )

    $rid = ''
    $rupn = $Identity
    $rdisp = ''
    if ($Identity -match '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$') { $rid = $Identity; $rupn = '' }
    try {
        $uInfo = Invoke-GraphRequestWithRetry -Uri "$GraphRoot/v1.0/users/$([uri]::EscapeDataString($Identity))?`$select=id,userPrincipalName,displayName" -Method 'GET' -AllowedHost $AllowedHost -MaxAttempts 8
        $rid = [string](Get-SafePropertyValue -InputObject $uInfo -Name 'id')
        $rupn = [string](Get-SafePropertyValue -InputObject $uInfo -Name 'userPrincipalName')
        $rdisp = [string](Get-SafePropertyValue -InputObject $uInfo -Name 'displayName')
    }
    catch {
        Write-Debug "Optional user profile lookup for '$Identity' skipped: $($_.Exception.Message)"
    }
    return [pscustomobject]@{ UserId = $rid; UserPrincipalName = $rupn; DisplayName = $rdisp }
}

# Lists users who hold a Microsoft 365 Copilot licence (one paged /users call) so only users who can have prompts are queried.
function Get-CopilotLicensedUser {
    param(
        [Parameter(Mandatory)][string]$GraphRoot,
        [Parameter(Mandatory)][string]$AllowedHost,
        [switch]$AllEnabledUsers,
        [int]$Cap = 500,
        [AllowNull()][System.Collections.Generic.List[string]]$WarningList
    )

    $skuIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $skuNames = [System.Collections.Generic.List[string]]::new()
    $mode = 'CopilotLicensed'

    if (-not $AllEnabledUsers) {
        try {
            foreach ($sku in @(Get-GraphCollection -Uri "$GraphRoot/v1.0/subscribedSkus" -AllowedHost $AllowedHost)) {
                $part = [string](Get-SafePropertyValue -InputObject $sku -Name 'skuPartNumber')
                $planHit = $false
                foreach ($plan in @(Get-SafePropertyValue -InputObject $sku -Name 'servicePlans')) {
                    if ([string](Get-SafePropertyValue -InputObject $plan -Name 'servicePlanName') -match '^M365_COPILOT|COPILOT_BUSINESS_CHAT') { $planHit = $true; break }
                }
                if ($planHit -or $part -match 'COPILOT') {
                    $id = [string](Get-SafePropertyValue -InputObject $sku -Name 'skuId')
                    if ($id -and $skuIds.Add($id)) { $skuNames.Add($part) }
                }
            }
        }
        catch {
            Write-PromptWarning -Indent 4 -WarningList $WarningList -Message "Could not read tenant licences (/subscribedSkus): $($_.Exception.Message). Querying all enabled member users instead."
        }
        if ($skuIds.Count -eq 0) {
            $mode = 'AllEnabledMembers'
            if ($null -ne $WarningList) { Write-PromptWarning -Indent 4 -WarningList $WarningList -Message 'No Microsoft 365 Copilot SKU found in the tenant; querying all enabled member users (expect HTTP 403/404/412 for unlicensed users).' }
        }
    }
    else {
        $mode = 'AllEnabledMembers'
    }

    $users = [System.Collections.Generic.List[object]]::new()
    $directoryMap = @{}
    $usersUri = "$GraphRoot/v1.0/users?`$select=id,userPrincipalName,displayName,accountEnabled,userType,assignedLicenses&`$top=999"
    foreach ($u in Get-GraphCollection -Uri $usersUri -AllowedHost $AllowedHost) {
        $include = $false
        if ($mode -eq 'CopilotLicensed') {
            foreach ($lic in @(Get-SafePropertyValue -InputObject $u -Name 'assignedLicenses')) {
                if ($skuIds.Contains([string](Get-SafePropertyValue -InputObject $lic -Name 'skuId'))) { $include = $true; break }
            }
        }
        else {
            $include = ((Get-SafePropertyValue -InputObject $u -Name 'accountEnabled') -eq $true) -and
                ([string](Get-SafePropertyValue -InputObject $u -Name 'userType') -ieq 'Member')
        }
        if (-not $include) { continue }
        $rec = [pscustomobject]@{
            UserId            = [string](Get-SafePropertyValue -InputObject $u -Name 'id')
            UserPrincipalName = [string](Get-SafePropertyValue -InputObject $u -Name 'userPrincipalName')
            DisplayName       = [string](Get-SafePropertyValue -InputObject $u -Name 'displayName')
        }
        $users.Add($rec)
        $dir = [pscustomobject]@{ Id = $rec.UserId; UserPrincipalName = $rec.UserPrincipalName; DisplayName = $rec.DisplayName }
        if ($rec.UserId) { $directoryMap[$rec.UserId.ToLowerInvariant()] = $dir }
        if ($rec.UserPrincipalName) { $directoryMap[$rec.UserPrincipalName.ToLowerInvariant()] = $dir }
    }

    $truncated = $false
    if ($users.Count -gt $Cap) {
        $truncated = $true
        Write-PromptWarning -Indent 4 -WarningList $WarningList -Message "Found $($users.Count) eligible users; only the first $Cap are queried (-MaxUsers). Raise -MaxUsers or scope with -UserPrincipalName."
        $users = [System.Collections.Generic.List[object]]::new(@($users | Select-Object -First $Cap))
    }

    return [pscustomobject]@{
        Mode         = $mode
        SkuNames     = $skuNames.ToArray()
        Users        = $users
        DirectoryMap = $directoryMap
        Truncated    = $truncated
    }
}

# Splits the report window into chunks so a few heavy users can still be fetched in parallel.
function Get-InteractionWindowFilter {
    param(
        [Parameter(Mandatory)][datetime]$StartUtc,
        [Parameter(Mandatory)][datetime]$EndUtc,
        [Parameter(Mandatory)][int]$UserCount,
        [int]$Throttle = 8,
        [int]$ChunkDays = 0
    )

    $spanDays = ($EndUtc - $StartUtc).TotalDays
    if ($ChunkDays -le 0) {
        # Auto: only split when there are fewer users than parallel workers.
        if ($UserCount -ge $Throttle -or $spanDays -le 2) {
            $ChunkDays = [int][Math]::Ceiling($spanDays) + 1
        }
        else {
            $targetUnits = [Math]::Max(2, $Throttle * 2)
            $chunksPerUser = [int][Math]::Ceiling($targetUnits / [Math]::Max(1, $UserCount))
            $ChunkDays = [Math]::Max(1, [int][Math]::Ceiling($spanDays / $chunksPerUser))
        }
    }

    $fmt = 'yyyy-MM-ddTHH:mm:ssZ'
    $ci = [System.Globalization.CultureInfo]::InvariantCulture
    $filters = [System.Collections.Generic.List[string]]::new()
    $cursor = $StartUtc
    $first = $true
    while ($cursor -lt $EndUtc) {
        $to = if ($cursor.AddDays($ChunkDays) -lt $EndUtc) { $cursor.AddDays($ChunkDays) } else { $EndUtc }
        # Later chunks start 1s early (the API filter is strictly gt/lt); duplicates are removed by id afterwards.
        $from = if ($first) { $cursor } else { $cursor.AddSeconds(-1) }
        $clause = "createdDateTime gt $($from.ToString($fmt, $ci)) and createdDateTime lt $($to.ToString($fmt, $ci))"
        $filters.Add([uri]::EscapeDataString($clause))
        $cursor = $to
        $first = $false
    }
    return [pscustomobject]@{ ChunkDays = $ChunkDays; EncodedFilters = $filters.ToArray() }
}

# Builds the source text of every helper a ForEach-Object -Parallel runspace needs (runspaces do not inherit script functions).
function Get-ParallelWorkerPrelude {
    $fnNames = 'Get-SafePropertyValue', 'Assert-SafeGraphUri', 'Get-GraphErrorStatusCode', 'Get-GraphRetryDelay',
        'Invoke-ReportWait', 'Invoke-GraphRequestWithRetry', 'Get-GraphCollection', 'Get-UserInteractionResult', 'Get-UserDirectoryRecord'
    return (($fnNames | ForEach-Object { "function $_ {`n" + (Get-Command -Name $_ -CommandType Function).Definition + "`n}" }) -join "`n") +
        "`nfunction Write-PromptWarning { param([string]`$Message,[int]`$Indent,`$WarningList) Write-Verbose `$Message }`nfunction Write-PromptNote { param([string]`$Message,[int]`$Indent) Write-Verbose `$Message }`n"
}

# Resolves explicit -UserPrincipalName values to directory records (parallel on PowerShell 7+).
function Resolve-ExplicitUser {
    param(
        [Parameter(Mandatory)][string]$GraphRoot,
        [Parameter(Mandatory)][string]$AllowedHost,
        [Parameter(Mandatory)][string[]]$Identities,
        [int]$Throttle = 8
    )

    if ($PSVersionTable.PSVersion.Major -ge 7 -and $Identities.Count -gt 2 -and $Throttle -gt 1) {
        $prelude = Get-ParallelWorkerPrelude
        return @($Identities | ForEach-Object -ThrottleLimit $Throttle -Parallel {
            . ([scriptblock]::Create($using:prelude))
            Get-UserDirectoryRecord -GraphRoot $using:GraphRoot -AllowedHost $using:AllowedHost -Identity $_
        })
    }
    return @($Identities | ForEach-Object { Get-UserDirectoryRecord -GraphRoot $GraphRoot -AllowedHost $AllowedHost -Identity $_ })
}

# Retrieves AI interactions for many users in parallel (PowerShell 7+) or serially (Windows PowerShell 5.1).
function Get-AiInteractionEntry {
    param(
        [Parameter(Mandatory)][string]$GraphRoot,
        [Parameter(Mandatory)][string]$AllowedHost,
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Users,
        [Parameter(Mandatory)][datetime]$StartUtc,
        [Parameter(Mandatory)][datetime]$EndUtc,
        [int]$Throttle = 8,
        [int]$ChunkDays = 0,
        [AllowNull()][System.Collections.Generic.List[string]]$WarningList
    )

    $entries = [System.Collections.Generic.List[object]]::new()
    $unlicensed = [System.Collections.Generic.List[string]]::new()
    $failures = 0
    $succeeded = $false
    $deniedCode = $null

    $userList = @($Users | Where-Object { $_ })
    if ($userList.Count -eq 0) {
        return [pscustomobject]@{ Entries = $entries; Succeeded = $false; DeniedCode = $null; Unlicensed = $unlicensed; Failures = 0; Units = 0; ChunkDays = 0; Parallel = $false }
    }

    $windows = Get-InteractionWindowFilter -StartUtc $StartUtc -EndUtc $EndUtc -UserCount $userList.Count -Throttle $Throttle -ChunkDays $ChunkDays
    $units = [System.Collections.Generic.List[object]]::new()
    foreach ($usr in $userList) {
        $pathId = if (-not [string]::IsNullOrWhiteSpace([string]$usr.UserId)) { [string]$usr.UserId } else { [string]$usr.UserPrincipalName }
        if ([string]::IsNullOrWhiteSpace($pathId)) { continue }
        foreach ($f in $windows.EncodedFilters) {
            $units.Add([pscustomobject]@{ User = $usr; PathId = $pathId; Filter = $f })
        }
    }

    # Canary: probe the first few users serially so a genuinely missing permission fails fast (instead of N times in parallel).
    # An unlicensed user also returns HTTP 403, so keep probing until a user gives a definitive answer.
    $results = [System.Collections.Generic.List[object]]::new()
    $probeCount = [Math]::Min(3, $units.Count)
    for ($pi = 0; $pi -lt $probeCount; $pi++) {
        $probeUnit = $units[$pi]
        $probe = Get-UserInteractionResult -GraphRoot $GraphRoot -AllowedHost $AllowedHost -PathId $probeUnit.PathId -EncodedFilter $probeUnit.Filter
        if ($probe.StatusCode -in @(401, 403) -and -not $probe.Unlicensed) {
            return [pscustomobject]@{ Entries = $entries; Succeeded = $false; DeniedCode = [int]$probe.StatusCode; Unlicensed = $unlicensed; Failures = 1; Units = $units.Count; ChunkDays = $windows.ChunkDays; Parallel = $false }
        }
        $results.Add([pscustomobject]@{ Unit = $probeUnit; Result = $probe })
        if ($null -eq $probe.StatusCode -or -not $probe.Unlicensed) { $probeCount = $pi + 1; break }
    }
    $probed = $results.Count
    $remaining = @($units | Select-Object -Skip $probed)

    $useParallel = ($PSVersionTable.PSVersion.Major -ge 7) -and ($Throttle -gt 1) -and ($remaining.Count -gt 1)
    $total = $units.Count
    $done = $probed
    if ($useParallel) {
        $prelude = Get-ParallelWorkerPrelude
        $remaining | ForEach-Object -ThrottleLimit $Throttle -Parallel {
            . ([scriptblock]::Create($using:prelude))
            $r = Get-UserInteractionResult -GraphRoot $using:GraphRoot -AllowedHost $using:AllowedHost -PathId $_.PathId -EncodedFilter $_.Filter
            [pscustomobject]@{ Unit = $_; Result = $r }
        } | ForEach-Object {
            $results.Add($_)
            $done++
            if (($done % 10) -eq 0 -or $done -eq $total) {
                Write-Progress -Activity 'Retrieving AI interaction history' -Status "$done of $total request unit(s)" -PercentComplete ([int](100 * $done / $total))
            }
        }
        Write-Progress -Activity 'Retrieving AI interaction history' -Completed
    }
    else {
        foreach ($unit in $remaining) {
            $r = Get-UserInteractionResult -GraphRoot $GraphRoot -AllowedHost $AllowedHost -PathId $unit.PathId -EncodedFilter $unit.Filter
            $results.Add([pscustomobject]@{ Unit = $unit; Result = $r })
            $done++
            if (($done % 10) -eq 0 -or $done -eq $total) {
                Write-Progress -Activity 'Retrieving AI interaction history' -Status "$done of $total request unit(s)" -PercentComplete ([int](100 * $done / $total))
            }
        }
        Write-Progress -Activity 'Retrieving AI interaction history' -Completed
    }

    $seen = @{}
    $unlicensedKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $failedKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($row in $results) {
        $usr = $row.Unit.User
        $label = if (-not [string]::IsNullOrWhiteSpace([string]$usr.UserPrincipalName)) { [string]$usr.UserPrincipalName } else { $row.Unit.PathId }
        $res = $row.Result
        if ($null -ne $res.StatusCode -or -not [string]::IsNullOrWhiteSpace($res.Error)) {
            if ($res.StatusCode -in @(401, 403) -and -not $res.Unlicensed) { $deniedCode = [int]$res.StatusCode; continue }
            if ($res.Unlicensed -or $res.StatusCode -in @(404, 412)) { if ($unlicensedKeys.Add($label)) { $unlicensed.Add($label) }; continue }
            if ($failedKeys.Add($label)) {
                $failures++
                Write-PromptWarning -Indent 6 -WarningList $WarningList -Message "Interaction history lookup incomplete for '$label': $($res.Error)"
            }
            continue
        }
        $succeeded = $true
        if (-not $seen.ContainsKey($row.Unit.PathId)) { $seen[$row.Unit.PathId] = [System.Collections.Generic.HashSet[string]]::new() }
        foreach ($item in $res.Items) {
            $dedupe = '{0}|{1}|{2}' -f (Get-SafePropertyValue -InputObject $item -Name 'id'), (Get-SafePropertyValue -InputObject $item -Name 'interactionType'), (Get-SafePropertyValue -InputObject $item -Name 'requestId')
            if (-not $seen[$row.Unit.PathId].Add($dedupe)) { continue }
            $entries.Add([pscustomobject]@{
                UserId            = [string]$usr.UserId
                UserPrincipalName = [string]$usr.UserPrincipalName
                UserDisplayName   = [string]$usr.DisplayName
                Interaction       = $item
            })
        }
    }

    return [pscustomobject]@{
        Entries    = $entries
        Succeeded  = $succeeded
        DeniedCode = $deniedCode
        Unlicensed = $unlicensed
        Failures   = $failures
        Units      = $units.Count
        ChunkDays  = $windows.ChunkDays
        Parallel   = $useParallel
    }
}

# ---------------------------------------------------------------------------
# Existing app / certificate discovery (read-only) and app modification helpers
# ---------------------------------------------------------------------------

# Describes the Microsoft Graph application roles the report needs. Satisfiers lists roles that already cover the
# requirement (for example Directory.Read.All can list users), Grant lists the role(s) to add when it is missing.
function Get-PromptReportRoleRequirement {
    param([switch]$WithAudit)

    $list = [System.Collections.Generic.List[object]]::new()
    $list.Add([pscustomobject]@{
            Name       = 'AiEnterpriseInteraction.Read.All'
            Why        = 'Read user prompts and AI responses'
            Satisfiers = @('AiEnterpriseInteraction.Read.All')
            Grant      = @('AiEnterpriseInteraction.Read.All')
        })
    $list.Add([pscustomobject]@{
            Name       = 'User.Read.All'
            Why        = 'List users and resolve names'
            Satisfiers = @('User.Read.All', 'User.ReadWrite.All', 'Directory.Read.All', 'Directory.ReadWrite.All')
            Grant      = @('User.Read.All')
        })
    $list.Add([pscustomobject]@{
            Name       = 'LicenseAssignment.Read.All'
            Why        = 'Find Copilot-licensed users'
            Satisfiers = @('LicenseAssignment.Read.All', 'LicenseAssignment.ReadWrite.All', 'Organization.Read.All', 'Organization.ReadWrite.All', 'Directory.Read.All', 'Directory.ReadWrite.All')
            Grant      = @('LicenseAssignment.Read.All', 'Organization.Read.All')
        })
    if ($WithAudit) {
        $list.Add([pscustomobject]@{
                Name       = 'AuditLogsQuery.Read.All'
                Why        = 'Purview audit search (-IncludePurviewAudit)'
                Satisfiers = @('AuditLogsQuery.Read.All')
                Grant      = @('AuditLogsQuery.Read.All')
            })
        $list.Add([pscustomobject]@{
                Name       = 'InformationProtectionPolicy.Read.All'
                Why        = 'Resolve sensitivity label names'
                Satisfiers = @('InformationProtectionPolicy.Read.All')
                Grant      = @('InformationProtectionPolicy.Read.All')
            })
    }
    return , $list.ToArray()
}

# True when a Graph application role can change data or acts with elevated rights (used to flag risky apps).
function Test-PromptHighPrivilegeRole {
    param([AllowNull()][string]$Role)
    if ([string]::IsNullOrWhiteSpace($Role)) { return $false }
    return ($Role -match '(ReadWrite|FullControl|\.Send$|\.Manage|PrivilegedAccess|AppRoleAssignment|\.Delete|full_access_as_app)')
}

# Scores how much an app name looks like a read-only reporting app (higher is better).
function Get-PromptNameScore {
    param([AllowNull()][string]$Name)
    if ([string]::IsNullOrWhiteSpace($Name)) { return 0 }
    $score = 0
    if ($Name -match '(?i)read[-_ ]?only') { $score += 3 }
    if ($Name -match '(?i)report') { $score += 2 }
    if ($Name -match '(?i)monitor') { $score += 2 }
    if ($Name -match '(?i)audit|maester|assess|insight') { $score += 1 }
    return $score
}

# Converts a Graph customKeyIdentifier (base64 of the SHA-1 thumbprint bytes, or the hex thumbprint itself) to upper-case hex.
function ConvertFrom-PromptKeyIdentifier {
    param([AllowNull()][string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return '' }
    # Some tenants return the 40-character hex thumbprint itself instead of base64 of its bytes.
    if ($Value.Trim() -match '^[0-9A-Fa-f]{40}$') { return $Value.Trim().ToUpperInvariant() }
    try { $bytes = [Convert]::FromBase64String($Value.Trim()) } catch { return '' }
    if ($bytes.Length -eq 40) {
        $ascii = [System.Text.Encoding]::ASCII.GetString($bytes)
        if ($ascii -match '^[0-9A-Fa-f]{40}$') { return $ascii.ToUpperInvariant() }
    }
    return ([System.BitConverter]::ToString($bytes)).Replace('-', '').ToUpperInvariant()
}

# Converts Graph date values (string, DateTime, DateTimeOffset) to a UTC DateTime; returns $null when empty/unparseable.
function ConvertTo-PromptUtcDate {
    param([AllowNull()][object]$Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [DateTimeOffset]) { return $Value.UtcDateTime }
    if ($Value -is [datetime]) {
        if ($Value.Kind -eq [System.DateTimeKind]::Unspecified) { return [datetime]::SpecifyKind($Value, [System.DateTimeKind]::Utc) }
        return $Value.ToUniversalTime()
    }
    $text = ([string]$Value).Trim()
    if ([string]::IsNullOrWhiteSpace($text)) { return $null }
    [DateTimeOffset]$dto = [DateTimeOffset]::MinValue
    if ([DateTimeOffset]::TryParse($text, [System.Globalization.CultureInfo]::InvariantCulture, ([System.Globalization.DateTimeStyles]::AssumeUniversal -bor [System.Globalization.DateTimeStyles]::AdjustToUniversal), [ref]$dto)) {
        return $dto.UtcDateTime
    }
    return $null
}

# Works out which required roles an app already has (directly or through a broader role) and which are missing.
function Get-PromptAppRoleGap {
    param(
        [AllowNull()][AllowEmptyCollection()][string[]]$GrantedRoles,
        [Parameter(Mandatory)][object[]]$Requirements
    )
    $granted = @($GrantedRoles | Where-Object { $_ })
    $satisfied = [System.Collections.Generic.List[object]]::new()
    $missing = [System.Collections.Generic.List[object]]::new()
    foreach ($req in $Requirements) {
        $via = $null
        foreach ($s in @($req.Satisfiers)) {
            if ($granted -contains $s) { $via = $s; break }
        }
        if ($null -ne $via) { $satisfied.Add([pscustomobject]@{ Name = $req.Name; Via = $via }) }
        else { $missing.Add($req) }
    }
    return [pscustomobject]@{
        Satisfied = $satisfied.ToArray()
        Missing   = $missing.ToArray()
    }
}

# Finds certificates this computer can use: Windows certificate stores (with a private key) and certificate files
# (.pfx/.p12/.cer/.crt/.pem) in the given folders. Never prints or stores passwords: a password-protected .pfx is
# matched through a public certificate beside it (same name or same folder) or a thumbprint file name, and its
# password is only requested later, once a match has been chosen.
function Get-PromptLocalCertificate {
    [CmdletBinding()]
    param(
        [string[]]$SearchPath,
        [switch]$SkipStores,
        [int]$MaxFiles = 600
    )

    $isWindowsHost = ($PSVersionTable.PSVersion.Major -lt 6) -or ($IsWindows -eq $true)
    $nowUtc = [datetime]::UtcNow
    $byThumb = @{}
    $notes = [System.Collections.Generic.List[string]]::new()
    $publicCerts = [System.Collections.Generic.List[object]]::new()
    $passwordPfx = [System.Collections.Generic.List[object]]::new()
    $unidentified = [System.Collections.Generic.List[string]]::new()
    $storesScanned = [System.Collections.Generic.List[string]]::new()
    $foldersScanned = [System.Collections.Generic.List[string]]::new()
    $filesScanned = 0

    $getRecord = {
        param([string]$Thumb, $Cert)
        $key = $Thumb.ToUpperInvariant()
        if (-not $byThumb.ContainsKey($key)) {
            $byThumb[$key] = [pscustomobject]@{
                Thumbprint  = $key
                Subject     = $(if ($null -ne $Cert) { [string]$Cert.Subject } else { '(identified from the file name)' })
                NotBefore   = $(if ($null -ne $Cert) { $Cert.NotBefore.ToUniversalTime() } else { $null })
                NotAfter    = $(if ($null -ne $Cert) { $Cert.NotAfter.ToUniversalTime() } else { $null })
                Holders     = [System.Collections.Generic.List[object]]::new()
                PublicFiles = [System.Collections.Generic.List[string]]::new()
            }
        }
        elseif ($null -ne $Cert -and $null -eq $byThumb[$key].NotAfter) {
            $byThumb[$key].Subject = [string]$Cert.Subject
            $byThumb[$key].NotBefore = $Cert.NotBefore.ToUniversalTime()
            $byThumb[$key].NotAfter = $Cert.NotAfter.ToUniversalTime()
        }
        return $byThumb[$key]
    }

    if (-not $SkipStores -and $isWindowsHost) {
        foreach ($storePath in @('Cert:\CurrentUser\My', 'Cert:\LocalMachine\My')) {
            try {
                $storeCerts = @(Get-ChildItem -Path $storePath -ErrorAction Stop)
                $storesScanned.Add($storePath)
                foreach ($c in $storeCerts) {
                    if (-not $c.HasPrivateKey) { continue }
                    $rec = & $getRecord $c.Thumbprint $c
                    $rec.Holders.Add([pscustomobject]@{ Kind = 'Store'; Path = $storePath; NeedsPassword = $false; Confidence = 'Confirmed'; Rank = 1 })
                }
            }
            catch {
                $notes.Add("Could not read $storePath ($($_.Exception.Message))")
            }
        }
    }

    $files = [System.Collections.Generic.List[System.IO.FileInfo]]::new()
    $seenFiles = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($sp in @($SearchPath | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })) {
        $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($sp)
        if (Test-Path -LiteralPath $full -PathType Leaf) {
            $item = Get-Item -LiteralPath $full
            if ($seenFiles.Add($item.FullName)) { $files.Add($item) }
        }
        elseif (Test-Path -LiteralPath $full -PathType Container) {
            $foldersScanned.Add($full)
            $found = Get-ChildItem -LiteralPath $full -File -Recurse -Depth 3 -ErrorAction SilentlyContinue |
                Where-Object { $_.Extension -in @('.pfx', '.p12', '.cer', '.crt', '.pem') -and $_.Length -lt 2MB }
            foreach ($f in $found) {
                if ($seenFiles.Add($f.FullName)) { $files.Add($f) }
            }
        }
        else {
            $notes.Add("Search path '$sp' was not found.")
        }
    }
    if ($files.Count -gt $MaxFiles) {
        $notes.Add("More than $MaxFiles certificate files were found; only the first $MaxFiles were checked. Narrow -CertificateSearchPath.")
        $files = $files.GetRange(0, $MaxFiles)
    }

    foreach ($f in $files) {
        $ext = $f.Extension.ToLowerInvariant()
        $filesScanned++
        try {
            if ($ext -in @('.cer', '.crt', '.pem')) {
                $bytes = [System.IO.File]::ReadAllBytes($f.FullName)
                $asText = [System.Text.Encoding]::ASCII.GetString($bytes)
                if ($asText -match '-----BEGIN ') {
                    $hasKey = $asText -match '-----BEGIN (RSA |EC |ENCRYPTED )?PRIVATE KEY-----'
                    $encKey = $asText -match '-----BEGIN ENCRYPTED PRIVATE KEY-----'
                    $isLeaf = $true
                    foreach ($m in [regex]::Matches($asText, '-----BEGIN CERTIFICATE-----\s*([A-Za-z0-9+/=\s]+?)\s*-----END CERTIFICATE-----')) {
                        $der = [Convert]::FromBase64String(($m.Groups[1].Value -replace '\s', ''))
                        $c = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($der)
                        $rec = & $getRecord $c.Thumbprint $c
                        $rec.PublicFiles.Add($f.FullName)
                        $publicCerts.Add([pscustomobject]@{ Thumbprint = $rec.Thumbprint; Dir = $f.DirectoryName; Stem = [System.IO.Path]::GetFileNameWithoutExtension($f.Name) })
                        if ($hasKey -and $isLeaf) {
                            $rec.Holders.Add([pscustomobject]@{ Kind = 'Pem'; Path = $f.FullName; NeedsPassword = [bool]$encKey; Confidence = 'Likely'; Rank = $(if ($encKey) { 4 } else { 2 }) })
                        }
                        $isLeaf = $false
                        $c.Dispose()
                    }
                }
                else {
                    $c = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($f.FullName)
                    $rec = & $getRecord $c.Thumbprint $c
                    $rec.PublicFiles.Add($f.FullName)
                    $publicCerts.Add([pscustomobject]@{ Thumbprint = $rec.Thumbprint; Dir = $f.DirectoryName; Stem = [System.IO.Path]::GetFileNameWithoutExtension($f.Name) })
                    $c.Dispose()
                }
            }
            else {
                $c = $null
                try { $c = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($f.FullName) } catch { $c = $null }
                if ($null -ne $c) {
                    $rec = & $getRecord $c.Thumbprint $c
                    if ($c.HasPrivateKey) {
                        $rec.Holders.Add([pscustomobject]@{ Kind = 'Pfx'; Path = $f.FullName; NeedsPassword = $false; Confidence = 'Confirmed'; Rank = 2 })
                    }
                    else {
                        $rec.PublicFiles.Add($f.FullName)
                    }
                    $c.Dispose()
                }
                else {
                    $passwordPfx.Add($f)
                }
            }
        }
        catch {
            $notes.Add("Skipped '$($f.Name)': $($_.Exception.Message)")
        }
    }

    foreach ($f in $passwordPfx) {
        $stem = [System.IO.Path]::GetFileNameWithoutExtension($f.Name)
        $dir = $f.DirectoryName
        $paired = @($publicCerts | Where-Object { $_.Dir -eq $dir -and $_.Stem -eq $stem })
        if ($paired.Count -eq 0) {
            $pfxInDir = @($passwordPfx | Where-Object { $_.DirectoryName -eq $dir })
            if ($pfxInDir.Count -eq 1) { $paired = @($publicCerts | Where-Object { $_.Dir -eq $dir }) }
        }
        if ($paired.Count -gt 0) {
            foreach ($p in @($paired | Select-Object -ExpandProperty Thumbprint -Unique)) {
                $rec = & $getRecord $p $null
                $rec.Holders.Add([pscustomobject]@{ Kind = 'Pfx'; Path = $f.FullName; NeedsPassword = $true; Confidence = 'Likely'; Rank = 3 })
            }
        }
        elseif ($stem -match '^[0-9A-Fa-f]{40}$') {
            $rec = & $getRecord $stem $null
            $rec.Holders.Add([pscustomobject]@{ Kind = 'Pfx'; Path = $f.FullName; NeedsPassword = $true; Confidence = 'NameHint'; Rank = 5 })
        }
        else {
            $unidentified.Add($f.FullName)
        }
    }

    $records = foreach ($rec in $byThumb.Values) {
        $holders = @($rec.Holders | Sort-Object Rank)
        $validNow = if ($null -ne $rec.NotAfter) { ($rec.NotBefore -le $nowUtc) -and ($rec.NotAfter -ge $nowUtc) } else { $null }
        [pscustomobject]@{
            Thumbprint  = $rec.Thumbprint
            Subject     = $rec.Subject
            NotBefore   = $rec.NotBefore
            NotAfter    = $rec.NotAfter
            ValidNow    = $validNow
            HasKey      = ($holders.Count -gt 0)
            Holders     = $holders
            BestHolder  = $(if ($holders.Count -gt 0) { $holders[0] } else { $null })
            PublicFiles = @($rec.PublicFiles)
        }
    }

    return [pscustomobject]@{
        Certificates   = @($records | Sort-Object @{ Expression = { if ($null -ne $_.NotAfter) { $_.NotAfter.Ticks } else { 0 } }; Descending = $true })
        Unidentified   = $unidentified.ToArray()
        Notes          = $notes.ToArray()
        StoresScanned  = $storesScanned.ToArray()
        FoldersScanned = $foldersScanned.ToArray()
        FilesScanned   = $filesScanned
    }
}

# Reads every app registration owned by the tenant, plus which Microsoft Graph application roles each one has been
# granted (read-only). Uses one appRoleAssignedTo call on the Microsoft Graph service principal when possible and
# falls back to per-app appRoleAssignments when that is refused.
function Get-PromptTenantAppInventory {
    param(
        [Parameter(Mandatory)][string]$GraphRoot,
        [Parameter(Mandatory)][string]$AllowedHost,
        [Parameter(Mandatory)][string]$TenantId
    )

    if ($TenantId -notmatch '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$') {
        throw "Tenant ID '$TenantId' is not a GUID."
    }
    $graphAppId = '00000003-0000-0000-c000-000000000000'
    $nowUtc = [datetime]::UtcNow

    $graphSp = Invoke-GraphRequestWithRetry -Uri "$GraphRoot/v1.0/servicePrincipals(appId='$graphAppId')?`$select=id,appRoles" -AllowedHost $AllowedHost
    $roleById = @{}
    $roleIdByName = @{}
    foreach ($r in @($graphSp.appRoles)) {
        if ($r.value -and (@($r.allowedMemberTypes) -contains 'Application')) {
            $roleById[[string]$r.id] = [string]$r.value
            $roleIdByName[[string]$r.value] = [string]$r.id
        }
    }

    $apps = @(Get-GraphCollection -Uri "$GraphRoot/v1.0/applications?`$select=id,appId,displayName,createdDateTime,keyCredentials,requiredResourceAccess&`$top=999" -AllowedHost $AllowedHost)

    $sps = @()
    try {
        $sps = @(Get-GraphCollection -Uri "$GraphRoot/v1.0/servicePrincipals?`$filter=appOwnerOrganizationId eq $TenantId&`$select=id,appId,displayName,accountEnabled,servicePrincipalType&`$top=999" -AllowedHost $AllowedHost)
    }
    catch {
        Write-Debug "Filtered service principal query failed ($($_.Exception.Message)); retrying unfiltered."
        $allSps = @(Get-GraphCollection -Uri "$GraphRoot/v1.0/servicePrincipals?`$select=id,appId,displayName,accountEnabled,servicePrincipalType,appOwnerOrganizationId&`$top=999" -AllowedHost $AllowedHost)
        $sps = @($allSps | Where-Object { [string]$_.appOwnerOrganizationId -eq $TenantId })
    }
    $spByAppId = @{}
    foreach ($sp in $sps) { if ($sp.appId) { $spByAppId[([string]$sp.appId).ToLowerInvariant()] = $sp } }

    $assignedBy = @{}
    $source = 'appRoleAssignedTo (one call)'
    try {
        foreach ($a in (Get-GraphCollection -Uri "$GraphRoot/v1.0/servicePrincipals/$($graphSp.id)/appRoleAssignedTo" -AllowedHost $AllowedHost)) {
            if ([string]$a.principalType -ne 'ServicePrincipal') { continue }
            $pid2 = [string]$a.principalId
            if (-not $assignedBy.ContainsKey($pid2)) { $assignedBy[$pid2] = [System.Collections.Generic.List[string]]::new() }
            $assignedBy[$pid2].Add([string]$a.appRoleId)
        }
    }
    catch {
        Write-Debug "appRoleAssignedTo failed ($($_.Exception.Message)); falling back to per-app appRoleAssignments."
        $assignedBy = @{}
        $source = 'appRoleAssignments (per app)'
        $withKeys = @($apps | Where-Object { @($_.keyCredentials).Count -gt 0 } | Select-Object -First 300)
        foreach ($app in $withKeys) {
            $sp = $spByAppId[([string]$app.appId).ToLowerInvariant()]
            if ($null -eq $sp) { continue }
            foreach ($a in (Get-GraphCollection -Uri "$GraphRoot/v1.0/servicePrincipals/$($sp.id)/appRoleAssignments" -AllowedHost $AllowedHost)) {
                if ([string]$a.resourceId -ne [string]$graphSp.id) { continue }
                if (-not $assignedBy.ContainsKey([string]$sp.id)) { $assignedBy[[string]$sp.id] = [System.Collections.Generic.List[string]]::new() }
                $assignedBy[[string]$sp.id].Add([string]$a.appRoleId)
            }
        }
    }

    $result = [System.Collections.Generic.List[object]]::new()
    foreach ($app in $apps) {
        $sp = $spByAppId[([string]$app.appId).ToLowerInvariant()]
        $granted = [System.Collections.Generic.List[string]]::new()
        if ($null -ne $sp -and $assignedBy.ContainsKey([string]$sp.id)) {
            foreach ($rid in $assignedBy[[string]$sp.id]) {
                if ($roleById.ContainsKey($rid)) { $granted.Add($roleById[$rid]) }
            }
        }
        $declared = [System.Collections.Generic.List[string]]::new()
        foreach ($rra in @($app.requiredResourceAccess)) {
            if ([string]$rra.resourceAppId -ne $graphAppId) { continue }
            foreach ($ra in @($rra.resourceAccess)) {
                if ([string]$ra.type -eq 'Role' -and $roleById.ContainsKey([string]$ra.id)) { $declared.Add($roleById[[string]$ra.id]) }
            }
        }
        $keys = [System.Collections.Generic.List[object]]::new()
        foreach ($k in @($app.keyCredentials)) {
            if ($null -eq $k) { continue }
            $end = ConvertTo-PromptUtcDate $k.endDateTime
            $start = ConvertTo-PromptUtcDate $k.startDateTime
            $keyType = [string]$k.type
            $isCert = [string]::IsNullOrWhiteSpace($keyType) -or $keyType -eq 'AsymmetricX509Cert'
            $keys.Add([pscustomobject]@{
                    Thumbprint = ConvertFrom-PromptKeyIdentifier ([string]$k.customKeyIdentifier)
                    DisplayName = [string]$k.displayName
                    Start      = $start
                    End        = $end
                    Valid      = ($isCert -and $null -ne $end -and $end -gt $nowUtc)
                })
        }
        $result.Add([pscustomobject]@{
                DisplayName   = [string]$app.displayName
                AppId         = [string]$app.appId
                ObjectId      = [string]$app.id
                SpId          = $(if ($null -ne $sp) { [string]$sp.id } else { '' })
                SpExists      = ($null -ne $sp)
                SpEnabled     = $(if ($null -ne $sp -and $null -ne $sp.accountEnabled) { [bool]$sp.accountEnabled } else { $true })
                GrantedRoles  = @($granted | Select-Object -Unique)
                DeclaredRoles = @($declared | Select-Object -Unique)
                Keys          = $keys.ToArray()
            })
    }

    return [pscustomobject]@{
        Apps             = $result.ToArray()
        GraphSpId        = [string]$graphSp.id
        RoleIdByName     = $roleIdByName
        ServicePrincipals = $sps.Count
        AssignmentSource = $source
    }
}

# Splits report requirements into prompt-text roles and optional Purview audit roles.
# Directory.Read.All already satisfies User.Read.All and LicenseAssignment.Read.All.
function Get-PromptRequirementSplit {
    param([Parameter(Mandatory)][object[]]$Requirements)
    $auditNames = @('AuditLogsQuery.Read.All', 'InformationProtectionPolicy.Read.All')
    $prompt = [System.Collections.Generic.List[object]]::new()
    $audit = [System.Collections.Generic.List[object]]::new()
    foreach ($req in @($Requirements)) {
        if ($null -eq $req) { continue }
        if ($req.Name -in $auditNames) { $audit.Add($req) } else { $prompt.Add($req) }
    }
    return [pscustomobject]@{
        Prompt = $prompt.ToArray()
        Audit  = $audit.ToArray()
    }
}

# True when requiredResourceAccess already lists the requirement or a role that covers it.
function Test-PromptRequirementConfigured {
    param(
        [Parameter(Mandatory)]$Requirement,
        [AllowNull()][AllowEmptyCollection()][string[]]$DeclaredRoles
    )
    $declared = @($DeclaredRoles | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
    foreach ($name in @($Requirement.Satisfiers)) {
        if ($declared -contains $name) { return $true }
    }
    return $false
}

# Pure ranking logic: combines tenant apps with local certificates and decides the outcome (A, B, C or D).
# Prompt-text roles decide the outcome. Audit roles are optional extras and do not hide a prompt-ready app.
# Outcome C (every prompt role granted, certificate not on this computer) ranks ahead of outcome B.
# Consent-only apps (roles configured, admin consent not granted) rank ahead of apps that need new roles.
function Get-PromptDiscoveryAssessment {
    param(
        [AllowEmptyCollection()][AllowNull()][object[]]$Apps,
        [AllowEmptyCollection()][AllowNull()][object[]]$LocalCerts,
        [Parameter(Mandatory)][object[]]$Requirements
    )

    $split = Get-PromptRequirementSplit -Requirements $Requirements
    $promptReqs = @($split.Prompt)
    $auditReqs = @($split.Audit)
    $usableCerts = @($LocalCerts | Where-Object { $null -ne $_ -and $_.HasKey -and $_.ValidNow -ne $false })
    $certByThumb = @{}
    foreach ($c in $usableCerts) { $certByThumb[[string]$c.Thumbprint] = $c }

    $cands = [System.Collections.Generic.List[object]]::new()
    foreach ($app in @($Apps)) {
        if ($null -eq $app) { continue }
        $gap = Get-PromptAppRoleGap -GrantedRoles @($app.GrantedRoles) -Requirements $promptReqs
        $auditGap = $null
        if ($auditReqs.Count -gt 0) {
            $auditGap = Get-PromptAppRoleGap -GrantedRoles @($app.GrantedRoles) -Requirements $auditReqs
        }
        $hits = [System.Collections.Generic.List[object]]::new()
        foreach ($k in @($app.Keys)) {
            if ($k.Valid -and $k.Thumbprint -and $certByThumb.ContainsKey([string]$k.Thumbprint)) {
                $hits.Add([pscustomobject]@{ Cert = $certByThumb[[string]$k.Thumbprint]; KeyEnd = $k.End })
            }
        }
        $configuredMissing = @($gap.Missing | Where-Object { Test-PromptRequirementConfigured -Requirement $_ -DeclaredRoles @($app.DeclaredRoles) })
        $configuredNames = @($configuredMissing | ForEach-Object { $_.Name })
        if ($gap.Satisfied.Count -eq 0 -and $hits.Count -eq 0 -and $configuredNames.Count -eq 0) { continue }
        $highPriv = @(@($app.GrantedRoles) | Where-Object { Test-PromptHighPrivilegeRole $_ } | Select-Object -Unique)
        $bestHit = $hits | Sort-Object @{ Expression = { $_.KeyEnd.Ticks }; Descending = $true } | Select-Object -First 1
        $usable = $app.SpExists -and $app.SpEnabled
        $missingNames = @($gap.Missing | ForEach-Object { $_.Name })
        $auditMissing = @()
        $auditSatisfied = 0
        if ($null -ne $auditGap) {
            $auditMissing = @($auditGap.Missing | ForEach-Object { $_.Name })
            $auditSatisfied = @($auditGap.Satisfied).Count
        }
        $cands.Add([pscustomobject]@{
                Name           = [string]$app.DisplayName
                AppId          = [string]$app.AppId
                ObjectId       = [string]$app.ObjectId
                SpExists       = [bool]$app.SpExists
                SpEnabled      = [bool]$app.SpEnabled
                Usable         = [bool]$usable
                RequiredCount  = $promptReqs.Count
                Satisfied      = $gap.Satisfied
                Missing        = $missingNames
                MissingDetail  = $gap.Missing
                DeclaredOnly   = $configuredNames
                ConsentOnly    = ($missingNames.Count -gt 0 -and $configuredNames.Count -eq $missingNames.Count)
                AuditMissing   = $auditMissing
                AuditSatisfied = $auditSatisfied
                AuditRequired  = $auditReqs.Count
                HighPrivRoles  = $highPriv
                IsHighPriv     = ($highPriv.Count -gt 0)
                NameScore      = Get-PromptNameScore $app.DisplayName
                CertHits       = $hits.ToArray()
                BestHit        = $bestHit
                GrantedRoles   = @($app.GrantedRoles)
            })
    }

    $full = @($cands | Where-Object { $_.Missing.Count -eq 0 -and $_.CertHits.Count -gt 0 -and $_.Usable } |
            Sort-Object @{ Expression = { $_.BestHit.KeyEnd.Ticks }; Descending = $true }, @{ Expression = { $_.HighPrivRoles.Count } }, @{ Expression = { $_.NameScore }; Descending = $true }, @{ Expression = { $_.Name } })
    $partial = @($cands | Where-Object { $_.Missing.Count -gt 0 -and $_.CertHits.Count -gt 0 } |
            Sort-Object @{ Expression = { if ($_.ConsentOnly) { 0 } else { 1 } } }, @{ Expression = { if ($_.SpEnabled) { 0 } else { 1 } } }, @{ Expression = { if ($_.IsHighPriv) { 1 } else { 0 } } }, @{ Expression = { $_.Missing.Count } }, @{ Expression = { $_.NameScore }; Descending = $true }, @{ Expression = { $_.BestHit.KeyEnd.Ticks }; Descending = $true }, @{ Expression = { $_.Name } })
    $rolesNoCert = @($cands | Where-Object { $_.Missing.Count -eq 0 -and $_.CertHits.Count -eq 0 } |
            Sort-Object @{ Expression = { if ($_.IsHighPriv) { 1 } else { 0 } } }, @{ Expression = { $_.NameScore }; Descending = $true }, @{ Expression = { $_.Name } })
    $consentOnly = @($cands | Where-Object { $_.ConsentOnly } |
            Sort-Object @{ Expression = { if ($_.CertHits.Count -gt 0) { 0 } else { 1 } } }, @{ Expression = { if ($_.SpEnabled) { 0 } else { 1 } } }, @{ Expression = { if ($_.IsHighPriv) { 1 } else { 0 } } }, @{ Expression = { $_.NameScore }; Descending = $true }, @{ Expression = { $_.Name } })
    $closest = @($cands | Where-Object { -not $_.ConsentOnly -and $_.Missing.Count -gt 0 -and $_.CertHits.Count -eq 0 -and ($_.Satisfied.Count -gt 0 -or $_.DeclaredOnly.Count -gt 0) } |
            Sort-Object @{ Expression = { if ($_.IsHighPriv) { 1 } else { 0 } } }, @{ Expression = { $_.DeclaredOnly.Count }; Descending = $true }, @{ Expression = { $_.Missing.Count } }, @{ Expression = { $_.NameScore }; Descending = $true }, @{ Expression = { $_.Name } })

    $outcome = 'D'
    $recommended = $null
    if ($full.Count -gt 0) { $outcome = 'A'; $recommended = $full[0] }
    elseif ($rolesNoCert.Count -gt 0) { $outcome = 'C'; $recommended = $rolesNoCert[0] }
    elseif ($consentOnly.Count -gt 0) { $outcome = 'B'; $recommended = $consentOnly[0] }
    elseif ($partial.Count -gt 0) { $outcome = 'B'; $recommended = $partial[0] }

    return [pscustomobject]@{
        Outcome         = $outcome
        Recommended     = $recommended
        Full            = $full
        Partial         = $partial
        RolesNoCert     = $rolesNoCert
        ConsentOnly     = $consentOnly
        Closest         = $closest
        AppsScanned     = @($Apps).Count
        AppsWithRoles   = @($cands | Where-Object { $_.Satisfied.Count -gt 0 -or $_.DeclaredOnly.Count -gt 0 }).Count
        UsableCertCount = $usableCerts.Count
        CertMatchedApps = @($cands | Where-Object { $_.CertHits.Count -gt 0 }).Count
    }
}


# Expands -CertificateSearchPath. The word 'Default' means ~/.local/share and the current folder on Linux/macOS
# (Windows searches its certificate stores automatically, so 'Default' adds nothing there).
# When no explicit folder is given, the script folder is included as well. Windows certificate stores are searched
# separately by Get-PromptLocalCertificate.
function Resolve-PromptCertificateSearchPath {
    param([AllowNull()][string[]]$Path)
    $isWindowsHost = ($PSVersionTable.PSVersion.Major -lt 6) -or ($IsWindows -eq $true)
    $out = [System.Collections.Generic.List[string]]::new()
    $sawExplicit = $false
    foreach ($p in @($Path | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })) {
        if ($p.Trim() -ieq 'Default') {
            if (-not $isWindowsHost) {
                $out.Add((Join-Path ([Environment]::GetFolderPath('UserProfile')) '.local/share'))
                $out.Add((Get-Location).ProviderPath)
            }
        }
        else {
            $sawExplicit = $true
            $out.Add($p)
        }
    }
    if (-not $sawExplicit) {
        $scriptDir = [string]$script:AiPromptReportDirectory
        if (-not [string]::IsNullOrWhiteSpace($scriptDir)) {
            $already = $false
            foreach ($existing in $out) {
                if ($existing.TrimEnd('\', '/') -eq $scriptDir.TrimEnd('\', '/')) { $already = $true; break }
            }
            if (-not $already) { $out.Add($scriptDir) }
        }
    }
    # Write each path to the pipeline so a single folder stays a string after @().
    foreach ($item in $out) { $item }
}

# Returns the Entra admin center link for an app registration page (apiPermissions or credentials).
function Get-PromptEntraAppLink {
    param([Parameter(Mandatory)][string]$AppId, [ValidateSet('CallAnAPI', 'Credentials')][string]$Page = 'CallAnAPI')
    return "https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationMenuBlade/~/$Page/appId/$AppId"
}

# Asks a yes/no question. Returns $false when input has ended (for example redirected stdin at end of file).
function Read-PromptYesNo {
    param([Parameter(Mandatory)][string]$Question, [bool]$DefaultYes = $true)
    $suffix = if ($DefaultYes) { '[Y/n]' } else { '[y/N]' }
    $answer = Read-Host "    $Question $suffix"
    if ($null -eq $answer) { return $false }
    if ([string]::IsNullOrWhiteSpace($answer)) { return $DefaultYes }
    return ($answer.Trim() -match '^(y|yes)$')
}

# True when it is reasonable to ask the user a question (real console, input not redirected, -Confirm:$false not used).
function Test-PromptCanAsk {
    param([bool]$NoConfirm = $false)
    if ($NoConfirm) { return $false }
    try {
        return (Test-InteractiveConsole) -and -not [Console]::IsInputRedirected
    }
    catch {
        return $false
    }
}

# Short human text describing where a local certificate's private key lives.
function Get-PromptCertificateLocationText {
    param([Parameter(Mandatory)]$CertRecord)
    $h = $CertRecord.BestHolder
    if ($null -eq $h) { return 'public certificate only (no private key found)' }
    switch ($h.Kind) {
        'Store' { return "Windows certificate store $($h.Path)" }
        default {
            $text = [string]$h.Path
            if ($h.NeedsPassword) { $text += '  (password needed)' }
            return $text
        }
    }
}

# Prints how to set the PFX password without placing the secret in shell history.
function Write-PromptPfxPasswordHint {
    param([int]$Indent = 6)
    $pad = ' ' * $Indent
    Write-PromptConsole ($pad + '$env:AIPROMPT_PFX_PASSWORD = Read-Host ''PFX password'' -MaskInput') -Color Cyan
    Write-PromptNote 'PowerShell 7 masks that prompt (-MaskInput). Windows PowerShell 5.1 has no -MaskInput: run Read-Host ''PFX password'' -AsSecureString and assign the text to $env:AIPROMPT_PFX_PASSWORD in the session, so the password is never typed on the command line or stored in history.' -Indent $Indent
}

# Roles column text. Granted roles are the numerator; configured-but-not-consented roles are called out.
function Format-PromptCandidateRoleText {
    param([Parameter(Mandatory)]$Candidate)
    $granted = @($Candidate.Satisfied).Count
    $required = [int]$Candidate.RequiredCount
    $pending = @($Candidate.DeclaredOnly).Count
    if ($pending -gt 0) {
        return ('{0}/{1} granted ({2} configured, consent pending)' -f $granted, $required, $pending)
    }
    return ('{0}/{1}' -f $granted, $required)
}

# Consent-only fix: the roles are already on the app registration and only admin consent is missing.
function Write-PromptConsentFix {
    param(
        [Parameter(Mandatory)][string]$AppId,
        [Parameter(Mandatory)][string]$TenantId,
        [string]$AuditArg = '',
        [AllowNull()][string[]]$RoleNames
    )
    Write-PromptConsole '    How to fix (consent only - these roles are already configured):' -Color White
    Write-PromptConsole "      .\ai-prompt-report.ps1 -GrantMissingPermissions -AppId $AppId -TenantId $TenantId$AuditArg" -Color Cyan
    Write-PromptConsole '      or Entra portal > App registrations > API permissions > Grant admin consent' -Color Gray
    Write-PromptConsole "      $(Get-PromptEntraAppLink -AppId $AppId)" -Color Cyan
    if (@($RoleNames | Where-Object { $_ }).Count -gt 0) {
        Write-PromptNote ("Configured, waiting for admin consent: {0}" -f ((@($RoleNames | Where-Object { $_ })) -join ', '))
    }
}

# Prints the command line that runs the report with a given app and local certificate.
function Write-PromptRunCommand {
    param(
        [Parameter(Mandatory)][string]$TenantId,
        [Parameter(Mandatory)][string]$AppId,
        [Parameter(Mandatory)]$CertRecord,
        [switch]$WithAudit
    )
    $audit = if ($WithAudit) { ' -IncludePurviewAudit' } else { '' }
    $h = $CertRecord.BestHolder
    Write-PromptConsole '    Run the report with:' -Color White
    if ($h.Kind -eq 'Store') {
        Write-PromptConsole "      .\ai-prompt-report.ps1 -TenantId $TenantId -ClientId $AppId ``" -Color Cyan
        Write-PromptConsole "          -CertificateThumbprint $($CertRecord.Thumbprint)$audit" -Color Cyan
    }
    else {
        if ($h.NeedsPassword) {
            Write-PromptPfxPasswordHint -Indent 6
        }
        Write-PromptConsole "      .\ai-prompt-report.ps1 -TenantId $TenantId -ClientId $AppId ``" -Color Cyan
        $pwArg = if ($h.NeedsPassword) { ' -CertificatePasswordEnvironmentVariable AIPROMPT_PFX_PASSWORD' } else { '' }
        Write-PromptConsole "          -CertificatePath '$($h.Path)'$pwArg$audit" -Color Cyan
    }
}

# Prints a compact, aligned table of candidate apps.
function Write-PromptCandidateTable {
    param([AllowEmptyCollection()][object[]]$Candidates, [int]$Max = 8)
    $rows = @($Candidates)
    if ($rows.Count -eq 0) { return }
    Write-PromptConsole ('    {0,-3} {1,-34} {2,-44} {3,-27} {4}' -f '#', 'Application', 'Roles', 'Local certificate', 'Notes') -Color White
    $i = 0
    foreach ($c in ($rows | Select-Object -First $Max)) {
        $i++
        $name = if ($c.Name.Length -gt 33) { $c.Name.Substring(0, 30) + '...' } else { $c.Name }
        $roles = Format-PromptCandidateRoleText $c
        $cert = if ($c.CertHits.Count -gt 0) { '{0}  exp {1}' -f $c.BestHit.Cert.Thumbprint.Substring(0, 8), $c.BestHit.KeyEnd.ToString('yyyy-MM-dd') } else { '-' }
        $notes = [System.Collections.Generic.List[string]]::new()
        if ($c.IsHighPriv) { $notes.Add('HIGH-PRIVILEGE') }
        if (-not $c.SpExists) { $notes.Add('no service principal') }
        elseif (-not $c.SpEnabled) { $notes.Add('disabled') }
        if ($c.Missing.Count -eq 0 -and $c.CertHits.Count -eq 0) { $notes.Add('ready - certificate not on this machine') }
        if (@($c.AuditMissing).Count -gt 0) { $notes.Add('audit optional') }
        $color = if ($c.Missing.Count -eq 0 -and $c.CertHits.Count -gt 0 -and -not $c.IsHighPriv) { [System.ConsoleColor]::Green } elseif ($c.IsHighPriv -or -not $c.Usable) { [System.ConsoleColor]::Yellow } else { [System.ConsoleColor]::Gray }
        Write-PromptConsole ('    {0,-3} {1,-34} {2,-44} {3,-27} {4}' -f $i, $name, $roles, $cert, ($notes -join ', ')) -Color $color
    }
    if ($rows.Count -gt $Max) { Write-PromptNote "(+ $($rows.Count - $Max) more not shown)" }
}

# Prints the outcome block (A, B, C or D) with next steps.
# Outcome C (ready, certificate not on this machine) is printed before outcome B.
function Write-PromptOptionalAuditNote {
    param($Candidate)
    if ($null -eq $Candidate) { return }
    $missing = @($Candidate.AuditMissing | Where-Object { $_ })
    if ($missing.Count -eq 0) { return }
    Write-PromptNote ("Optional audit roles are not granted ({0}). Prompt text does not need them. Add -IncludePurviewAudit on -GrantMissingPermissions if you also want Purview metadata." -f ($missing -join ', '))
}

function Write-PromptCertificateReadyHint {
    param(
        [Parameter(Mandatory)]$Candidate,
        [Parameter(Mandatory)][string]$TenantId
    )
    Write-PromptConsole '    This app is ready - certificate not on this machine.' -Color White
    Write-PromptConsole '    Options:' -Color White
    Write-PromptConsole '      1. Import the PFX into Cert:\CurrentUser\My, then re-run:' -Color Gray
    Write-PromptConsole '           Import-PfxCertificate -FilePath <file.pfx> -CertStoreLocation Cert:\CurrentUser\My' -Color Cyan
    Write-PromptConsole '         or use -CertificatePath and do not import it:' -Color Gray
    Write-PromptConsole "           .\ai-prompt-report.ps1 -TenantId $TenantId -ClientId $($Candidate.AppId) -CertificatePath <file.pfx>" -Color Cyan
    Write-PromptPfxPasswordHint -Indent 11
    Write-PromptConsole '      2. Add a certificate that is already on this computer (existing certificates are kept):' -Color Gray
    Write-PromptConsole "           .\ai-prompt-report.ps1 -AddCertificateToApp -AppId $($Candidate.AppId) -TenantId $TenantId -WhatIf   # preview, no sign-in" -Color Cyan
    Write-PromptConsole "           .\ai-prompt-report.ps1 -AddCertificateToApp -AppId $($Candidate.AppId) -TenantId $TenantId" -Color Cyan
    Write-PromptConsole '         or upload a certificate in the portal:' -Color Gray
    Write-PromptConsole "           $(Get-PromptEntraAppLink -AppId $Candidate.AppId -Page Credentials)" -Color Cyan
    if ($Candidate.IsHighPriv) {
        Write-PromptWarning -Message "'$($Candidate.Name)' also holds write / high-privilege roles ($($Candidate.HighPrivRoles -join ', ')); a new certificate on it widens its blast radius."
    }
}

function Write-PromptRoleUpdateGuidance {
    param(
        [Parameter(Mandatory)]$Candidate,
        [Parameter(Mandatory)][string]$TenantId,
        [string]$AuditArg = ''
    )
    if ($Candidate.ConsentOnly) {
        Write-PromptField -Label 'Roles' -Value (Format-PromptCandidateRoleText $Candidate) -Color Yellow
        Write-PromptConsentFix -AppId $Candidate.AppId -TenantId $TenantId -AuditArg $AuditArg -RoleNames @($Candidate.DeclaredOnly)
    }
    else {
        Write-PromptField -Label 'Roles it already has' -Value (Format-PromptCandidateRoleText $Candidate)
        Write-PromptField -Label 'Roles to add' -Value ($Candidate.Missing -join ', ') -Color Yellow
        if (@($Candidate.DeclaredOnly).Count -gt 0) {
            Write-PromptNote ("Already requested but not yet consented: {0}." -f ($Candidate.DeclaredOnly -join ', '))
        }
        Write-PromptConsole ''
        Write-PromptConsole '    How to fix (choose one):' -Color White
        Write-PromptConsole '      1. Automated (needs an admin sign-in; shows exactly what changes and asks you to type YES):' -Color Gray
        Write-PromptConsole "           .\ai-prompt-report.ps1 -GrantMissingPermissions -AppId $($Candidate.AppId) -TenantId $TenantId$AuditArg -WhatIf   # preview, no sign-in" -Color Cyan
        Write-PromptConsole "           .\ai-prompt-report.ps1 -GrantMissingPermissions -AppId $($Candidate.AppId) -TenantId $TenantId$AuditArg" -Color Cyan
        Write-PromptConsole '      2. Manual (Entra admin center):' -Color Gray
        Write-PromptConsole "           $(Get-PromptEntraAppLink -AppId $Candidate.AppId)" -Color Cyan
        Write-PromptConsole '           Add a permission > Microsoft Graph > Application permissions, tick:' -Color Gray
        Write-PromptConsole "             $($Candidate.Missing -join ', ')" -Color Gray
        Write-PromptConsole '           then Add permissions > Grant admin consent for the tenant.' -Color Gray
    }
    if ($Candidate.CertHits.Count -gt 0 -and $null -ne $Candidate.BestHit) {
        Write-PromptField -Label 'Certificate' -Value ("{0}  (registered until {1})" -f $Candidate.BestHit.Cert.Thumbprint, $Candidate.BestHit.KeyEnd.ToString('yyyy-MM-dd'))
        Write-PromptField -Label 'Certificate location' -Value (Get-PromptCertificateLocationText $Candidate.BestHit.Cert)
        Write-PromptConsole '    Then run the report (changes can take 1-5 minutes to apply):' -Color White
        $h = $Candidate.BestHit.Cert.BestHolder
        if ($h.NeedsPassword -and $h.Kind -ne 'Store') { Write-PromptPfxPasswordHint -Indent 6 }
        if ($h.Kind -eq 'Store') {
            Write-PromptConsole "      .\ai-prompt-report.ps1 -TenantId $TenantId -ClientId $($Candidate.AppId) -CertificateThumbprint $($Candidate.BestHit.Cert.Thumbprint)$AuditArg" -Color Cyan
        }
        else {
            $pwArg = if ($h.NeedsPassword) { ' -CertificatePasswordEnvironmentVariable AIPROMPT_PFX_PASSWORD' } else { '' }
            Write-PromptConsole "      .\ai-prompt-report.ps1 -TenantId $TenantId -ClientId $($Candidate.AppId) -CertificatePath '$($h.Path)'$pwArg$AuditArg" -Color Cyan
        }
    }
    else {
        Write-PromptNote 'No certificate for this app is on this computer. After consent, import the PFX into Cert:\CurrentUser\My or pass -CertificatePath, or add one with -AddCertificateToApp.'
    }
    if ($Candidate.IsHighPriv) {
        Write-PromptWarning -Message "'$($Candidate.Name)' already has write / high-privilege roles ($($Candidate.HighPrivRoles -join ', '))."
        Write-PromptConsole '      Adding a read permission to a privileged app widens the blast radius of its certificate.' -Color Yellow
        Write-PromptConsole '      A dedicated read-only app is safer: .\ai-prompt-report.ps1 -CreateApp' -Color Yellow
    }
}

function Write-PromptDiscoveryResult {
    param(
        [Parameter(Mandatory)]$Assessment,
        [Parameter(Mandatory)][string]$TenantId,
        [Parameter(Mandatory)][object[]]$Requirements,
        [int]$UnidentifiedPfx = 0,
        [bool]$HadSearchPath = $true
    )

    $withAudit = (@($Requirements | Where-Object { $_.Name -eq 'AuditLogsQuery.Read.All' }).Count -gt 0)
    $auditArg = if ($withAudit) { ' -IncludePurviewAudit' } else { '' }
    $rule = '  ' + ('-' * 66)
    $rec = $Assessment.Recommended
    $secondaryPartial = @()

    if ($Assessment.Outcome -eq 'A') {
        Write-PromptConsole ''
        Write-PromptConsole $rule -Color Green
        Write-PromptConsole '  [OK] RESULT A - an existing app and a local certificate are ready to use' -Color Green
        Write-PromptConsole $rule -Color Green
        Write-PromptCandidateTable -Candidates $Assessment.Full
        Write-PromptConsole ''
        Write-PromptField -Label 'Recommended app' -Value $rec.Name -Color Green
        Write-PromptField -Label 'Application (client) ID' -Value $rec.AppId -Color Green
        Write-PromptField -Label 'Tenant ID' -Value $TenantId
        Write-PromptField -Label 'Roles' -Value (Format-PromptCandidateRoleText $rec) -Color Green
        foreach ($s in $rec.Satisfied) {
            $via = if ($s.Via -ne $s.Name) { "  (covered by $($s.Via))" } else { '' }
            Write-PromptConsole ('      - {0}{1}' -f $s.Name, $via) -Color Gray
        }
        Write-PromptOptionalAuditNote $rec
        Write-PromptField -Label 'Certificate' -Value ("{0}  (registered until {1})" -f $rec.BestHit.Cert.Thumbprint, $rec.BestHit.KeyEnd.ToString('yyyy-MM-dd'))
        Write-PromptField -Label 'Certificate location' -Value (Get-PromptCertificateLocationText $rec.BestHit.Cert)
        if ($rec.IsHighPriv) {
            Write-PromptWarning -Message "This app also holds powerful permissions: $($rec.HighPrivRoles -join ', '). Prefer a dedicated read-only app if you can."
        }
        Write-PromptConsole ''
        Write-PromptRunCommand -TenantId $TenantId -AppId $rec.AppId -CertRecord $rec.BestHit.Cert -WithAudit:$withAudit
    }

    if ($Assessment.Outcome -eq 'C') {
        $first = $Assessment.RolesNoCert[0]
        Write-PromptConsole ''
        Write-PromptConsole $rule -Color Yellow
        Write-PromptConsole '  [!] RESULT C - ready - certificate not on this machine' -Color Yellow
        Write-PromptConsole $rule -Color Yellow
        Write-PromptCandidateTable -Candidates @($Assessment.RolesNoCert)
        Write-PromptConsole ''
        Write-PromptField -Label 'Suggested app' -Value $first.Name -Color Yellow
        Write-PromptField -Label 'Application (client) ID' -Value $first.AppId
        Write-PromptField -Label 'Tenant ID' -Value $TenantId
        Write-PromptField -Label 'Roles' -Value (Format-PromptCandidateRoleText $first) -Color Green
        Write-PromptOptionalAuditNote $first
        Write-PromptCertificateReadyHint -Candidate $first -TenantId $TenantId
    }

    $secondaryPartial = @()
    if ($Assessment.Outcome -eq 'B') {
        $header = if ($rec.ConsentOnly -and $rec.CertHits.Count -eq 0) {
            '  [!] RESULT B - permissions are configured, admin consent is pending'
        }
        elseif ($rec.ConsentOnly) {
            '  [!] RESULT B - the certificate is on this computer; admin consent is all that is missing'
        }
        else {
            '  [!] RESULT B - no app is ready, but one app that uses your certificate can be updated'
        }
        Write-PromptConsole ''
        Write-PromptConsole $rule -Color Yellow
        Write-PromptConsole $header -Color Yellow
        Write-PromptConsole $rule -Color Yellow
        $table = if ($rec.ConsentOnly -and $rec.CertHits.Count -eq 0) { @($Assessment.ConsentOnly) } else { @($Assessment.Partial) }
        Write-PromptCandidateTable -Candidates $table
        Write-PromptConsole ''
        Write-PromptField -Label 'Recommended app' -Value $rec.Name -Color Yellow
        Write-PromptField -Label 'Application (client) ID' -Value $rec.AppId
        Write-PromptField -Label 'Tenant ID' -Value $TenantId
        if (-not $rec.ConsentOnly -and @($Assessment.Partial).Count -gt 1) {
            Write-PromptNote 'Ranked by: consent-only first, then fewest missing roles, then names containing ReadOnly / Report / Monitor, then certificate expiry. Apps with write roles are ranked last.'
        }
        Write-PromptRoleUpdateGuidance -Candidate $rec -TenantId $TenantId -AuditArg $auditArg
        Write-PromptOptionalAuditNote $rec
        if ($rec.ConsentOnly -and $rec.CertHits.Count -eq 0 -and @($Assessment.Partial).Count -gt 0) {
            $secondaryPartial = @($Assessment.Partial | Where-Object { -not $_.ConsentOnly })
        }
    }
    elseif ($Assessment.Outcome -eq 'C' -and @($Assessment.Partial).Count -gt 0) {
        $secondaryPartial = @($Assessment.Partial)
    }

    if (@($secondaryPartial).Count -gt 0) {
        $alt = $secondaryPartial[0]
        Write-PromptConsole ''
        Write-PromptConsole '    Secondary option - update a local-certificate app that is missing roles' -Color Yellow
        Write-PromptCandidateTable -Candidates $secondaryPartial
        Write-PromptConsole ''
        Write-PromptField -Label 'App' -Value $alt.Name
        Write-PromptField -Label 'Application (client) ID' -Value $alt.AppId
        Write-PromptRoleUpdateGuidance -Candidate $alt -TenantId $TenantId -AuditArg $auditArg
    }

    $extraConsent = @()
    if ($Assessment.Outcome -in @('A', 'C')) {
        $extraConsent = @($Assessment.ConsentOnly | Where-Object { $_.CertHits.Count -eq 0 })
    }
    if ($extraConsent.Count -gt 0) {
        Write-PromptConsole ''
        Write-PromptConsole '    Also configured, consent pending (no local certificate):' -Color White
        Write-PromptCandidateTable -Candidates $extraConsent
        Write-PromptConsentFix -AppId $extraConsent[0].AppId -TenantId $TenantId -AuditArg $auditArg -RoleNames @($extraConsent[0].DeclaredOnly)
    }

    if ($Assessment.Outcome -eq 'D') {
        Write-PromptConsole ''
        Write-PromptConsole $rule -Color Yellow
        Write-PromptConsole '  [!] RESULT D - no existing app and certificate can be used' -Color Yellow
        Write-PromptConsole $rule -Color Yellow
        Write-PromptField -Label 'Usable local certificates' -Value $Assessment.UsableCertCount
        if ($Assessment.UsableCertCount -eq 0) {
            if (-not $HadSearchPath) {
                Write-PromptNote 'No certificate folder was searched. Add -CertificateSearchPath <folder> (for example ~/.local/share or .) to look for .pfx/.cer/.pem files.'
            }
            else {
                Write-PromptNote 'No usable certificate (with a private key, valid today) was found in the places searched.'
            }
        }
        elseif ($Assessment.UsableCertCount -gt 0) {
            Write-PromptNote 'None of your local certificates is registered on an app in this tenant.'
        }
        if ($UnidentifiedPfx -gt 0) {
            Write-PromptNote "$UnidentifiedPfx password-protected .pfx file(s) could not be identified without their password. Put the matching .cer beside them, or rename them <thumbprint>.pfx."
        }
        if (@($Assessment.Closest).Count -gt 0) {
            Write-PromptConsole ''
            Write-PromptConsole '    Closest existing apps (no local certificate for them):' -Color White
            Write-PromptCandidateTable -Candidates $Assessment.Closest -Max 3
            $pendingClosest = @($Assessment.Closest | Where-Object { @($_.DeclaredOnly).Count -gt 0 })
            if ($pendingClosest.Count -gt 0) {
                Write-PromptNote 'Some of those roles are already configured and only need admin consent.'
                Write-PromptConsentFix -AppId $pendingClosest[0].AppId -TenantId $TenantId -AuditArg $auditArg -RoleNames @($pendingClosest[0].DeclaredOnly)
            }
        }
        Write-PromptConsole ''
        Write-PromptConsole '    Recommended: let this script create a dedicated read-only app and certificate:' -Color White
        Write-PromptConsole '           .\ai-prompt-report.ps1 -CreateApp -WhatIf    # preview only' -Color Cyan
        Write-PromptConsole '           .\ai-prompt-report.ps1 -CreateApp            # create it' -Color Cyan
        Write-PromptConsole '    Or modify an existing app: -AddCertificateToApp -AppId <id> and -GrantMissingPermissions -AppId <id>.' -Color Gray
    }
}

# Loads the private key for a chosen local certificate (asking for a password once, masked, only when needed).
function Get-PromptCertificateForUse {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingConvertToSecureStringWithPlainText', '')]
    param([Parameter(Mandatory)]$CertRecord)

    $h = $CertRecord.BestHolder
    if ($null -eq $h) { throw 'No private key was found for this certificate.' }
    $x509 = [System.Security.Cryptography.X509Certificates.X509Certificate2]
    $flags = [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable

    if ($h.Kind -eq 'Store') {
        return [pscustomobject]@{ Certificate = $null; Thumbprint = $CertRecord.Thumbprint; Path = $h.Path; Kind = 'Store' }
    }

    $getSecret = {
        $envPw = [Environment]::GetEnvironmentVariable('AIPROMPT_PFX_PASSWORD')
        if (-not [string]::IsNullOrEmpty($envPw)) {
            $ss = [System.Security.SecureString]::new()
            foreach ($ch in $envPw.ToCharArray()) { $ss.AppendChar($ch) }
            $ss.MakeReadOnly()
            return $ss
        }
        return (Read-Host "    Enter the password for '$([System.IO.Path]::GetFileName($h.Path))' (hidden, not stored)" -AsSecureString)
    }

    $cert = $null
    if ($h.Kind -eq 'Pfx') {
        if (-not $h.NeedsPassword) {
            $cert = $x509::new($h.Path, '', $flags)
        }
        else {
            $lastError = ''
            for ($try = 1; $try -le 3 -and $null -eq $cert; $try++) {
                $secret = & $getSecret
                try {
                    $candidate = $x509::new($h.Path, $secret, $flags)
                    if ($candidate.Thumbprint -ne $CertRecord.Thumbprint) {
                        $candidate.Dispose()
                        throw "That file contains a different certificate than the one registered on the app ($($CertRecord.Thumbprint.Substring(0, 8)))."
                    }
                    $cert = $candidate
                }
                catch {
                    $lastError = $_.Exception.Message
                    if ($lastError -match 'different certificate') { throw }
                    Write-PromptWarning -Message 'The certificate file could not be opened with that password.'
                    if (-not [string]::IsNullOrEmpty([Environment]::GetEnvironmentVariable('AIPROMPT_PFX_PASSWORD'))) { break }
                }
            }
            if ($null -eq $cert) { throw 'The certificate password was not accepted. Nothing was changed.' }
        }
    }
    elseif ($h.Kind -eq 'Pem') {
        if (-not ($x509.GetMethod('CreateFromPemFile'))) { throw 'Using a .pem certificate needs PowerShell 7 (.NET 5+).' }
        if ($h.NeedsPassword) {
            $secret = & $getSecret
            $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($secret)
            try { $plain = [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr); $pem = $x509::CreateFromEncryptedPemFile($h.Path, $plain) }
            finally { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr); $plain = $null }
        }
        else {
            $pem = $x509::CreateFromPemFile($h.Path)
        }
        # Re-import through PKCS#12 so the key is persisted and usable for sign-in on every platform.
        $cert = $x509::new($pem.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Pfx, ''), '', $flags)
        $pem.Dispose()
        if ($cert.Thumbprint -ne $CertRecord.Thumbprint) { throw 'The PEM file contains a different certificate than the one registered on the app.' }
    }
    return [pscustomobject]@{ Certificate = $cert; Thumbprint = $cert.Thumbprint; Path = $h.Path; Kind = $h.Kind }
}

# Read-only discovery: finds an existing Entra app that already has the report's roles and a matching local certificate,
# or recommends the best app to modify. Returns the outcome and, when the user accepts, the app to use for this run.
function Invoke-PromptAppDiscovery {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$GraphRoot,
        [Parameter(Mandatory)][string]$AllowedHost,
        [string]$GraphEnvironment = 'Global',
        [string]$TargetTenantId,
        [switch]$WithAudit,
        [string[]]$SearchPath,
        [switch]$DeviceCode,
        [switch]$OfferUse,
        [switch]$AutoSelect,
        [bool]$CanAsk = $true,
        [switch]$NoConfirm,
        [string]$CurrentAppId,
        [AllowNull()][System.Collections.Generic.List[string]]$WarningList
    )

    $requirements = Get-PromptReportRoleRequirement -WithAudit:$WithAudit
    $readScopes = @('Application.Read.All', 'Application.ReadWrite.All', 'Directory.Read.All', 'Directory.ReadWrite.All')
    $openedSession = $false
    $result = [pscustomobject]@{ Outcome = 'Skipped'; Recommended = $null; UseApp = $null; TenantId = ''; Reason = ''; AlreadyCurrent = $false; SelectionWhy = '' }

    try {
        Write-PromptHeader -Title 'Find an existing app and certificate (read-only)'

        $ctx = if (Get-Command Get-MgContext -ErrorAction SilentlyContinue) { Get-MgContext } else { $null }
        $ctxScopes = @(Get-SafePropertyValue -InputObject $ctx -Name 'Scopes' | Where-Object { $_ } | ForEach-Object { [string]$_ })
        $ctxTenant = [string](Get-SafePropertyValue -InputObject $ctx -Name 'TenantId')
        $ctxAuth = [string](Get-SafePropertyValue -InputObject $ctx -Name 'AuthType')
        $tenantOk = [string]::IsNullOrWhiteSpace($TargetTenantId) -or $ctxTenant.Equals($TargetTenantId, [System.StringComparison]::OrdinalIgnoreCase)
        $canRead = ($null -ne $ctx) -and $tenantOk -and (@($ctxScopes | Where-Object { $_ -in $readScopes }).Count -gt 0)

        if ($canRead) {
            Write-PromptOk 'Using the existing Microsoft Graph session (needs Application.Read.All or Directory.Read.All)'
        }
        elseif ($null -ne $ctx -and $ctxAuth -ieq 'AppOnly' -and $tenantOk) {
            $result.Reason = 'The connected app cannot read app registrations.'
            Write-PromptWarning -WarningList $WarningList -Message 'Discovery skipped: the connected app cannot read app registrations (it needs Application.Read.All or Directory.Read.All).'
            Write-PromptNote 'Run -DiscoverApp without -ClientId / certificate options to sign in as a user, or grant the app Application.Read.All.'
            return $result
        }
        else {
            Write-PromptNote 'Sign in with an account that can read app registrations (for example Global Reader or Application Administrator).'
            Write-PromptNote 'Only the read-only permission Application.Read.All is requested; nothing is changed.'
            $cp = @{ Scopes = @('Application.Read.All'); Environment = $GraphEnvironment; NoWelcome = $true; ErrorAction = 'Stop' }
            if (-not [string]::IsNullOrWhiteSpace($TargetTenantId)) { $cp.TenantId = $TargetTenantId }
            if ($DeviceCode) { $cp.UseDeviceCode = $true }
            Connect-MgGraph @cp | Out-Null
            $openedSession = $true
            $ctx = Get-MgContext
            Write-PromptOk ("Signed in as {0} (read-only)" -f [string](Get-SafePropertyValue -InputObject $ctx -Name 'Account'))
        }
        $tenantId = [string](Get-SafePropertyValue -InputObject $ctx -Name 'TenantId')
        $result.TenantId = $tenantId
        Write-PromptField -Label 'Tenant ID' -Value $tenantId

        # Local certificates
        Write-PromptHeader -Title 'Certificates on this computer'
        $local = Get-PromptLocalCertificate -SearchPath $SearchPath
        $isWindowsHost = ($PSVersionTable.PSVersion.Major -lt 6) -or ($IsWindows -eq $true)
        if ($isWindowsHost) {
            Write-PromptField -Label 'Certificate stores' -Value $(if ($local.StoresScanned.Count -gt 0) { $local.StoresScanned -join ', ' } else { 'none could be read' })
        }
        $hadSearchPath = @($SearchPath | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }).Count -gt 0
        Write-PromptField -Label 'Folders searched' -Value $(if ($local.FoldersScanned.Count -gt 0) { $local.FoldersScanned -join ', ' } elseif ($hadSearchPath) { 'none found' } else { 'none (-CertificateSearchPath not given)' })
        $withKey = @($local.Certificates | Where-Object { $_.HasKey })
        $usableNow = @($withKey | Where-Object { $_.ValidNow -ne $false })
        Write-PromptField -Label 'Certificates found' -Value ("{0} with a private key, {1} valid today ({2} file(s) checked)" -f $withKey.Count, $usableNow.Count, $local.FilesScanned) -Color $(if ($usableNow.Count -gt 0) { [System.ConsoleColor]::Green } else { [System.ConsoleColor]::Yellow })
        foreach ($c in ($usableNow | Select-Object -First 12)) {
            $exp = if ($null -ne $c.NotAfter) { $c.NotAfter.ToString('yyyy-MM-dd') } else { 'unknown' }
            $where = if ($c.BestHolder.Kind -eq 'Store') { 'certificate store' } else { [System.IO.Path]::GetFileName($c.BestHolder.Path) }
            Write-PromptConsole ('      {0}  expires {1,-10}  {2}' -f $c.Thumbprint.Substring(0, 8), $exp, $where) -Color Gray
        }
        if ($usableNow.Count -gt 12) { Write-PromptNote "(+ $($usableNow.Count - 12) more)" -Indent 6 }
        if (-not $hadSearchPath -and -not $isWindowsHost) {
            Write-PromptNote 'Tip: on Linux/macOS add -CertificateSearchPath <folder> (for example ~/.local/share or .) to look for .pfx/.cer/.pem files.'
        }
        if ($local.Unidentified.Count -gt 0) {
            Write-PromptNote ("{0} password-protected .pfx file(s) could not be identified without their password (put the matching .cer beside them, or name them <thumbprint>.pfx)." -f $local.Unidentified.Count)
        }
        foreach ($n in $local.Notes) { Write-PromptNote $n }

        # Tenant apps
        Write-PromptHeader -Title 'Apps in this tenant'
        Write-PromptNote 'Reading app registrations and the Microsoft Graph permissions each one has been granted...'
        try {
            $inv = Get-PromptTenantAppInventory -GraphRoot $GraphRoot -AllowedHost $AllowedHost -TenantId $tenantId
        }
        catch {
            $code = Get-GraphErrorStatusCode -ErrorRecord $_
            if ($code -in @(401, 403)) {
                Write-PromptError 'Microsoft Graph refused the read (HTTP 403).'
                Write-PromptConsole '      The signed-in account or app needs Application.Read.All (or Directory.Read.All) with admin consent,' -Color Red
                Write-PromptConsole '      and a directory role such as Global Reader or Application Administrator.' -Color Red
                $result.Reason = 'Access denied reading app registrations.'
                return $result
            }
            throw
        }
        Write-PromptField -Label 'App registrations' -Value $inv.Apps.Count
        Write-PromptField -Label 'Permission source' -Value $inv.AssignmentSource

        $assessment = Get-PromptDiscoveryAssessment -Apps $inv.Apps -LocalCerts $local.Certificates -Requirements $requirements
        if (-not [string]::IsNullOrWhiteSpace($CurrentAppId) -and -not (@($inv.Apps | Where-Object { $_.AppId -eq $CurrentAppId }).Count -gt 0)) {
            Write-PromptNote "The app you are signed in with ($CurrentAppId) is registered in another tenant, so it is not listed here."
        }
        Write-PromptField -Label 'Apps with report roles' -Value $assessment.AppsWithRoles
        Write-PromptField -Label 'Apps using a local cert' -Value $assessment.CertMatchedApps
        $result.Outcome = $assessment.Outcome
        $result.Recommended = $assessment.Recommended

        Write-PromptDiscoveryResult -Assessment $assessment -TenantId $tenantId -Requirements $requirements -UnidentifiedPfx $local.Unidentified.Count -HadSearchPath $hadSearchPath

        if ($assessment.Outcome -eq 'A') {
            $rec = $assessment.Recommended
            if ($AutoSelect) {
                $picked = Resolve-PromptAutoSelectedApp -Assessment $assessment -CanAsk $CanAsk -WarningList $WarningList
                if ($null -ne $picked) { $result.SelectionWhy = [string]$picked.Why }
                if ($null -ne $picked -and $null -ne $picked.UseApp) {
                    $picked.UseApp.TenantId = $tenantId
                    $result.UseApp = $picked.UseApp
                }
            }
            elseif (-not [string]::IsNullOrWhiteSpace($CurrentAppId) -and $rec.AppId -eq $CurrentAppId) {
                Write-PromptOk 'This run is already using the recommended app.'
                $result.AlreadyCurrent = $true
            }
            elseif ($OfferUse) {
                Write-PromptConsole ''
                $useNow = if ($NoConfirm) { $true } else { Read-PromptYesNo -Question "Use '$($rec.Name)' and this certificate for this run now?" }
                if ($useNow) {
                    try {
                        $loaded = Get-PromptCertificateForUse -CertRecord $rec.BestHit.Cert
                        $result.UseApp = [pscustomobject]@{
                            AppId       = $rec.AppId
                            Name        = $rec.Name
                            TenantId    = $tenantId
                            Certificate = $loaded.Certificate
                            Thumbprint  = $loaded.Thumbprint
                            Source      = $loaded.Path
                        }
                        $result.SelectionWhy = "Accepted from -DiscoverApp."
                        Write-PromptOk "Continuing this run as '$($rec.Name)'."
                    }
                    catch {
                        Write-PromptError "Could not load the certificate: $($_.Exception.Message)"
                        Write-PromptNote 'Use the command line printed above instead.'
                    }
                }
                else {
                    Write-PromptNote 'Not using it now. Use the command line printed above whenever you like.'
                }
            }
        }
        Write-PromptConsole ''
        Write-PromptConsole ('  ' + ('-' * 66)) -Color DarkGray
        Write-PromptNote 'Discovery was read-only: nothing in the tenant was changed.'
    }
    finally {
        if ($openedSession) {
            try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { Write-Debug "Disconnect failed: $($_.Exception.Message)" }
        }
    }
    return $result
}


# Prompts (masked, twice) for a new certificate password and returns it as a SecureString. The password is never echoed.
function Read-PromptNewPassword {
    $pw1 = Read-Host '    Choose a password for the certificate (.pfx) file' -AsSecureString
    $pw2 = Read-Host '    Re-enter the password to confirm' -AsSecureString
    $b1 = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($pw1)
    $b2 = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($pw2)
    try {
        $plain1 = [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($b1)
        $plain2 = [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($b2)
        if ($plain1 -cne $plain2) { throw 'The two passwords did not match. Nothing was written.' }
        if ($plain1.Length -lt 8) { throw 'Use a password of at least 8 characters. Nothing was written.' }
    }
    finally {
        if ($b1 -ne [IntPtr]::Zero) { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b1) }
        if ($b2 -ne [IntPtr]::Zero) { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b2) }
        $plain1 = $null; $plain2 = $null
    }
    return $pw1
}

# Creates a 2-year self-signed certificate and writes the private-key .pfx and public .cer files (never overwrites).
function New-PromptSelfSignedCertificateFile {
    param(
        [Parameter(Mandatory)][string]$SubjectName,
        [Parameter(Mandatory)][string]$PfxPath,
        [Parameter(Mandatory)][string]$CerPath,
        [Parameter(Mandatory)][System.Security.SecureString]$Password
    )
    foreach ($p in @($PfxPath, $CerPath)) {
        if (Test-Path -LiteralPath $p) { throw "Refusing to overwrite existing file '$p'. Choose another -CertificateOutputPath." }
    }
    $isWindowsHost = ($PSVersionTable.PSVersion.Major -lt 6) -or ($IsWindows -eq $true)
    $rsa = [System.Security.Cryptography.RSA]::Create(2048)
    $req = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new("CN=$SubjectName", $rsa, [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
    $req.CertificateExtensions.Add([System.Security.Cryptography.X509Certificates.X509KeyUsageExtension]::new([System.Security.Cryptography.X509Certificates.X509KeyUsageFlags]::DigitalSignature, $false))
    $cert = $req.CreateSelfSigned([DateTimeOffset]::UtcNow.AddMinutes(-5), [DateTimeOffset]::UtcNow.AddYears(2))
    [System.IO.File]::WriteAllBytes($PfxPath, $cert.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Pfx, $Password))
    [System.IO.File]::WriteAllBytes($CerPath, $cert.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Cert))
    if (-not $isWindowsHost -and (Get-Command chmod -ErrorAction SilentlyContinue)) { & chmod 600 $PfxPath }
    return $cert
}

# Adds the report's missing Microsoft Graph application roles to an EXISTING app registration and grants admin consent.
# Idempotent: roles already granted (directly or through a broader role such as Directory.Read.All) are left alone.
function Invoke-PromptGrantMissingPermission {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][string]$TargetAppId,
        [string]$TargetTenantId,
        [switch]$WithAudit,
        [switch]$DeviceCode,
        [string]$GraphEnvironment = 'Global'
    )

    $graphRoots = @{ Global = 'https://graph.microsoft.com'; USGov = 'https://graph.microsoft.us'; USGovDoD = 'https://dod-graph.microsoft.us' }
    $graphRoot = $graphRoots[$GraphEnvironment]
    $graphHost = ([uri]$graphRoot).Host
    $graphAppId = '00000003-0000-0000-c000-000000000000'
    $requirements = Get-PromptReportRoleRequirement -WithAudit:$WithAudit

    Write-PromptBanner -Title 'GRANT MISSING PERMISSIONS' -Subtitle 'Adds the report''s Microsoft Graph application roles to an existing app registration.'
    Write-PromptHeader -Title 'What this will do'
    Write-PromptField -Label 'App (client) ID' -Value $TargetAppId
    Write-PromptField -Label 'Sign-in' -Value 'Interactive admin sign-in (Application.ReadWrite.All,'
    Write-PromptConsole '                               AppRoleAssignment.ReadWrite.All)' -Color Gray
    Write-PromptConsole '    Roles the report needs (only the missing ones are added):' -Color Gray
    foreach ($r in $requirements) { Write-PromptConsole ('      - {0,-38} {1}' -f $r.Name, $r.Why) -Color Gray }
    Write-PromptNote 'Needs an admin who can edit app registrations AND grant Graph application permissions'
    Write-PromptNote '(for example Global Administrator, or Privileged Role Administrator + Application Administrator).'

    if (-not $PSCmdlet.ShouldProcess("Entra app $TargetAppId", 'Sign in as admin, add the missing Microsoft Graph application roles to the app and grant admin consent')) {
        Write-PromptNote 'No sign-in performed and nothing was changed (preview / declined).'
        return
    }
    if (@('Connect-MgGraph', 'Invoke-MgGraphRequest', 'Get-MgContext', 'Disconnect-MgGraph') | Where-Object { -not (Get-Command $_ -ErrorAction SilentlyContinue) }) {
        throw 'Microsoft.Graph.Authentication is required. Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
    }

    $connectedHere = $false
    try {
        Write-PromptHeader -Title 'Sign in as an administrator' -Step '1/4'
        $connect = @{
            Scopes      = @('Application.ReadWrite.All', 'AppRoleAssignment.ReadWrite.All')
            Environment = $GraphEnvironment
            NoWelcome   = $true
            ErrorAction = 'Stop'
        }
        if ($TargetTenantId) { $connect.TenantId = $TargetTenantId }
        if ($DeviceCode) { $connect.UseDeviceCode = $true }
        Connect-MgGraph @connect | Out-Null
        $connectedHere = $true
        $ctx = Get-MgContext
        $tenantId = [string]$ctx.TenantId
        Write-PromptOk "Signed in as $($ctx.Account)"
        Write-PromptField -Label 'Tenant ID' -Value $tenantId

        Write-PromptHeader -Title 'Check the app' -Step '2/4'
        $appList = @(Get-GraphCollection -Uri "$graphRoot/v1.0/applications?`$filter=appId eq '$TargetAppId'&`$select=id,appId,displayName,requiredResourceAccess" -AllowedHost $graphHost)
        if ($appList.Count -eq 0) { throw "No app registration with ID $TargetAppId exists in tenant $tenantId. (An app owned by another tenant cannot be changed from here.)" }
        $app = $appList[0]
        Write-PromptField -Label 'App registration' -Value "$($app.displayName)"
        $spList = @(Get-GraphCollection -Uri "$graphRoot/v1.0/servicePrincipals?`$filter=appId eq '$TargetAppId'&`$select=id,appId,accountEnabled" -AllowedHost $graphHost)
        $sp = if ($spList.Count -gt 0) { $spList[0] } else { $null }
        Write-PromptField -Label 'Service principal' -Value $(if ($sp) { 'exists' } else { 'missing - will be created' })

        $graphSp = Invoke-GraphRequestWithRetry -Uri "$graphRoot/v1.0/servicePrincipals(appId='$graphAppId')?`$select=id,appRoles" -AllowedHost $graphHost
        $roleById = @{}
        $roleByName = @{}
        foreach ($r in @($graphSp.appRoles)) {
            if ($r.value -and $r.isEnabled -and (@($r.allowedMemberTypes) -contains 'Application')) { $roleById[[string]$r.id] = [string]$r.value; $roleByName[[string]$r.value] = [string]$r.id }
        }
        $assignments = @()
        if ($sp) { $assignments = @(Get-GraphCollection -Uri "$graphRoot/v1.0/servicePrincipals/$($sp.id)/appRoleAssignments" -AllowedHost $graphHost | Where-Object { [string]$_.resourceId -eq [string]$graphSp.id }) }
        $grantedNames = @($assignments | ForEach-Object { $roleById[[string]$_.appRoleId] } | Where-Object { $_ })
        $declared = [System.Collections.Generic.List[object]]::new()
        foreach ($rra in @($app.requiredResourceAccess)) {
            if ([string]$rra.resourceAppId -eq $graphAppId) { foreach ($ra in @($rra.resourceAccess)) { $declared.Add(@{ id = [string]$ra.id; type = [string]$ra.type }) } }
        }

        $gap = Get-PromptAppRoleGap -GrantedRoles $grantedNames -Requirements $requirements
        $toAdd = [System.Collections.Generic.List[object]]::new()
        foreach ($req in $gap.Missing) {
            $pickName = $null
            foreach ($cand in @($req.Grant)) { if ($roleByName.ContainsKey($cand)) { $pickName = $cand; break } }
            if (-not $pickName) {
                if ($req.Name -eq 'AiEnterpriseInteraction.Read.All') { throw 'This tenant does not offer AiEnterpriseInteraction.Read.All as a Graph application role.' }
                Write-PromptWarning -Message "Graph role '$($req.Name)' is not available in this tenant; skipping."
                continue
            }
            $rid = $roleByName[$pickName]
            $toAdd.Add([pscustomobject]@{
                    Role      = $pickName
                    Id        = $rid
                    Why       = $req.Why
                    NeedsDeclare = (-not ($declared | Where-Object { $_.id -eq $rid }))
                })
        }
        $highPriv = @($grantedNames | Where-Object { Test-PromptHighPrivilegeRole $_ } | Select-Object -Unique)

        Write-PromptHeader -Title 'What will change' -Step '3/4'
        foreach ($s in $gap.Satisfied) {
            $via = if ($s.Via -ne $s.Name) { " (covered by $($s.Via))" } else { '' }
            Write-PromptConsole ('    [=] {0,-38} already granted{1}' -f $s.Name, $via) -Color DarkGray
        }
        foreach ($a in $toAdd) {
            $what = if ($a.NeedsDeclare) { 'request permission + grant admin consent' } else { 'grant admin consent (already requested)' }
            Write-PromptConsole ('    [+] {0,-38} {1}' -f $a.Role, $what) -Color Yellow
        }
        if (-not $sp) { Write-PromptConsole '    [+] Service principal (enterprise application)   create' -Color Yellow }
        if ($highPriv.Count -gt 0) {
            Write-PromptWarning -Message "This app already holds write / high-privilege roles: $($highPriv -join ', ')."
            Write-PromptConsole '      Adding a read permission to a privileged app widens the blast radius of its certificate.' -Color Yellow
        }
        if ($toAdd.Count -eq 0 -and $sp) {
            Write-PromptOk 'The app already has every role the report needs. Nothing was changed.'
            return
        }
        if ($ConfirmPreference -ne 'None') {
            Write-PromptConsole ''
            $answer = Read-Host '    Type YES to make these changes in the tenant (anything else cancels)'
            if ($answer -cne 'YES') { Write-PromptNote 'Cancelled. Nothing was changed.'; return }
        }

        Write-PromptHeader -Title 'Apply the changes' -Step '4/4'
        $changes = [System.Collections.Generic.List[string]]::new()
        if (-not $sp) {
            for ($try = 1; $try -le 6 -and -not $sp; $try++) {
                try { $sp = Invoke-MgGraphRequest -Method POST -Uri "$graphRoot/v1.0/servicePrincipals" -Body (@{ appId = $TargetAppId } | ConvertTo-Json) -ContentType 'application/json' -OutputType PSObject }
                catch { if ($try -eq 6) { throw }; Start-Sleep -Seconds 4 }
            }
            Write-PromptOk 'Created service principal (enterprise application)'
            $changes.Add('Created the service principal')
        }
        $needDeclare = @($toAdd | Where-Object { $_.NeedsDeclare })
        if ($needDeclare.Count -gt 0) {
            foreach ($a in $needDeclare) { $declared.Add(@{ id = $a.Id; type = 'Role' }) }
            $others = @($app.requiredResourceAccess | Where-Object { [string]$_.resourceAppId -ne $graphAppId } | ForEach-Object { @{ resourceAppId = [string]$_.resourceAppId; resourceAccess = @($_.resourceAccess | ForEach-Object { @{ id = [string]$_.id; type = [string]$_.type } }) } })
            $rraBody = @($others) + @(@{ resourceAppId = $graphAppId; resourceAccess = $declared.ToArray() })
            Invoke-MgGraphRequest -Method PATCH -Uri "$graphRoot/v1.0/applications/$($app.id)" -Body (@{ requiredResourceAccess = $rraBody } | ConvertTo-Json -Depth 8) -ContentType 'application/json' | Out-Null
            foreach ($a in $needDeclare) { Write-PromptOk "$($a.Role) - added to the app's requested permissions"; $changes.Add("Requested permission $($a.Role)") }
        }
        foreach ($a in $toAdd) {
            Invoke-MgGraphRequest -Method POST -Uri "$graphRoot/v1.0/servicePrincipals/$($sp.id)/appRoleAssignments" -Body (@{ principalId = $sp.id; resourceId = $graphSp.id; appRoleId = $a.Id } | ConvertTo-Json) -ContentType 'application/json' | Out-Null
            Write-PromptOk "$($a.Role) - admin consent granted"
            $changes.Add("Granted admin consent for $($a.Role)")
        }

        $after = @(Get-GraphCollection -Uri "$graphRoot/v1.0/servicePrincipals/$($sp.id)/appRoleAssignments" -AllowedHost $graphHost | Where-Object { [string]$_.resourceId -eq [string]$graphSp.id })
        $afterNames = @($after | ForEach-Object { $roleById[[string]$_.appRoleId] } | Where-Object { $_ })
        $stillMissing = @($toAdd | Where-Object { $afterNames -notcontains $_.Role })

        Write-PromptBanner -Title 'PERMISSIONS UPDATED' -Color Green
        Write-PromptField -Label 'App' -Value "$($app.displayName) ($TargetAppId)" -Color Green
        Write-PromptField -Label 'Tenant ID' -Value $tenantId -Color Green
        Write-PromptConsole '    What changed:' -Color White
        foreach ($c in $changes) { Write-PromptConsole "      - $c" -Color Green }
        if ($stillMissing.Count -gt 0) {
            Write-PromptWarning -Message "Not visible yet after the change: $(($stillMissing | ForEach-Object { $_.Role }) -join ', '). Entra can take a minute; re-run -DiscoverApp to confirm."
        }
        else {
            Write-PromptOk 'Verified: every added role now shows as granted.'
        }
        Write-PromptConsole ''
        Write-PromptNote 'Permissions can take 1-5 minutes to take effect. If the first run says access is denied, wait and retry.'
        Write-PromptNote "Next: run the report with this app and its certificate (find them with: .\ai-prompt-report.ps1 -DiscoverApp -CertificateSearchPath <folder> -TenantId $tenantId)."
    }
    finally {
        if ($connectedHere) { try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { Write-Debug "Disconnect failed: $($_.Exception.Message)" } }
    }
}

# Creates a new self-signed certificate and appends it to an EXISTING app registration's certificates (nothing is removed).
function Invoke-PromptAddCertificateToApp {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][string]$TargetAppId,
        [string]$TargetTenantId,
        [string]$CertificateFile,
        [switch]$DeviceCode,
        [string]$GraphEnvironment = 'Global'
    )

    $graphRoots = @{ Global = 'https://graph.microsoft.com'; USGov = 'https://graph.microsoft.us'; USGovDoD = 'https://dod-graph.microsoft.us' }
    $graphRoot = $graphRoots[$GraphEnvironment]
    $graphHost = ([uri]$graphRoot).Host
    $baseDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).ProviderPath }

    Write-PromptBanner -Title 'ADD CERTIFICATE TO APP' -Subtitle 'Adds a new certificate to an existing app registration. Existing certificates are kept.'
    Write-PromptHeader -Title 'What this will do'
    Write-PromptField -Label 'App (client) ID' -Value $TargetAppId
    Write-PromptField -Label 'Sign-in' -Value 'Interactive admin sign-in (Application.ReadWrite.All)'
    Write-PromptField -Label 'New certificate files' -Value $(if ($CertificateFile) { $CertificateFile } else { '<app name>.pfx and .cer next to this script' })
    Write-PromptNote 'The .pfx password is typed at a masked prompt and is never displayed, logged or stored.'
    Write-PromptNote 'Needs an admin who can edit the app registration (Application Administrator, Cloud Application Administrator or owner).'

    if (-not $PSCmdlet.ShouldProcess("Entra app $TargetAppId", 'Sign in as admin, create a new self-signed certificate and add its public key to the app (existing certificates are kept)')) {
        Write-PromptNote 'No sign-in performed and nothing was changed (preview / declined).'
        return
    }
    if (@('Connect-MgGraph', 'Invoke-MgGraphRequest', 'Get-MgContext', 'Disconnect-MgGraph') | Where-Object { -not (Get-Command $_ -ErrorAction SilentlyContinue) }) {
        throw 'Microsoft.Graph.Authentication is required. Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
    }

    $connectedHere = $false
    try {
        Write-PromptHeader -Title 'Sign in as an administrator' -Step '1/4'
        $connect = @{ Scopes = @('Application.ReadWrite.All'); Environment = $GraphEnvironment; NoWelcome = $true; ErrorAction = 'Stop' }
        if ($TargetTenantId) { $connect.TenantId = $TargetTenantId }
        if ($DeviceCode) { $connect.UseDeviceCode = $true }
        Connect-MgGraph @connect | Out-Null
        $connectedHere = $true
        $ctx = Get-MgContext
        $tenantId = [string]$ctx.TenantId
        Write-PromptOk "Signed in as $($ctx.Account)"
        Write-PromptField -Label 'Tenant ID' -Value $tenantId

        Write-PromptHeader -Title 'Check the app' -Step '2/4'
        $appList = @(Get-GraphCollection -Uri "$graphRoot/v1.0/applications?`$filter=appId eq '$TargetAppId'&`$select=id,appId,displayName,keyCredentials" -AllowedHost $graphHost)
        if ($appList.Count -eq 0) { throw "No app registration with ID $TargetAppId exists in tenant $tenantId. (An app owned by another tenant cannot be changed from here.)" }
        $app = $appList[0]
        Write-PromptField -Label 'App registration' -Value "$($app.displayName)"
        $existingKeys = @($app.keyCredentials | Where-Object { $null -ne $_ })
        Write-PromptField -Label 'Existing certificates' -Value $existingKeys.Count
        foreach ($k in $existingKeys) {
            $end = ConvertTo-PromptUtcDate $k.endDateTime
            Write-PromptConsole ('      {0}  {1}  expires {2}' -f (ConvertFrom-PromptKeyIdentifier ([string]$k.customKeyIdentifier)).PadRight(8).Substring(0, 8), ([string]$k.displayName).PadRight(30).Substring(0, 30), $(if ($end) { $end.ToString('yyyy-MM-dd') } else { 'unknown' })) -Color Gray
        }

        $safeName = ([string]$app.displayName -replace '[^A-Za-z0-9._-]', '_')
        if ([string]::IsNullOrWhiteSpace($safeName)) { $safeName = $TargetAppId }
        $pfxPath = if ($CertificateFile) { $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($CertificateFile) } else { Join-Path $baseDir "$safeName.pfx" }
        $cerPath = [System.IO.Path]::ChangeExtension($pfxPath, '.cer')
        foreach ($p in @($pfxPath, $cerPath)) { if (Test-Path -LiteralPath $p) { throw "Refusing to overwrite existing file '$p'. Choose another -CertificateOutputPath." } }

        Write-PromptHeader -Title 'What will change' -Step '3/4'
        Write-PromptConsole ('    [=] {0} existing certificate(s) stay exactly as they are' -f $existingKeys.Count) -Color DarkGray
        Write-PromptConsole '    [+] one new self-signed certificate (valid 2 years) is added to the app' -Color Yellow
        Write-PromptField -Label 'Private key file' -Value $pfxPath
        Write-PromptField -Label 'Public certificate file' -Value $cerPath
        if ($ConfirmPreference -ne 'None') {
            Write-PromptConsole ''
            $answer = Read-Host '    Type YES to make these changes in the tenant (anything else cancels)'
            if ($answer -cne 'YES') { Write-PromptNote 'Cancelled. Nothing was changed.'; return }
        }

        Write-PromptHeader -Title 'Create and add the certificate' -Step '4/4'
        $secret = Read-PromptNewPassword
        $cert = New-PromptSelfSignedCertificateFile -SubjectName $safeName -PfxPath $pfxPath -CerPath $cerPath -Password $secret
        Write-PromptOk "Created certificate $($cert.Thumbprint)"
        Write-PromptNote 'Keep the .pfx and its password safe. They are the app''s credentials and are never stored by this script.'

        $keys = [System.Collections.Generic.List[object]]::new()
        foreach ($k in $existingKeys) {
            $keys.Add(@{ keyId = $k.keyId; type = $k.type; usage = $k.usage; displayName = $k.displayName; startDateTime = $k.startDateTime; endDateTime = $k.endDateTime })
        }
        $keys.Add(@{
                type          = 'AsymmetricX509Cert'
                usage         = 'Verify'
                displayName   = "$safeName $($cert.NotBefore.ToString('yyyy-MM-dd'))"
                key           = [Convert]::ToBase64String($cert.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Cert))
                startDateTime = $cert.NotBefore.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
                endDateTime   = $cert.NotAfter.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
            })
        try {
            Invoke-MgGraphRequest -Method PATCH -Uri "$graphRoot/v1.0/applications/$($app.id)" -Body (@{ keyCredentials = $keys.ToArray() } | ConvertTo-Json -Depth 6) -ContentType 'application/json' | Out-Null
        }
        catch {
            Write-PromptError "Could not add the certificate to the app: $($_.Exception.Message)"
            Write-PromptNote "The files were created. Upload '$cerPath' manually: $(Get-PromptEntraAppLink -AppId $TargetAppId -Page Credentials)"
            throw
        }

        $afterApp = @(Get-GraphCollection -Uri "$graphRoot/v1.0/applications?`$filter=appId eq '$TargetAppId'&`$select=id,keyCredentials" -AllowedHost $graphHost)[0]
        $afterKeys = @($afterApp.keyCredentials | Where-Object { $null -ne $_ })
        $afterIds = @($afterKeys | ForEach-Object { [string]$_.keyId })
        $lost = @($existingKeys | Where-Object { $afterIds -notcontains [string]$_.keyId })
        $newThumb = $cert.Thumbprint
        $newVisible = @($afterKeys | Where-Object { (ConvertFrom-PromptKeyIdentifier ([string]$_.customKeyIdentifier)) -eq $newThumb }).Count -gt 0

        Write-PromptBanner -Title 'CERTIFICATE ADDED' -Color Green
        Write-PromptField -Label 'App' -Value "$($app.displayName) ($TargetAppId)" -Color Green
        Write-PromptField -Label 'Tenant ID' -Value $tenantId -Color Green
        Write-PromptField -Label 'New certificate thumbprint' -Value $newThumb -Color Green
        Write-PromptField -Label 'Private key file' -Value $pfxPath -Color Green
        Write-PromptField -Label 'Public certificate file' -Value $cerPath -Color Green
        Write-PromptConsole '    What changed:' -Color White
        Write-PromptConsole "      - Added certificate $newThumb to the app (now $($afterKeys.Count) certificate(s))" -Color Green
        if ($lost.Count -gt 0) {
            Write-PromptError "WARNING: $($lost.Count) previously registered certificate(s) are no longer on the app: $(($lost | ForEach-Object { $_.displayName }) -join ', ')."
            Write-PromptNote "Re-upload their public .cer files here: $(Get-PromptEntraAppLink -AppId $TargetAppId -Page Credentials)"
        }
        else {
            Write-PromptOk "Verified: all $($existingKeys.Count) existing certificate(s) are still on the app."
        }
        if (-not $newVisible) { Write-PromptWarning -Message 'The new certificate is not visible on the app yet. Entra can take a minute; re-run -DiscoverApp to confirm.' }
        Write-PromptConsole ''
        Write-PromptConsole '    Run the report with:' -Color White
        Write-PromptPfxPasswordHint -Indent 6
        Write-PromptConsole "      .\ai-prompt-report.ps1 -TenantId $tenantId -ClientId $TargetAppId ``" -Color Cyan
        Write-PromptConsole "          -CertificatePath '$pfxPath' -CertificatePasswordEnvironmentVariable AIPROMPT_PFX_PASSWORD" -Color Cyan
        Write-PromptNote 'The app still needs the report''s Graph roles: check with -DiscoverApp, add with -GrantMissingPermissions -AppId <id>.'
    }
    finally {
        if ($connectedHere) { try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { Write-Debug "Disconnect failed: $($_.Exception.Message)" } }
    }
}

# ---------------------------------------------------------------------------
# -CreateApp : one-off creation of the app registration this report needs
# ---------------------------------------------------------------------------

# Creates (or reuses) an Entra app registration + service principal, a self-signed certificate, and grants the
# Microsoft Graph application roles the report uses. Idempotent: existing app/roles/certificate are reused.
function Invoke-AiPromptReportAppSetup {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingConvertToSecureStringWithPlainText', '')]
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][string]$Name,
        [string]$TargetTenantId,
        [string]$CertificateFile,
        [switch]$WithAudit,
        [switch]$DeviceCode,
        [string]$GraphEnvironment = 'Global'
    )

    $graphRoots = @{ Global = 'https://graph.microsoft.com'; USGov = 'https://graph.microsoft.us'; USGovDoD = 'https://dod-graph.microsoft.us' }
    $graphRoot = $graphRoots[$GraphEnvironment]
    $graphAppId = '00000003-0000-0000-c000-000000000000'
    $isWindowsHost = ($PSVersionTable.PSVersion.Major -lt 6) -or ($IsWindows -eq $true)
    $baseDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).ProviderPath }
    if ([string]::IsNullOrWhiteSpace($CertificateFile)) { $CertificateFile = Join-Path $baseDir "$Name.pfx" }
    $CertificateFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($CertificateFile)
    $cerFile = [System.IO.Path]::ChangeExtension($CertificateFile, '.cer')

    # (display name, why it is needed, acceptable alternatives when the first is not offered)
    $roleSpecs = [System.Collections.Generic.List[object]]::new()
    $roleSpecs.Add([pscustomobject]@{ Name = 'AiEnterpriseInteraction.Read.All'; Why = 'Read user prompts and AI responses (required)'; Alt = @() })
    $roleSpecs.Add([pscustomobject]@{ Name = 'User.Read.All'; Why = 'List users and resolve names'; Alt = @() })
    $roleSpecs.Add([pscustomobject]@{ Name = 'LicenseAssignment.Read.All'; Why = 'Find Copilot-licensed users'; Alt = @('Organization.Read.All') })
    if ($WithAudit) {
        $roleSpecs.Add([pscustomobject]@{ Name = 'AuditLogsQuery.Read.All'; Why = 'Purview audit search (-IncludePurviewAudit)'; Alt = @() })
        $roleSpecs.Add([pscustomobject]@{ Name = 'InformationProtectionPolicy.Read.All'; Why = 'Resolve sensitivity label names (optional)'; Alt = @() })
    }

    Write-PromptBanner -Title 'CREATE REPORT APP' -Subtitle 'One-off setup of the app registration used by the AI prompt report.'
    Write-PromptHeader -Title 'What this will do'
    Write-PromptField -Label 'App name' -Value $Name
    Write-PromptField -Label 'Sign-in' -Value 'Interactive admin sign-in (Application.ReadWrite.All,'
    Write-PromptConsole '                               AppRoleAssignment.ReadWrite.All)' -Color Gray
    Write-PromptField -Label 'Certificate (private)' -Value $CertificateFile
    Write-PromptField -Label 'Certificate (public)' -Value $cerFile
    Write-PromptConsole '    Microsoft Graph application permissions to grant:' -Color Gray
    foreach ($spec in $roleSpecs) {
        Write-PromptConsole ('      - {0,-38} {1}' -f $spec.Name, $spec.Why) -Color Gray
    }
    Write-PromptNote 'Needs an admin who can create apps AND grant Graph application permissions'
    Write-PromptNote '(for example Global Administrator, or Privileged Role Administrator + Application Administrator).'

    if (-not $PSCmdlet.ShouldProcess("Entra tenant $(if ($TargetTenantId) { $TargetTenantId } else { '(chosen at sign-in)' })", "Sign in as admin, create or reuse app '$Name', create certificate '$CertificateFile', and grant $($roleSpecs.Count) Graph application permission(s)")) {
        Write-PromptNote 'No sign-in performed and nothing was created (preview / declined).'
        return
    }

    if (@('Connect-MgGraph', 'Invoke-MgGraphRequest', 'Get-MgContext', 'Disconnect-MgGraph') | Where-Object { -not (Get-Command $_ -ErrorAction SilentlyContinue) }) {
        throw 'Microsoft.Graph.Authentication is required. Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
    }
    if ((Test-Path -LiteralPath $CertificateFile) -and -not (Test-Path -LiteralPath $cerFile)) {
        throw "Refusing to overwrite existing file '$CertificateFile'. Choose another -CertificateOutputPath."
    }

    $connectedHere = $false
    try {
        Write-PromptHeader -Title 'Sign in as an administrator' -Step '1/5'
        $connect = @{
            Scopes      = @('Application.ReadWrite.All', 'AppRoleAssignment.ReadWrite.All')
            Environment = $GraphEnvironment
            NoWelcome   = $true
            ErrorAction = 'Stop'
        }
        if ($TargetTenantId) { $connect.TenantId = $TargetTenantId }
        if ($DeviceCode) { $connect.UseDeviceCode = $true }
        Connect-MgGraph @connect | Out-Null
        $connectedHere = $true
        $ctx = Get-MgContext
        $tenantId = [string]$ctx.TenantId
        Write-PromptOk "Signed in as $($ctx.Account)"
        Write-PromptField -Label 'Tenant ID' -Value $tenantId

        # Discover current state
        Write-PromptHeader -Title 'Check what already exists' -Step '2/5'
        $escName = $Name.Replace("'", "''")
        $found = @((Invoke-MgGraphRequest -Method GET -Uri "$graphRoot/v1.0/applications?`$filter=displayName eq '$escName'&`$select=id,appId,displayName,keyCredentials,requiredResourceAccess" -OutputType PSObject).value)
        if ($found.Count -gt 1) { throw "More than one app named '$Name' exists in this tenant. Delete or rename the extras, or use -AppName." }
        $app = if ($found.Count -eq 1) { $found[0] } else { $null }

        $graphSp = Invoke-MgGraphRequest -Method GET -Uri "$graphRoot/v1.0/servicePrincipals(appId='$graphAppId')?`$select=id,appRoles" -OutputType PSObject
        $resolvedRoles = [System.Collections.Generic.List[object]]::new()
        foreach ($spec in $roleSpecs) {
            $candidates = @($spec.Name) + @($spec.Alt)
            $pick = $null
            foreach ($cand in $candidates) {
                $pick = @($graphSp.appRoles | Where-Object { $_.value -eq $cand -and $_.isEnabled -and ($_.allowedMemberTypes -contains 'Application') }) | Select-Object -First 1
                if ($pick) { break }
            }
            if (-not $pick) {
                if ($spec.Name -eq 'AiEnterpriseInteraction.Read.All') { throw 'This tenant does not offer AiEnterpriseInteraction.Read.All as a Graph application role.' }
                Write-PromptWarning -Message "Graph role '$($spec.Name)' is not available in this tenant; skipping."
                continue
            }
            $resolvedRoles.Add([pscustomobject]@{ Value = [string]$pick.value; Id = [string]$pick.id; Why = $spec.Why })
        }

        $sp = $null
        $existingAssignments = @()
        if ($app) {
            $spList = @((Invoke-MgGraphRequest -Method GET -Uri "$graphRoot/v1.0/servicePrincipals?`$filter=appId eq '$($app.appId)'&`$select=id,appId" -OutputType PSObject).value)
            if ($spList.Count -gt 0) {
                $sp = $spList[0]
                $existingAssignments = @((Invoke-MgGraphRequest -Method GET -Uri "$graphRoot/v1.0/servicePrincipals/$($sp.id)/appRoleAssignments?`$top=100" -OutputType PSObject).value)
            }
        }
        $missingRoles = @($resolvedRoles | Where-Object { $rid = $_.Id; -not ($existingAssignments | Where-Object { $_.appRoleId -eq $rid -and $_.resourceId -eq $graphSp.id }) })

        $reuseCert = $false
        $cert = $null
        if ((Test-Path -LiteralPath $cerFile) -and $app) {
            $local = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($cerFile)
            $registered = @($app.keyCredentials | Where-Object {
                    $_.customKeyIdentifier -and ((ConvertFrom-PromptKeyIdentifier ([string]$_.customKeyIdentifier)) -eq $local.Thumbprint)
                })
            if ($registered.Count -gt 0) { $reuseCert = $true; $cert = $local }
        }

        Write-PromptField -Label 'App registration' -Value $(if ($app) { "exists ($($app.appId)) - will be reused" } else { 'not found - will be created' })
        Write-PromptField -Label 'Service principal' -Value $(if ($sp) { 'exists' } else { 'will be created' })
        Write-PromptField -Label 'Certificate' -Value $(if ($reuseCert) { "already registered ($($cert.Thumbprint)) - will be reused" } else { 'new self-signed certificate (2 years) will be created and uploaded' })
        Write-PromptField -Label 'Permissions to grant' -Value $(if ($missingRoles.Count -gt 0) { ($missingRoles | ForEach-Object { $_.Value }) -join ', ' } else { 'none - all already granted' })
        if (-not $app -or -not $sp -or -not $reuseCert -or $missingRoles.Count -gt 0) {
            if ($ConfirmPreference -ne 'None') {
                Write-PromptConsole ''
                $answer = Read-Host '    Type YES to make these changes in the tenant (anything else cancels)'
                if ($answer -cne 'YES') { Write-PromptNote 'Cancelled. Nothing was changed.'; return }
            }
        }

        # Create or reuse the app
        Write-PromptHeader -Title 'Create the app registration' -Step '3/5'
        if (-not $app) {
            $app = Invoke-MgGraphRequest -Method POST -Uri "$graphRoot/v1.0/applications" -Body (@{ displayName = $Name; signInAudience = 'AzureADMyOrg' } | ConvertTo-Json) -ContentType 'application/json' -OutputType PSObject
            Write-PromptOk "Created app registration '$Name' ($($app.appId))"
        }
        else {
            Write-PromptOk "Reusing app registration '$Name' ($($app.appId))"
        }
        if (-not $sp) {
            for ($try = 1; $try -le 6 -and -not $sp; $try++) {
                try {
                    $sp = Invoke-MgGraphRequest -Method POST -Uri "$graphRoot/v1.0/servicePrincipals" -Body (@{ appId = $app.appId } | ConvertTo-Json) -ContentType 'application/json' -OutputType PSObject
                }
                catch {
                    if ($try -eq 6) { throw }
                    Start-Sleep -Seconds 4   # new app registrations can take a few seconds to replicate
                }
            }
            Write-PromptOk 'Created service principal (enterprise application)'
        }
        else {
            Write-PromptOk 'Service principal already present'
        }

        # Certificate
        Write-PromptHeader -Title 'Certificate' -Step '4/5'
        if (-not $reuseCert) {
            if (Test-Path -LiteralPath $CertificateFile) { throw "Refusing to overwrite existing file '$CertificateFile'. Choose another -CertificateOutputPath." }
            $pw1 = Read-Host '    Choose a password for the certificate (.pfx) file' -AsSecureString
            $pw2 = Read-Host '    Re-enter the password to confirm' -AsSecureString
            $b1 = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($pw1)
            $b2 = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($pw2)
            try {
                $plain1 = [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($b1)
                $plain2 = [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($b2)
                if ($plain1 -cne $plain2) { throw 'The two passwords did not match. Nothing was written; run -CreateApp again to retry.' }
                if ($plain1.Length -lt 8) { throw 'Use a password of at least 8 characters.' }
                $rsa = [System.Security.Cryptography.RSA]::Create(2048)
                $req = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new("CN=$Name", $rsa, [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
                $req.CertificateExtensions.Add([System.Security.Cryptography.X509Certificates.X509KeyUsageExtension]::new([System.Security.Cryptography.X509Certificates.X509KeyUsageFlags]::DigitalSignature, $false))
                $cert = $req.CreateSelfSigned([DateTimeOffset]::UtcNow.AddMinutes(-5), [DateTimeOffset]::UtcNow.AddYears(2))
                [System.IO.File]::WriteAllBytes($CertificateFile, $cert.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Pfx, $plain1))
                [System.IO.File]::WriteAllBytes($cerFile, $cert.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Cert))
            }
            finally {
                if ($b1 -ne [IntPtr]::Zero) { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b1) }
                if ($b2 -ne [IntPtr]::Zero) { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b2) }
                $plain1 = $null; $plain2 = $null
            }
            if (-not $isWindowsHost -and (Get-Command chmod -ErrorAction SilentlyContinue)) { & chmod 600 $CertificateFile }
            Write-PromptOk "Created certificate $($cert.Thumbprint)"
            Write-PromptField -Label 'Private key file' -Value $CertificateFile
            Write-PromptNote 'Keep the .pfx and its password safe. They are the app''s credentials and are never stored by this script.'

            # Upload public key (keep any keys the app already has)
            $keys = [System.Collections.Generic.List[object]]::new()
            foreach ($k in @($app.keyCredentials)) {
                if ($null -eq $k) { continue }
                $keys.Add(@{ keyId = $k.keyId; type = $k.type; usage = $k.usage; displayName = $k.displayName; startDateTime = $k.startDateTime; endDateTime = $k.endDateTime })
            }
            $keys.Add(@{
                    type          = 'AsymmetricX509Cert'
                    usage         = 'Verify'
                    displayName   = "$Name $($cert.NotBefore.ToString('yyyy-MM-dd'))"
                    key           = [Convert]::ToBase64String($cert.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Cert))
                    startDateTime = $cert.NotBefore.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
                    endDateTime   = $cert.NotAfter.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
                })
            try {
                Invoke-MgGraphRequest -Method PATCH -Uri "$graphRoot/v1.0/applications/$($app.id)" -Body (@{ keyCredentials = $keys.ToArray() } | ConvertTo-Json -Depth 6) -ContentType 'application/json' | Out-Null
                Write-PromptOk 'Uploaded the public certificate to the app'
            }
            catch {
                Write-PromptWarning -Message "Could not upload the certificate automatically: $($_.Exception.Message)"
                Write-PromptNote "Upload '$cerFile' manually: Entra admin center > App registrations > $Name > Certificates & secrets > Certificates > Upload certificate."
            }
        }
        else {
            Write-PromptOk "Certificate $($cert.Thumbprint) is already registered on the app"
        }

        # Permissions
        Write-PromptHeader -Title 'Grant permissions (admin consent)' -Step '5/5'
        $graphAccess = @($app.requiredResourceAccess | Where-Object { $_.resourceAppId -eq $graphAppId } | Select-Object -First 1)
        $declared = [System.Collections.Generic.List[object]]::new()
        if ($graphAccess.Count -gt 0 -and $graphAccess[0]) { foreach ($ra in @($graphAccess[0].resourceAccess)) { $declared.Add(@{ id = $ra.id; type = $ra.type }) } }
        foreach ($r in $resolvedRoles) {
            if (-not ($declared | Where-Object { $_.id -eq $r.Id })) { $declared.Add(@{ id = $r.Id; type = 'Role' }) }
        }
        $others = @($app.requiredResourceAccess | Where-Object { $_.resourceAppId -ne $graphAppId } | ForEach-Object { @{ resourceAppId = $_.resourceAppId; resourceAccess = @($_.resourceAccess | ForEach-Object { @{ id = $_.id; type = $_.type } }) } })
        $rra = @($others) + @(@{ resourceAppId = $graphAppId; resourceAccess = $declared.ToArray() })
        Invoke-MgGraphRequest -Method PATCH -Uri "$graphRoot/v1.0/applications/$($app.id)" -Body (@{ requiredResourceAccess = $rra } | ConvertTo-Json -Depth 8) -ContentType 'application/json' | Out-Null

        foreach ($r in $resolvedRoles) {
            if ($existingAssignments | Where-Object { $_.appRoleId -eq $r.Id -and $_.resourceId -eq $graphSp.id }) {
                Write-PromptOk "$($r.Value) - already granted"
                continue
            }
            Invoke-MgGraphRequest -Method POST -Uri "$graphRoot/v1.0/servicePrincipals/$($sp.id)/appRoleAssignments" -Body (@{ principalId = $sp.id; resourceId = $graphSp.id; appRoleId = $r.Id } | ConvertTo-Json) -ContentType 'application/json' | Out-Null
            Write-PromptOk "$($r.Value) - granted"
        }

        Write-PromptBanner -Title 'APP READY' -Color Green
        Write-PromptField -Label 'App name' -Value $Name -Color Green
        Write-PromptField -Label 'Application (client) ID' -Value $app.appId -Color Green
        Write-PromptField -Label 'Tenant ID' -Value $tenantId -Color Green
        Write-PromptField -Label 'Certificate thumbprint' -Value $cert.Thumbprint -Color Green
        Write-PromptField -Label 'Certificate file' -Value $CertificateFile -Color Green
        Write-PromptConsole ''
        Write-PromptConsole '    Run the report with:' -Color White
        Write-PromptPfxPasswordHint -Indent 6
        Write-PromptConsole "      .\ai-prompt-report.ps1 -TenantId $tenantId -ClientId $($app.appId) ``" -Color Cyan
        Write-PromptConsole "          -CertificatePath '$CertificateFile' -CertificatePasswordEnvironmentVariable AIPROMPT_PFX_PASSWORD" -Color Cyan
        Write-PromptConsole ''
        Write-PromptNote 'Permissions can take 1-5 minutes to take effect. If the first run says access is denied, wait and retry.'
        Write-PromptNote 'Users still need a Microsoft 365 Copilot licence to have prompts to report.'
    }
    finally {
        if ($connectedHere) { try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { Write-Debug "Disconnect failed: $($_.Exception.Message)" } }
    }
}

# Reads the auth mode and identity from a Connect-PromptReportGraph result.
function Get-PromptGraphSessionSnapshot {
    param($ConnectionResult)
    $context = $ConnectionResult.Context
    $authType = [string](Get-SafePropertyValue -InputObject $context -Name 'AuthType')
    $account = [string](Get-SafePropertyValue -InputObject $context -Name 'Account')
    $clientId = [string](Get-SafePropertyValue -InputObject $context -Name 'ClientId')
    $scopes = @(Get-SafePropertyValue -InputObject $context -Name 'Scopes' | Where-Object { $_ } | ForEach-Object { [string]$_ })
    $isAppOnly = ($authType -ieq 'AppOnly') -or ([string]::IsNullOrWhiteSpace($account) -and ($scopes -contains 'AiEnterpriseInteraction.Read.All'))
    $identity = if (-not [string]::IsNullOrWhiteSpace($account)) {
        $account
    }
    elseif (-not [string]::IsNullOrWhiteSpace($clientId)) {
        "AppId:$clientId"
    }
    else {
        'Active Graph Session'
    }
    return [pscustomobject]@{
        Context    = $context
        TenantId   = [string](Get-SafePropertyValue -InputObject $context -Name 'TenantId')
        AuthType   = $authType
        Account    = $account
        ClientId   = $clientId
        Scopes     = $scopes
        IsAppOnly  = [bool]$isAppOnly
        AuthMode   = $(if ($isAppOnly) { 'AppOnly' } else { 'Delegated' })
        Identity   = $identity
        Reused     = [bool]$ConnectionResult.ReusedSession
        OpenedNew  = [bool]$ConnectionResult.OpenedNewSession
    }
}

# Resolves an app-only client id to the service principal display name. Falls back to the app id.
function Get-PromptConnectedApplicationName {
    param(
        [Parameter(Mandatory)][string]$GraphRoot,
        [Parameter(Mandatory)][string]$AllowedHost,
        [string]$AppClientId
    )
    if ([string]::IsNullOrWhiteSpace($AppClientId)) { return '' }
    try {
        $safeId = $AppClientId.Replace("'", "''")
        $sp = Invoke-GraphRequestWithRetry -Uri "$GraphRoot/v1.0/servicePrincipals(appId='$safeId')?`$select=displayName" -AllowedHost $AllowedHost -MaxAttempts 2
        $name = [string](Get-SafePropertyValue -InputObject $sp -Name 'displayName')
        if (-not [string]::IsNullOrWhiteSpace($name)) { return $name }
    }
    catch {
        Write-Debug "Could not resolve app display name for '$AppClientId': $($_.Exception.Message)"
    }
    return $AppClientId
}

# Relative privilege of an app that is already allowed to read prompt text.
# Broad directory read roles weigh more than a narrow reporting role set. High-privilege roles are excluded earlier.
function Get-PromptPrivilegeWeight {
    param($Candidate)
    $weight = @($Candidate.GrantedRoles | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }).Count
    foreach ($role in @($Candidate.GrantedRoles)) {
        if ([string]$role -match '^(Directory|Organization)\.Read\.All$') { $weight += 5 }
    }
    if ($weight -lt 1) { $weight = 1 }
    return $weight
}

# Picks the app automatic discovery may use. Ready high-privilege apps are never returned as an unprompted choice.
function Select-PromptAutoUseCandidate {
    param([AllowEmptyCollection()][AllowNull()][object[]]$Full)

    $all = @($Full | Where-Object { $null -ne $_ })
    $high = @($all | Where-Object { $_.IsHighPriv })
    $certTicks = { if ($null -ne $_.BestHit -and $null -ne $_.BestHit.KeyEnd) { $_.BestHit.KeyEnd.Ticks } else { [int64]0 } }
    $safe = @(
        $all | Where-Object { -not $_.IsHighPriv } |
            Sort-Object `
                @{ Expression = { [int]$_.NameScore }; Descending = $true }, `
                @{ Expression = { Get-PromptPrivilegeWeight $_ } }, `
                @{ Expression = $certTicks; Descending = $true }, `
                @{ Expression = { [string]$_.Name } }
    )

    if ($safe.Count -gt 0) {
        $chosen = $safe[0]
        $until = if ($null -ne $chosen.BestHit -and $null -ne $chosen.BestHit.KeyEnd) { $chosen.BestHit.KeyEnd.ToString('yyyy-MM-dd') } else { 'unknown' }
        $whyParts = [System.Collections.Generic.List[string]]::new()
        $whyParts.Add('Every prompt role is granted and a matching certificate is on this computer.')
        $whyParts.Add(('Preferred as the least-privileged ready app (read-only name score {0}, privilege weight {1}, certificate until {2}).' -f $chosen.NameScore, (Get-PromptPrivilegeWeight $chosen), $until))
        if ($safe.Count -gt 1) {
            $whyParts.Add(('{0} other ready app(s) were not used.' -f ($safe.Count - 1)))
        }
        if ($high.Count -gt 0) {
            $names = (@($high | ForEach-Object { [string]$_.Name }) -join ', ')
            $whyParts.Add(('High-privilege app(s) were not auto-selected: {0}.' -f $names))
        }
        return [pscustomobject]@{
            Candidate       = $chosen
            Ranked          = $safe
            NeedsPrompt     = $false
            SkippedHighPriv = $high
            Why             = ($whyParts -join ' ')
        }
    }

    if ($high.Count -gt 0) {
        $rankedHigh = @(
            $high | Sort-Object `
                @{ Expression = { @($_.HighPrivRoles).Count } }, `
                @{ Expression = { [int]$_.NameScore }; Descending = $true }, `
                @{ Expression = $certTicks; Descending = $true }, `
                @{ Expression = { [string]$_.Name } }
        )
        $chosen = $rankedHigh[0]
        $roles = (@($chosen.HighPrivRoles) -join ', ')
        return [pscustomobject]@{
            Candidate       = $chosen
            Ranked          = @($chosen)
            NeedsPrompt     = $true
            SkippedHighPriv = $high
            Why             = ('Only ready app(s) are flagged high-privilege ({0}). A high-privilege app is not used unless you confirm it.' -f $roles)
        }
    }
    return $null
}

# True when a certificate can be loaded without asking (store, unprotected file, or AIPROMPT_PFX_PASSWORD already set).
# The environment value is never returned or written.
function Test-PromptCertificatePasswordReady {
    param($CertRecord)
    if ($null -eq $CertRecord) { return $false }
    $holder = $CertRecord.BestHolder
    if ($null -eq $holder) { return $false }
    if (-not $holder.NeedsPassword) { return $true }
    return -not [string]::IsNullOrEmpty([Environment]::GetEnvironmentVariable('AIPROMPT_PFX_PASSWORD'))
}

# Removes a certificate password from a message before it is printed. The environment value is not logged.
function ConvertTo-PromptRedactedText {
    param([AllowNull()][string]$Text)
    $safe = [string]$Text
    $envPw = [Environment]::GetEnvironmentVariable('AIPROMPT_PFX_PASSWORD')
    if (-not [string]::IsNullOrEmpty($envPw) -and $safe.Contains($envPw)) {
        $safe = $safe.Replace($envPw, '***')
    }
    return $safe
}

# Loads a ready app for automatic use, or returns no app when the only choices are high-privilege or locked certificates.
function Resolve-PromptAutoSelectedApp {
    param(
        $Assessment,
        [bool]$CanAsk = $true,
        [AllowNull()][System.Collections.Generic.List[string]]$WarningList
    )

    $pick = Select-PromptAutoUseCandidate -Full $Assessment.Full
    if ($null -eq $pick) { return $null }

    $chosen = $null
    $loaded = $null
    $why = [string]$pick.Why
    $attempt = @()

    if ($pick.NeedsPrompt) {
        Write-PromptConsole ''
        Write-PromptWarning -WarningList $WarningList -Message $why
        $useHigh = $false
        if ($CanAsk) {
            $roles = (@($pick.Candidate.HighPrivRoles) -join ', ')
            $useHigh = Read-PromptYesNo -Question ("The only ready app '{0}' is flagged high-privilege ({1}). Use it for this run anyway?" -f $pick.Candidate.Name, $roles) -DefaultYes $false
        }
        else {
            Write-PromptNote 'Not auto-selected: a high-privilege app is never used unless you confirm it, and this host cannot ask.'
        }
        if (-not $useHigh) {
            return [pscustomobject]@{ UseApp = $null; Why = $why }
        }
        $why = "Confirmed for this run even though it is flagged high-privilege ($(@($pick.Candidate.HighPrivRoles) -join ', ')). No read-only ready app was available."
        $attempt = @($pick.Candidate)
    }
    else {
        $attempt = @($pick.Ranked)
    }

    foreach ($cand in $attempt) {
        $certRec = $cand.BestHit.Cert
        if (-not (Test-PromptCertificatePasswordReady -CertRecord $certRec) -and -not $CanAsk) {
            Write-PromptNote ("Skipping '{0}': its certificate needs a password and this host cannot prompt. Set AIPROMPT_PFX_PASSWORD for this session. The password is not printed or logged." -f $cand.Name)
            continue
        }
        try {
            $loaded = Get-PromptCertificateForUse -CertRecord $certRec
            $chosen = $cand
            break
        }
        catch {
            $safeMsg = ConvertTo-PromptRedactedText -Text $_.Exception.Message
            Write-PromptWarning -WarningList $WarningList -Message ("Could not load the certificate for '{0}': {1}" -f $cand.Name, $safeMsg)
        }
    }

    if ($null -eq $chosen) {
        return [pscustomobject]@{ UseApp = $null; Why = $why }
    }

    $useApp = [pscustomobject]@{
        AppId       = [string]$chosen.AppId
        Name        = [string]$chosen.Name
        TenantId    = ''
        Certificate = $loaded.Certificate
        Thumbprint  = [string]$loaded.Thumbprint
        Source      = [string]$loaded.Path
    }

    Write-PromptConsole ''
    Write-PromptOk ("Auto-selected '{0}' for this run." -f $chosen.Name)
    Write-PromptField -Label 'Application (client) ID' -Value $chosen.AppId -Color Green
    Write-PromptField -Label 'Why' -Value $why -Color Green
    $loc = Get-PromptCertificateLocationText -CertRecord $chosen.BestHit.Cert
    Write-PromptField -Label 'Certificate' -Value ("{0}  ({1})" -f $loaded.Thumbprint, $loc)
    Write-PromptNote 'The report continues with this app. -CreateApp, -GrantMissingPermissions and -AddCertificateToApp were not used.'

    return [pscustomobject]@{ UseApp = $useApp; Why = $why }
}

# Decides whether this run should discover an app, reuse a session, or stop before any metadata-only report.
# Discovery sign-in is not started here. Tenant-changing modes are never selected.
function Get-PromptReportAccessPlan {
    param(
        [bool]$AppOnlyCredentials = $false,
        [bool]$HasClientId = $false,
        [bool]$HasExistingSession = $false,
        [string]$ExistingAuthType = '',
        [AllowEmptyCollection()][AllowNull()][string[]]$ExistingScopes,
        [string]$ExistingClientId = '',
        [string]$RequestedClientId = '',
        [bool]$OmitInteractionHistory = $false,
        [bool]$NoAutoDiscover = $false,
        [bool]$ExplicitDiscover = $false,
        [bool]$CanAsk = $false,
        [bool]$DeviceCode = $false
    )

    $scopes = @($ExistingScopes | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { [string]$_ })
    $isAppOnly = $HasExistingSession -and ($ExistingAuthType -ieq 'AppOnly')
    $isDelegated = $HasExistingSession -and -not $isAppOnly
    $rolesKnown = $isAppOnly -and ($scopes.Count -gt 0)
    $hasPromptRole = $scopes -contains 'AiEnterpriseInteraction.Read.All'
    $reusableAppOnly = $isAppOnly -and ((-not $rolesKnown) -or $hasPromptRole)
    $clientMatches = [string]::IsNullOrWhiteSpace($RequestedClientId) -or
        $ExistingClientId.Equals($RequestedClientId, [System.StringComparison]::OrdinalIgnoreCase)
    $readScopes = @('Application.Read.All', 'Application.ReadWrite.All', 'Directory.Read.All', 'Directory.ReadWrite.All')
    $canReadApps = $HasExistingSession -and (@($scopes | Where-Object { $_ -in $readScopes }).Count -gt 0)
    $insufficientAppOnly = $isAppOnly -and $rolesKnown -and -not $hasPromptRole

    $plan = {
        param([string]$Action, [bool]$DisconnectFirst, [string]$Reason)
        [pscustomobject]@{
            Action          = $Action
            DisconnectFirst = $DisconnectFirst
            Reason          = $Reason
        }
    }

    if ($OmitInteractionHistory -and -not $ExplicitDiscover) {
        return (& $plan 'SkipDiscovery' $false 'Interaction history was skipped, so discovery is not run.')
    }
    if ($ExplicitDiscover -and -not $AppOnlyCredentials) {
        return (& $plan 'ExplicitDiscover' $false 'Explicit -DiscoverApp runs the scan and stops unless an app is accepted.')
    }
    if ($AppOnlyCredentials) {
        return (& $plan 'UseSupplied' $false 'A certificate or client secret was supplied.')
    }
    if ($NoAutoDiscover) {
        return (& $plan 'LegacyOffer' $false '-NoAutoDiscover restores the previous discovery question.')
    }
    if ($reusableAppOnly -and (-not $HasClientId -or $clientMatches)) {
        return (& $plan 'ReuseSession' $false 'The existing app-only session can read prompt text.')
    }
    if ($HasClientId -and -not $isDelegated -and -not $insufficientAppOnly) {
        $disconnect = $HasExistingSession -and -not $clientMatches
        if ((-not $HasExistingSession -or $disconnect) -and -not $CanAsk -and -not $DeviceCode) {
            return (& $plan 'StopNeedSignIn' $false 'Stopped: -ClientId was supplied without a certificate or secret, so sign-in would be delegated and cannot read prompt text. This host is not interactive, so no metadata-only report was written. Pass a certificate, pass -UseDeviceCode, or run again in an interactive session. Pass -SkipInteractionHistory for a Purview metadata report.')
        }
        return (& $plan 'ConnectDelegated' $disconnect '-ClientId was supplied without a certificate or secret.')
    }

    if (-not $canReadApps -and -not $CanAsk -and -not $DeviceCode) {
        if ($insufficientAppOnly) {
            $reason = 'Stopped: the connected app cannot read prompt text (AiEnterpriseInteraction.Read.All is not granted) and cannot list app registrations. Discovery needs an interactive sign-in, and this host is not interactive, so no metadata-only report was written. Run again where you can sign in, pass -UseDeviceCode, or pass -SkipInteractionHistory for a Purview metadata report.'
        }
        else {
            $reason = 'Stopped: prompt text needs an app-only session with AiEnterpriseInteraction.Read.All. Finding that app needs an interactive sign-in (Application.Read.All), and this host is not interactive, so no metadata-only report was written. Run again in an interactive session, pass -UseDeviceCode, or pass -SkipInteractionHistory for a Purview metadata report.'
        }
        return (& $plan 'StopNeedSignIn' $false $reason)
    }

    $disconnectFirst = $HasExistingSession -and -not $canReadApps
    return (& $plan 'AutoDiscover' $disconnectFirst 'No usable app-only session for prompt text; discovery will run.')
}

# Copies a discovery result into the variables used for the app-only Graph connection.
function Get-PromptUseAppConnection {
    param($UseApp)
    $certificate = $null
    $thumbprint = ''
    if ($null -ne $UseApp.Certificate) { $certificate = $UseApp.Certificate }
    else { $thumbprint = [string]$UseApp.Thumbprint }
    return [pscustomobject]@{
        ClientId    = [string]$UseApp.AppId
        TenantId    = [string]$UseApp.TenantId
        Thumbprint  = $thumbprint
        Certificate = $certificate
    }
}

# Stops a delegated run unless the operator confirms a metadata-only report. Default answer is No.
function Assert-PromptDelegatedReportAllowed {
    param([bool]$CanAsk)
    if (-not $CanAsk) {
        throw 'Stopped: a delegated session cannot collect prompt text, and this host is not interactive, so no metadata-only report was written. Interaction history was skipped because no app is connected. Run Disconnect-MgGraph, then .\ai-prompt-report.ps1 -DiscoverApp. Pass -SkipInteractionHistory only when you want Purview metadata and no prompt text.'
    }
    $continue = Read-PromptYesNo -Question 'Continue without prompt text?' -DefaultYes $false
    if (-not $continue) {
        throw 'Stopped: continuing without prompt text was declined. No report was written. Run -DiscoverApp to find an app and certificate, or pass -SkipInteractionHistory for a Purview metadata report.'
    }
}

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
        [switch]$WithPurviewAudit,
        [switch]$OmitInteractionHistory,
        [switch]$AllUsers,
        [int]$ParallelCount = 8,
        [int]$WindowChunkDays = 0,
        [int]$UserCap = 500,
        [int]$PollSeconds = 5,
        [int]$TimeoutSeconds = 1800,
        [switch]$SkipLaunch,
        [switch]$OmitPromptExport,
        [switch]$DoDiscoverApp,
        [switch]$NoAutoDiscover,
        [string[]]$CertSearchPath,
        [switch]$DeviceCode,
        [switch]$EmitResult
    )

    if ($DebugPreference -eq 'Inquire' -and -not $PSBoundParameters.ContainsKey('Confirm')) {
        $DebugPreference = 'Continue'
    }

    if ($OmitPurviewAudit -and $WithPurviewAudit) {
        throw 'Cannot specify both -SkipPurviewAudit and -IncludePurviewAudit.'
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

        $csvFile = $null
        $txtFile = $null
        $outputTargets = [System.Collections.Generic.List[string]]::new()
        $outputTargets.Add($htmlFile)
        $outputTargets.Add($jsonFile)
        if (-not $OmitPromptExport) {
            $reportBase = [System.IO.Path]::Combine(
                [System.IO.Path]::GetDirectoryName($jsonFile),
                [System.IO.Path]::GetFileNameWithoutExtension($jsonFile)
            )
            $csvFile = "$reportBase-prompts.csv"
            $txtFile = "$reportBase-prompts.txt"
            $outputTargets.Add($csvFile)
            $outputTargets.Add($txtFile)
        }

        foreach ($targetPath in $outputTargets) {
            $parentDir = Split-Path -Parent $targetPath
            if (-not [string]::IsNullOrWhiteSpace($parentDir) -and -not (Test-Path -LiteralPath $parentDir -PathType Container)) {
                throw "Parent directory '$parentDir' for output file '$targetPath' does not exist."
            }
            if (Test-Path -LiteralPath $targetPath) {
                throw "Refusing to overwrite existing output file '$targetPath'."
            }
        }

        $exportList = if ($OmitPromptExport) { "'$htmlFile' & '$jsonFile'" } else { "'$htmlFile', '$jsonFile', '$csvFile' & '$txtFile'" }
        $actionTarget = "Microsoft 365 Purview AI prompts ($($startUtc.ToString('yyyy-MM-dd HH:mm'))Z to $($endUtc.ToString('yyyy-MM-dd HH:mm'))Z, $GraphEnvironment) -> $exportList"
        if (-not $PSCmdlet.ShouldProcess($actionTarget, 'Query Microsoft Purview / Graph AI prompt data and export reports')) {
            Write-Debug 'Execution skipped because ShouldProcess returned false.'
            return
        }

        $cleanTargetUsers = @(
            $TargetUsers |
                Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } |
                ForEach-Object { ([string]$_).Trim() } |
                Select-Object -Unique
        )

        Write-PromptBanner -Title 'MICROSOFT 365 COPILOT / AI PROMPT REPORT' -Subtitle 'Read-only. Prompts come from the Microsoft Graph AI Interaction History.'
        Write-PromptHeader -Title 'Settings'
        Write-PromptField -Label 'Graph environment' -Value $GraphEnvironment
        Write-PromptField -Label 'Window starts' -Value (Format-PromptWindowTime -Utc $startUtc)
        Write-PromptField -Label 'Window ends' -Value (Format-PromptWindowTime -Utc $endUtc)
        Write-PromptField -Label 'Users' -Value $(if ($cleanTargetUsers.Count -gt 0) { $cleanTargetUsers -join ', ' } else { 'All Copilot-licensed users' })
        Write-PromptField -Label 'Include AI responses' -Value $(if ($WithResponses) { 'Yes' } else { 'No' })
        Write-PromptField -Label 'Parallel requests' -Value $ParallelCount
        Write-PromptField -Label 'HTML report' -Value $htmlFile
        Write-PromptField -Label 'JSON file' -Value $jsonFile
        if ($OmitPromptExport) {
            Write-PromptField -Label 'Prompt CSV / text' -Value 'Skipped (-NoPromptExport)'
        }
        else {
            Write-PromptField -Label 'Prompts CSV' -Value $csvFile
            Write-PromptField -Label 'Prompts text' -Value $txtFile
        }

        # Decide how this run will obtain prompt text. Automatic discovery does not ask first.
        $certObject = $null
        $appSupplied = [bool]($CertThumbprint -or $CertPath -or $SecretEnvVar)
        $discoveryDone = $false
        $discoveryOffered = $false
        $noConfirm = ($ConfirmPreference -eq 'None')
        $canAsk = Test-PromptCanAsk -NoConfirm $noConfirm
        $metadataOnlyAccepted = [bool]$OmitInteractionHistory
        $noticeShown = $false
        $resolvedSearchPath = @(Resolve-PromptCertificateSearchPath -Path $CertSearchPath)
        $appSelection = 'Delegated'
        $autoSelectionWhy = ''
        $disconnectBeforeConnect = $false
        $offerCtx = if (Get-Command Get-MgContext -ErrorAction SilentlyContinue) { Get-MgContext } else { $null }
        $offerAuth = [string](Get-SafePropertyValue -InputObject $offerCtx -Name 'AuthType')
        $offerScopes = @(Get-SafePropertyValue -InputObject $offerCtx -Name 'Scopes' | Where-Object { $_ } | ForEach-Object { [string]$_ })
        $offerTenant = [string](Get-SafePropertyValue -InputObject $offerCtx -Name 'TenantId')
        $offerClientId = [string](Get-SafePropertyValue -InputObject $offerCtx -Name 'ClientId')
        $offerIsAppOnly = ($offerAuth -ieq 'AppOnly')
        $delegatedSessionConnected = ($null -ne $offerCtx) -and -not $offerIsAppOnly -and -not [string]::IsNullOrWhiteSpace($offerTenant)
        $hasExistingSession = ($null -ne $offerCtx) -and -not [string]::IsNullOrWhiteSpace($offerTenant)
        $noAppLabel = 'No app - signed-in user (delegated)'
        $delegatedMsg = 'Connected with Delegated permissions: Microsoft Graph getAllEnterpriseInteractions only supports Application permission AiEnterpriseInteraction.Read.All (and a Microsoft 365 Copilot license on queried users). No app is used for this session. Purview AI audit records are metadata only; use -ClientId, -TenantId, and -CertificateThumbprint / -CertificatePath to include verbatim prompt text.'

        $plan = Get-PromptReportAccessPlan `
            -AppOnlyCredentials $appSupplied `
            -HasClientId (-not [string]::IsNullOrWhiteSpace($AppClientId)) `
            -HasExistingSession $hasExistingSession `
            -ExistingAuthType $offerAuth `
            -ExistingScopes $offerScopes `
            -ExistingClientId $offerClientId `
            -RequestedClientId $AppClientId `
            -OmitInteractionHistory ([bool]$OmitInteractionHistory) `
            -NoAutoDiscover ([bool]$NoAutoDiscover) `
            -ExplicitDiscover ([bool]$DoDiscoverApp) `
            -CanAsk $canAsk `
            -DeviceCode ([bool]$DeviceCode)

        switch ($plan.Action) {
            'StopNeedSignIn' { throw $plan.Reason }
            'ReuseSession' { $appSelection = 'ReusedSession' }
            'UseSupplied' { $appSelection = 'Supplied' }
            'ConnectDelegated' {
                if ($plan.DisconnectFirst) {
                    try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { Write-Debug "Disconnect before delegated sign-in failed: $($_.Exception.Message)" }
                    $offerCtx = $null
                    $delegatedSessionConnected = $false
                    $offerIsAppOnly = $false
                    $hasExistingSession = $false
                }
            }
            'ExplicitDiscover' {
                $disc = Invoke-PromptAppDiscovery `
                    -GraphRoot $graphRoot `
                    -AllowedHost $graphHost `
                    -GraphEnvironment $GraphEnvironment `
                    -TargetTenantId $TargetTenantId `
                    -WithAudit:$WithPurviewAudit `
                    -SearchPath $resolvedSearchPath `
                    -DeviceCode:$DeviceCode `
                    -OfferUse `
                    -NoConfirm:$noConfirm `
                    -WarningList $reportWarnings
                $discoveryDone = $true
                if ($null -ne $disc.UseApp) {
                    $pickedConn = Get-PromptUseAppConnection -UseApp $disc.UseApp
                    $AppClientId = $pickedConn.ClientId
                    $TargetTenantId = $pickedConn.TenantId
                    $CertThumbprint = $pickedConn.Thumbprint
                    $CertPath = ''
                    $SecretEnvVar = ''
                    $certObject = $pickedConn.Certificate
                    $appSupplied = $true
                    $appSelection = 'AutoDiscovered'
                    $autoSelectionWhy = [string]$disc.SelectionWhy
                    $disconnectBeforeConnect = $true
                }
                else {
                    Write-PromptConsole ''
                    Write-PromptNote 'Stopping after discovery (no app was selected for this run). Nothing was changed and no report was written.'
                    if ($EmitResult) { return $disc }
                    return
                }
            }
            'LegacyOffer' {
                if (-not $appSupplied -and [string]::IsNullOrWhiteSpace($AppClientId) -and -not $OmitInteractionHistory -and -not $offerIsAppOnly -and -not $delegatedSessionConnected) {
                    if ($canAsk) {
                        Write-PromptConsole ''
                        Write-PromptNote 'No app or certificate was supplied. Reading prompt text needs an Entra app with a certificate.'
                        $discoveryOffered = $true
                        if (Read-PromptYesNo -Question 'Look for an existing app and certificate you can use? (read-only)') {
                            $disc = Invoke-PromptAppDiscovery `
                                -GraphRoot $graphRoot `
                                -AllowedHost $graphHost `
                                -GraphEnvironment $GraphEnvironment `
                                -TargetTenantId $TargetTenantId `
                                -WithAudit:$WithPurviewAudit `
                                -SearchPath $resolvedSearchPath `
                                -DeviceCode:$DeviceCode `
                                -OfferUse `
                                -NoConfirm:$noConfirm `
                                -WarningList $reportWarnings
                            $discoveryDone = $true
                            if ($null -ne $disc.UseApp) {
                                $pickedConn = Get-PromptUseAppConnection -UseApp $disc.UseApp
                                $AppClientId = $pickedConn.ClientId
                                $TargetTenantId = $pickedConn.TenantId
                                $CertThumbprint = $pickedConn.Thumbprint
                                $CertPath = ''
                                $SecretEnvVar = ''
                                $certObject = $pickedConn.Certificate
                                $appSupplied = $true
                                $appSelection = 'AutoDiscovered'
                                $autoSelectionWhy = [string]$disc.SelectionWhy
                                $disconnectBeforeConnect = $true
                            }
                        }
                    }
                }
            }
            'AutoDiscover' {
                if ($plan.DisconnectFirst) {
                    try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { Write-Debug "Disconnect before discovery failed: $($_.Exception.Message)" }
                    $offerCtx = $null
                    $delegatedSessionConnected = $false
                    $offerIsAppOnly = $false
                    $hasExistingSession = $false
                }
                $disc = Invoke-PromptAppDiscovery `
                    -GraphRoot $graphRoot `
                    -AllowedHost $graphHost `
                    -GraphEnvironment $GraphEnvironment `
                    -TargetTenantId $TargetTenantId `
                    -WithAudit:$WithPurviewAudit `
                    -SearchPath $resolvedSearchPath `
                    -DeviceCode:$DeviceCode `
                    -AutoSelect `
                    -CanAsk:$canAsk `
                    -WarningList $reportWarnings
                $discoveryDone = $true
                $autoSelectionWhy = [string]$disc.SelectionWhy
                if ($null -ne $disc.UseApp) {
                    $pickedConn = Get-PromptUseAppConnection -UseApp $disc.UseApp
                    $AppClientId = $pickedConn.ClientId
                    $TargetTenantId = $pickedConn.TenantId
                    $CertThumbprint = $pickedConn.Thumbprint
                    $CertPath = ''
                    $SecretEnvVar = ''
                    $certObject = $pickedConn.Certificate
                    $appSupplied = $true
                    $appSelection = 'AutoDiscovered'
                    $disconnectBeforeConnect = $true
                }
            }
        }

        if ($plan.Action -eq 'LegacyOffer' -and -not $appSupplied -and [string]::IsNullOrWhiteSpace($AppClientId) -and -not $offerIsAppOnly -and -not $delegatedSessionConnected -and -not $OmitInteractionHistory -and -not $metadataOnlyAccepted) {
            Write-PromptAppPermissionNotice -Reason 'NoApp' -TenantId $TargetTenantId -ClientId $AppClientId -WarningList $reportWarnings
            $noticeShown = $true
            Assert-PromptDelegatedReportAllowed -CanAsk $canAsk
            $metadataOnlyAccepted = $true
            $appSelection = 'Delegated'
        }
        if ($plan.Action -eq 'AutoDiscover' -and -not $appSupplied -and -not $OmitInteractionHistory -and -not $metadataOnlyAccepted) {
            $noticeReason = if ($delegatedSessionConnected) { 'Delegated' } else { 'NoApp' }
            Write-PromptAppPermissionNotice -Reason $noticeReason -TenantId $TargetTenantId -ClientId $AppClientId -WarningList $reportWarnings -DiscoveryAlreadyRan
            $noticeShown = $true
            Assert-PromptDelegatedReportAllowed -CanAsk $canAsk
            $metadataOnlyAccepted = $true
            $appSelection = 'Delegated'
        }

        if ($disconnectBeforeConnect) {
            try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { Write-Debug "Disconnect before app-only connect failed: $($_.Exception.Message)" }
            $offerCtx = $null
        }

        $needsFreshSignIn = $appSupplied -or ($null -eq $offerCtx) -or [string]::IsNullOrWhiteSpace([string](Get-SafePropertyValue -InputObject $offerCtx -Name 'TenantId'))
        if ($needsFreshSignIn) { Write-PromptNote 'Connecting to Microsoft Graph...' }
        $connResult = Connect-PromptReportGraph `
            -TargetTenantId $TargetTenantId `
            -AppClientId $AppClientId `
            -CertThumbprint $CertThumbprint `
            -CertPath $CertPath `
            -CertPasswordEnvVar $CertPasswordEnvVar `
            -SecretEnvVar $SecretEnvVar `
            -GraphEnvironment $GraphEnvironment `
            -CertObject $certObject `
            -OmitPurviewAudit:$OmitPurviewAudit `
            -DeviceCode:$DeviceCode
        $graphConnectedByScript = [bool]$connResult.OpenedNewSession
        $snap = Get-PromptGraphSessionSnapshot -ConnectionResult $connResult

        if ($plan.Action -eq 'LegacyOffer' -and -not $snap.IsAppOnly -and -not $OmitInteractionHistory -and -not $metadataOnlyAccepted) {
            if ($canAsk -and -not $discoveryDone -and -not $discoveryOffered) {
                Write-PromptConsole ''
                $doDisc = Read-PromptYesNo -Question 'A signed-in (delegated) session is connected. Disconnect it and look for an existing app and certificate? (read-only)'
                $discoveryOffered = $true
                if ($doDisc) {
                    try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { Write-Debug "Disconnect before discovery failed: $($_.Exception.Message)" }
                    $graphConnectedByScript = $false
                    $disc = Invoke-PromptAppDiscovery `
                        -GraphRoot $graphRoot `
                        -AllowedHost $graphHost `
                        -GraphEnvironment $GraphEnvironment `
                        -TargetTenantId $TargetTenantId `
                        -WithAudit:$WithPurviewAudit `
                        -SearchPath $resolvedSearchPath `
                        -DeviceCode:$DeviceCode `
                        -OfferUse `
                        -NoConfirm:$noConfirm `
                        -WarningList $reportWarnings
                    $discoveryDone = $true
                    if ($null -ne $disc.UseApp) {
                        $pickedConn = Get-PromptUseAppConnection -UseApp $disc.UseApp
                        $AppClientId = $pickedConn.ClientId
                        $TargetTenantId = $pickedConn.TenantId
                        $CertThumbprint = $pickedConn.Thumbprint
                        $CertPath = ''
                        $SecretEnvVar = ''
                        $certObject = $pickedConn.Certificate
                        $appSupplied = $true
                        $appSelection = 'AutoDiscovered'
                        $autoSelectionWhy = [string]$disc.SelectionWhy
                        $connResult = Connect-PromptReportGraph `
                            -TargetTenantId $TargetTenantId `
                            -AppClientId $AppClientId `
                            -CertThumbprint $CertThumbprint `
                            -CertPath $CertPath `
                            -CertPasswordEnvVar $CertPasswordEnvVar `
                            -SecretEnvVar $SecretEnvVar `
                            -GraphEnvironment $GraphEnvironment `
                            -CertObject $certObject `
                            -OmitPurviewAudit:$OmitPurviewAudit `
                            -DeviceCode:$DeviceCode
                        $graphConnectedByScript = [bool]$connResult.OpenedNewSession
                        $snap = Get-PromptGraphSessionSnapshot -ConnectionResult $connResult
                    }
                }
            }
        }

        $activeTenantId = $snap.TenantId
        $activeClientId = $snap.ClientId
        $activeScopes = @($snap.Scopes)
        $isAppOnly = $snap.IsAppOnly
        $authModeLabel = $snap.AuthMode
        $identityLabel = $snap.Identity
        $rolesKnown = $isAppOnly -and ($activeScopes.Count -gt 0)
        $hasAppInteractionScope = if ($isAppOnly) { (-not $rolesKnown) -or ($activeScopes -contains 'AiEnterpriseInteraction.Read.All') } else { $activeScopes -contains 'AiEnterpriseInteraction.Read.All' }
        $useAudit = (-not $OmitPurviewAudit) -and ($WithPurviewAudit -or $OmitInteractionHistory -or -not $hasAppInteractionScope -or
            (-not [string]::IsNullOrWhiteSpace($ExistingAuditQueryId)) -or (-not [string]::IsNullOrWhiteSpace($AuditKeyword)) -or $AlwaysCreateAuditQuery)
        $willRetrievePrompts = (-not $OmitInteractionHistory) -and $hasAppInteractionScope
        $stepTotal = 3
        if ($willRetrievePrompts) { $stepTotal++ }
        if ($useAudit) { $stepTotal++ }
        $stepNumber = 1
        if ($isAppOnly) {
            $appDisplayLabel = Get-PromptConnectedApplicationName -GraphRoot $graphRoot -AllowedHost $graphHost -AppClientId $activeClientId
            if ([string]::IsNullOrWhiteSpace($appDisplayLabel)) { $appDisplayLabel = $(if ($activeClientId) { $activeClientId } else { 'App-only session' }) }
        }
        else {
            $appDisplayLabel = $noAppLabel
        }
        $canCollectPromptText = $willRetrievePrompts
        if ($appSelection -notin @('AutoDiscovered', 'Supplied')) {
            if ($isAppOnly) { $appSelection = 'ReusedSession' } else { $appSelection = 'Delegated' }
        }

        Write-PromptHeader -Title 'Connect to Microsoft Graph and check permissions' -Step ('{0}/{1}' -f $stepNumber, $stepTotal)
        Write-PromptOk $(if ($snap.Reused) { 'Using the existing Microsoft Graph session' } else { 'Connected to Microsoft Graph' })
        Write-PromptField -Label 'Tenant ID' -Value $activeTenantId
        Write-PromptField -Label 'Signed in as' -Value "$identityLabel ($(if ($isAppOnly) { 'app-only' } else { 'delegated user' }))"
        Write-PromptField -Label 'Authentication' -Value $authModeLabel
        Write-PromptField -Label 'App' -Value $appDisplayLabel -Color $(if ($isAppOnly) { [System.ConsoleColor]::Green } else { [System.ConsoleColor]::Yellow })
        Write-PromptField -Label 'App selection' -Value $appSelection
        if (-not [string]::IsNullOrWhiteSpace($autoSelectionWhy)) {
            Write-PromptField -Label 'Why this app' -Value $autoSelectionWhy
        }
        Write-PromptField -Label 'Prompt text' -Value $(if ($canCollectPromptText) { 'Yes' } else { 'No' }) -Color $(if ($canCollectPromptText) { [System.ConsoleColor]::Green } else { [System.ConsoleColor]::Yellow })
        if ($OmitInteractionHistory) {
            Write-PromptField -Label 'Interaction history' -Value 'Skipped (-SkipInteractionHistory)'
        }
        elseif (-not $hasAppInteractionScope) {
            Write-PromptField -Label 'Interaction history' -Value 'Skipped - needs app-only AiEnterpriseInteraction.Read.All' -Color Yellow
            if (-not $isAppOnly) { Write-PromptNote $delegatedMsg }
        }
        if (-not $isAppOnly -and -not $OmitInteractionHistory -and -not $metadataOnlyAccepted) {
            if (-not $noticeShown) {
                Write-PromptAppPermissionNotice -Reason 'Delegated' -TenantId $activeTenantId -ClientId $activeClientId -WarningList $reportWarnings
                $noticeShown = $true
            }
            Assert-PromptDelegatedReportAllowed -CanAsk $canAsk
            $metadataOnlyAccepted = $true
            $appSelection = 'Delegated'
        }

        if ($DoDiscoverApp -and -not $discoveryDone) {
            $null = Invoke-PromptAppDiscovery `
                -GraphRoot $graphRoot `
                -AllowedHost $graphHost `
                -GraphEnvironment $GraphEnvironment `
                -TargetTenantId $TargetTenantId `
                -WithAudit:$WithPurviewAudit `
                -SearchPath $resolvedSearchPath `
                -DeviceCode:$DeviceCode `
                -CurrentAppId $activeClientId `
                -NoConfirm:$noConfirm `
                -WarningList $reportWarnings
            $discoveryDone = $true
        }

        if (-not $OmitInteractionHistory) {
            if ($hasAppInteractionScope) {
                if ($rolesKnown) { Write-PromptOk 'Permission check: AiEnterpriseInteraction.Read.All is granted' }
                if ($rolesKnown -and $cleanTargetUsers.Count -eq 0) {
                    if (-not ($activeScopes | Where-Object { $_ -in @('User.Read.All', 'Directory.Read.All', 'User.ReadWrite.All', 'Directory.ReadWrite.All') })) {
                        Write-PromptWarning -WarningList $reportWarnings -Message 'The app cannot list users (needs User.Read.All). Pass -UserPrincipalName, or grant User.Read.All.'
                    }
                    if (-not ($activeScopes | Where-Object { $_ -in @('LicenseAssignment.Read.All', 'Organization.Read.All', 'Directory.Read.All') })) {
                        Write-PromptNote 'Tip: grant LicenseAssignment.Read.All so only Copilot-licensed users are queried (otherwise all enabled members are tried).'
                    }
                }
            }
            elseif (-not $noticeShown) {
                Write-PromptAppPermissionNotice -Reason $(if ($isAppOnly) { 'MissingRole' } else { 'Delegated' }) -TenantId $activeTenantId -ClientId $activeClientId -WarningList $reportWarnings
                $noticeShown = $true
            }
        }
        if ($rolesKnown -and $WithPurviewAudit -and ($activeScopes -notcontains 'AuditLogsQuery.Read.All')) {
            Write-PromptWarning -WarningList $reportWarnings -Message 'The app lacks AuditLogsQuery.Read.All, so -IncludePurviewAudit will fail. Grant it, or omit -IncludePurviewAudit.'
        }

        $purviewAuditStatus = 'Skipped'
        $purviewQueryId = ''
        $purviewLimitExceeded = $false
        $purviewItems = @()
        $purviewSucceeded = $false
        $auditSubmitted = $null
        $labelLookup = @{}
        $interactionEntries = [System.Collections.Generic.List[object]]::new()
        $userDirectoryMap = @{}
        $promptContentAccess = 'Skipped'
        $interactionSucceededForAny = $false
        $queriedUserCount = 0
        $retrievalMethod = 'GraphInteractionHistory'
        $phaseWatch = $null

        $stepNumber++
        if (-not $willRetrievePrompts -and -not $OmitInteractionHistory) {
            $purviewTitle = 'Purview audit search (fallback: metadata only, no prompt text)'
        }
        elseif ($OmitInteractionHistory) {
            $purviewTitle = 'Purview audit search'
        }
        else {
            $purviewTitle = 'Purview audit search (optional extra metadata)'
        }
        Write-PromptHeader -Title $purviewTitle -Step ('{0}/{1}' -f $stepNumber, $stepTotal)
        if (-not $useAudit) {
            Write-PromptField -Label 'Purview audit' -Value $(if ($OmitPurviewAudit) { 'Skipped (-SkipPurviewAudit)' } else { 'Off - not needed to read prompts (default)' })
            if (-not $OmitPurviewAudit) { Write-PromptNote 'Add -IncludePurviewAudit for accessed files, sensitivity labels, risk flags and non-Copilot AI apps.' }
        }
        else {
            try {
                $phaseWatch = [System.Diagnostics.Stopwatch]::StartNew()
                $auditSubmitted = Invoke-PurviewAiAuditQuery `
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
                    -WarningList $reportWarnings `
                    -SubmitOnly
                $purviewQueryId = $auditSubmitted.QueryId
                if ($willRetrievePrompts) {
                    $retrievalMethod = 'GraphInteractionHistory+PurviewAudit'
                    Write-PromptField -Label 'Purview audit query' -Value "Submitted ($purviewQueryId) - running in the background" -Color Green
                }
                else {
                    $retrievalMethod = if ($OmitInteractionHistory) { 'PurviewAudit' } else { 'PurviewAudit (fallback)' }
                    Write-PromptField -Label 'Purview audit query' -Value "Submitted ($purviewQueryId) - this is the report source" -Color Yellow
                }
            }
            catch {
                $purviewAuditStatus = "Failed ($($_.Exception.Message))"
                if (-not $OmitInteractionHistory -and -not $hasAppInteractionScope) {
                    throw "There is no usable data source. Prompt text needs the AiEnterpriseInteraction.Read.All application permission (see the notice above), and the Purview audit fallback was refused too ($($_.Exception.Message)) - the app probably also lacks AuditLogsQuery.Read.All."
                }
                if ($OmitInteractionHistory) { throw }
                Write-PromptWarning -Indent 4 -WarningList $reportWarnings -Message "Purview AI audit query could not be submitted: $($_.Exception.Message). Continuing with Graph AI Interaction History only."
            }
        }
        if ($useAudit -and $null -eq $auditSubmitted) { $stepTotal-- }

        if ($OmitInteractionHistory) {
            $promptContentAccess = 'Skipped (-SkipInteractionHistory)'
        }
        elseif (-not $hasAppInteractionScope) {
            $promptContentAccess = 'PurviewMetadataOnly (Delegated session; AiEnterpriseInteraction.Read.All requires App-Only auth)'
        }
        else {
            $stepNumber++
            Write-PromptHeader -Title 'Retrieve prompts (Graph AI Interaction History)' -Step ('{0}/{1}' -f $stepNumber, $stepTotal)
            # Target users: explicit -UserPrincipalName, otherwise every Copilot-licensed user (no wait for Purview).
            $candidateUsers = [System.Collections.Generic.List[object]]::new()
            if ($cleanTargetUsers.Count -gt 0) {
                foreach ($rec in @(Resolve-ExplicitUser -GraphRoot $graphRoot -AllowedHost $graphHost -Identities $cleanTargetUsers -Throttle $ParallelCount)) {
                    $candidateUsers.Add($rec)
                    $dirRec = [pscustomobject]@{ Id = $rec.UserId; UserPrincipalName = $rec.UserPrincipalName; DisplayName = $rec.DisplayName }
                    if ($rec.UserId) { $userDirectoryMap[$rec.UserId.ToLowerInvariant()] = $dirRec }
                    if ($rec.UserPrincipalName) { $userDirectoryMap[$rec.UserPrincipalName.ToLowerInvariant()] = $dirRec }
                }
            }
            else {
                Write-PromptNote 'Finding Copilot-licensed users...'
                try {
                    $licensed = Get-CopilotLicensedUser -GraphRoot $graphRoot -AllowedHost $graphHost -AllEnabledUsers:$AllUsers -Cap $UserCap -WarningList $reportWarnings
                    foreach ($lu in $licensed.Users) { $candidateUsers.Add($lu) }
                    foreach ($k in $licensed.DirectoryMap.Keys) { $userDirectoryMap[$k] = $licensed.DirectoryMap[$k] }
                    $skuText = if ($licensed.SkuNames.Count -gt 0) { " (SKU: $($licensed.SkuNames -join ', '))" } else { '' }
                    Write-PromptField -Label 'User selection' -Value "$($licensed.Mode)$skuText"
                }
                catch {
                    Write-PromptWarning -Indent 4 -WarningList $reportWarnings -Message "Could not enumerate users from /v1.0/users: $($_.Exception.Message). Supply -UserPrincipalName, grant User.Read.All / Directory.Read.All, or add -IncludePurviewAudit to discover users from audit."
                }
            }

            $queriedUserCount = $candidateUsers.Count
            $fetchWatch = [System.Diagnostics.Stopwatch]::StartNew()
            $unlicensedAll = [System.Collections.Generic.List[string]]::new()
            $accessDenied = $null
            if ($candidateUsers.Count -gt 0) {
                Write-PromptField -Label 'Users to query' -Value "$($candidateUsers.Count) (up to $ParallelCount requests at once)"
                $fetch = Get-AiInteractionEntry -GraphRoot $graphRoot -AllowedHost $graphHost -Users $candidateUsers.ToArray() `
                    -StartUtc $startUtc -EndUtc $endUtc -Throttle $ParallelCount -ChunkDays $WindowChunkDays -WarningList $reportWarnings
                foreach ($e in $fetch.Entries) { $interactionEntries.Add($e) }
                if ($fetch.Succeeded) { $interactionSucceededForAny = $true }
                foreach ($ul in $fetch.Unlicensed) { $unlicensedAll.Add($ul) }
                $accessDenied = $fetch.DeniedCode
                if ($null -eq $fetch.DeniedCode) {
                    Write-PromptField -Label 'Requests' -Value "$($fetch.Units) ($(if ($fetch.Parallel) { 'parallel' } else { 'one at a time' }), $($fetch.ChunkDays)-day slices)"
                }
            }

            if ($null -ne $accessDenied -and -not $interactionSucceededForAny) {
                if (-not $noticeShown) {
                    Write-PromptAppPermissionNotice -Reason 'Forbidden' -TenantId $activeTenantId -ClientId $activeClientId -WarningList $reportWarnings
                    $noticeShown = $true
                }
                $promptContentAccess = "PurviewMetadataOnly (HTTP $accessDenied from Interaction History)"
                if (-not $useAudit -and -not $OmitPurviewAudit) {
                    # No prompt text available: fall back to audit metadata so the report is not empty.
                    $useAudit = $true
                    $retrievalMethod = 'PurviewAudit (fallback)'
                    $stepTotal++
                    if ($null -eq $phaseWatch) { $phaseWatch = [System.Diagnostics.Stopwatch]::StartNew() }
                    try {
                        $auditSubmitted = Invoke-PurviewAiAuditQuery -GraphRoot $graphRoot -AllowedHost $graphHost -StartUtc $startUtc -EndUtc $endUtc `
                            -UserFilters $cleanTargetUsers -Keyword $AuditKeyword -ExistingQueryId $ExistingAuditQueryId -CreateNewQuery:$AlwaysCreateAuditQuery `
                            -PollSeconds $PollSeconds -TimeoutSeconds $TimeoutSeconds -WarningList $reportWarnings -SubmitOnly
                        $purviewQueryId = $auditSubmitted.QueryId
                    }
                    catch {
                        $purviewAuditStatus = "Failed ($($_.Exception.Message))"
                        throw
                    }
                }
            }

            Write-PromptField -Label 'Items retrieved' -Value "$($interactionEntries.Count) (prompts + responses) in $([Math]::Round($fetchWatch.Elapsed.TotalSeconds, 1))s"

            if ($unlicensedAll.Count -gt 0) {
                $sampleUsers = ($unlicensedAll | Select-Object -First 5) -join ', '
                $moreCount = if ($unlicensedAll.Count -gt 5) { " (+$($unlicensedAll.Count - 5) more)" } else { '' }
                Write-PromptWarning -Indent 4 -WarningList $reportWarnings -Message "$($unlicensedAll.Count) user(s) skipped - no Microsoft 365 Copilot licence or mailbox: $sampleUsers$moreCount"
            }

            if ($interactionSucceededForAny) {
                $promptContentAccess = 'FullTenantAppOnly'
            }
            elseif ($promptContentAccess -eq 'Skipped') {
                $promptContentAccess = if ($queriedUserCount -eq 0) {
                    'FullTenantAppOnly (0 candidate users in window)'
                }
                elseif ($unlicensedAll.Count -gt 0) {
                    'NoCopilotLicensedMailboxes (403/404/412)'
                }
                else {
                    'NoInteractionsReturned'
                }
            }
        }

        # Collect the background Purview audit search (waits only for whatever time is still outstanding)
        if ($useAudit -and $null -ne $auditSubmitted) {
            $stepNumber++
            if ($stepNumber -ge $stepTotal) { $stepTotal = $stepNumber + 1 }
            $collectTitle = if ((-not $hasAppInteractionScope) -and -not $OmitInteractionHistory) {
                'Purview audit search: collecting fallback results'
            }
            else {
                'Purview audit search: collecting results'
            }
            Write-PromptHeader -Title $collectTitle -Step ('{0}/{1}' -f $stepNumber, $stepTotal)
            $elapsedText = if ($null -ne $phaseWatch) {
                '{0}s since the search was submitted' -f [Math]::Round($phaseWatch.Elapsed.TotalSeconds, 1)
            }
            else {
                'not timed'
            }
            Write-PromptField -Label 'Elapsed' -Value $elapsedText
            try {
                $auditResult = Invoke-PurviewAiAuditQuery `
                    -GraphRoot $graphRoot `
                    -AllowedHost $graphHost `
                    -StartUtc $startUtc `
                    -EndUtc $endUtc `
                    -UserFilters $cleanTargetUsers `
                    -Keyword $AuditKeyword `
                    -ExistingQueryId $auditSubmitted.QueryId `
                    -PollSeconds $PollSeconds `
                    -TimeoutSeconds $TimeoutSeconds `
                    -WarningList $reportWarnings

                $purviewQueryId = $auditResult.QueryId
                $purviewAuditStatus = "Succeeded ($($auditResult.Records.Count) raw audit record(s))"
                $purviewLimitExceeded = [bool]$auditResult.RecordCountLimitExceeded
                $purviewSucceeded = $true

                if ($auditResult.Records.Count -gt 0) {
                    $labelLookup = Get-SensitivityLabelLookup -GraphRoot $graphRoot -AllowedHost $graphHost
                }
                $purviewItems = @(ConvertFrom-PurviewAuditRecord -Records $auditResult.Records -SensitivityLabelMap $labelLookup)
                Write-PromptField -Label 'Purview prompt events' -Value "$($purviewItems.Count) AI prompt event(s) parsed" -Color Green

                # Users seen in audit but not already queried (e.g. licence assigned another way): second parallel pass.
                if (-not $OmitInteractionHistory -and $hasAppInteractionScope -and $interactionSucceededForAny) {
                    $queriedKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                    foreach ($cu in @($candidateUsers)) {
                        if ($cu.UserId) { [void]$queriedKeys.Add([string]$cu.UserId) }
                        if ($cu.UserPrincipalName) { [void]$queriedKeys.Add([string]$cu.UserPrincipalName) }
                    }
                    $extraUsers = [System.Collections.Generic.List[object]]::new()
                    $extraSeen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                    foreach ($pItem in $purviewItems) {
                        $uid = [string]$pItem.UserId
                        $upn = [string]$pItem.UserPrincipalName
                        if (($uid -and $queriedKeys.Contains($uid)) -or ($upn -and $queriedKeys.Contains($upn))) { continue }
                        $k = if ($uid) { $uid } else { $upn }
                        if ($k -and $extraSeen.Add($k)) {
                            $extraUsers.Add([pscustomobject]@{ UserId = $uid; UserPrincipalName = $upn; DisplayName = '' })
                        }
                    }
                    if ($extraUsers.Count -gt 0) {
                        Write-PromptNote "Querying $($extraUsers.Count) more user(s) found in the audit results..."
                        $queriedUserCount += $extraUsers.Count
                        $fetch2 = Get-AiInteractionEntry -GraphRoot $graphRoot -AllowedHost $graphHost -Users $extraUsers.ToArray() `
                            -StartUtc $startUtc -EndUtc $endUtc -Throttle $ParallelCount -ChunkDays $WindowChunkDays -WarningList $reportWarnings
                        foreach ($e in $fetch2.Entries) { $interactionEntries.Add($e) }
                        Write-PromptField -Label 'Items retrieved (total)' -Value "$($interactionEntries.Count)"
                    }
                }
            }
            catch {
                $errCode = Get-GraphErrorStatusCode -ErrorRecord $_
                $purviewAuditStatus = "Failed ($($_.Exception.Message))"
                if ($OmitInteractionHistory -or -not $interactionSucceededForAny) {
                    throw
                }
                $codeSuffix = if ($null -ne $errCode) { " (HTTP $errCode)" } else { '' }
                Write-PromptWarning -Indent 4 -WarningList $reportWarnings -Message "Purview AI audit query could not complete${codeSuffix}: $($_.Exception.Message). Report contains Graph AI Interaction History only."
            }
        }

        if (-not $purviewSucceeded -and -not $interactionSucceededForAny -and -not ($purviewAuditStatus -like 'Succeeded*') -and $promptContentAccess -like '*HTTP 40*') {
            throw 'Neither Microsoft Purview Audit Logs nor Graph AI Interaction History could be accessed with the current permissions. Grant AuditLogsQuery.Read.All and/or AiEnterpriseInteraction.Read.All.'
        }

        # Correlate and write JSON + HTML summary reports
        $stepNumber++
        if ($stepNumber -gt $stepTotal) { $stepTotal = $stepNumber }
        Write-PromptHeader -Title 'Build the report files' -Step ('{0}/{1}' -f $stepNumber, $stepTotal)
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
        $promptTextCollectedLabel = if ($hasAppInteractionScope -and -not $OmitInteractionHistory -and $promptContentAccess -notlike 'PurviewMetadataOnly*') { 'Yes' } else { 'No' }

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
            applicationName                 = $appDisplayLabel
            appSelection                    = $appSelection
            promptTextCollected             = $promptTextCollectedLabel
            periodDays                      = $ReportDays
            filterStartDateTimeUtc          = $startUtc.ToString('yyyy-MM-ddTHH:mm:ssZ', [System.Globalization.CultureInfo]::InvariantCulture)
            filterEndDateTimeUtc            = $endUtc.ToString('yyyy-MM-ddTHH:mm:ssZ', [System.Globalization.CultureInfo]::InvariantCulture)
            userFilter                      = [string[]]$cleanTargetUsers
            includeResponses                = [bool]$WithResponses.IsPresent
            purviewAuditQueryId             = $purviewQueryId
            purviewAuditStatus              = $purviewAuditStatus
            purviewRecordCountLimitExceeded = $purviewLimitExceeded
            promptContentAccess             = $promptContentAccess
            retrievalMethod                 = $retrievalMethod
            usersQueried                    = $queriedUserCount
            parallelism                     = $ParallelCount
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

        $stagedCsvFile = $null
        $stagedTxtFile = $null
        $exportedPromptCount = 0
        if (-not $OmitPromptExport) {
            $stagedCsvFile = "$csvFile.$([guid]::NewGuid().ToString('N')).tmp"
            $stagedTxtFile = "$txtFile.$([guid]::NewGuid().ToString('N')).tmp"
            $stagedFiles.Add($stagedCsvFile)
            $stagedFiles.Add($stagedTxtFile)
            $exportedPromptCount = Export-AiPromptTextFiles -Prompts $unifiedPrompts -CsvPath $stagedCsvFile -TxtPath $stagedTxtFile
        }

        Publish-StagedFile -StagedPath $stagedJsonFile -DestinationPath $jsonFile
        $stagedFiles.Remove($stagedJsonFile) | Out-Null
        $publishedFiles.Add($jsonFile)

        Publish-StagedFile -StagedPath $stagedHtmlFile -DestinationPath $htmlFile
        $stagedFiles.Remove($stagedHtmlFile) | Out-Null
        $publishedFiles.Add($htmlFile)

        if (-not $OmitPromptExport) {
            Publish-StagedFile -StagedPath $stagedCsvFile -DestinationPath $csvFile
            $stagedFiles.Remove($stagedCsvFile) | Out-Null
            $publishedFiles.Add($csvFile)
            Publish-StagedFile -StagedPath $stagedTxtFile -DestinationPath $txtFile
            $stagedFiles.Remove($stagedTxtFile) | Out-Null
            $publishedFiles.Add($txtFile)
        }
        $reportPublished = $true

        $durText = if ($durationSeconds -ge 60) { '{0}m {1}s' -f [int][Math]::Floor($durationSeconds / 60), [int]($durationSeconds % 60) } else { "${durationSeconds}s" }
        Write-PromptBanner -Title 'REPORT COMPLETE' -Color Green
        Write-PromptHeader -Title 'Summary'
        Write-PromptField -Label 'Tenant' -Value $activeTenantId
        Write-PromptField -Label 'Authentication' -Value $authModeLabel
        Write-PromptField -Label 'App' -Value $appDisplayLabel
        Write-PromptField -Label 'App selection' -Value $appSelection
        Write-PromptField -Label 'Prompt text collected' -Value $promptTextCollectedLabel -Color $(if ($promptTextCollectedLabel -eq 'Yes') { [System.ConsoleColor]::Green } else { [System.ConsoleColor]::Yellow })
        Write-PromptField -Label 'Window starts' -Value (Format-PromptWindowTime -Utc $startUtc)
        Write-PromptField -Label 'Window ends' -Value (Format-PromptWindowTime -Utc $endUtc)
        Write-PromptField -Label 'Users queried' -Value $queriedUserCount
        Write-PromptField -Label 'Users with activity' -Value $summaryObj.uniqueUsers
        Write-PromptField -Label 'Prompts (with text)' -Value $summaryObj.promptsWithTextCount -Color $(if ($summaryObj.promptsWithTextCount -gt 0) { [System.ConsoleColor]::Green } else { [System.ConsoleColor]::Yellow })
        if ($summaryObj.metadataOnlyCount -gt 0) { Write-PromptField -Label 'Events without text' -Value $summaryObj.metadataOnlyCount }
        Write-PromptField -Label 'AI apps / hosts' -Value $summaryObj.uniqueApps
        if ($useAudit) {
            Write-PromptField -Label 'Sensitive-file hits' -Value $summaryObj.sensitiveResourceInteractions -Color $(if ($summaryObj.sensitiveResourceInteractions -gt 0) { [System.ConsoleColor]::Yellow } else { [System.ConsoleColor]::Gray })
            Write-PromptField -Label 'Risk / policy flags' -Value $summaryObj.riskFlaggedInteractions -Color $(if ($summaryObj.riskFlaggedInteractions -gt 0) { [System.ConsoleColor]::Yellow } else { [System.ConsoleColor]::Green })
        }
        Write-PromptField -Label 'Warnings' -Value $reportWarnings.Count -Color $(if ($reportWarnings.Count -gt 0) { [System.ConsoleColor]::Yellow } else { [System.ConsoleColor]::Green })
        Write-PromptField -Label 'Duration' -Value $durText
        Write-PromptConsole ''
        Write-PromptField -Label 'HTML report' -Value $htmlFile -Color Green
        Write-PromptField -Label 'JSON file' -Value $jsonFile -Color Green
        if ($OmitPromptExport) {
            Write-PromptField -Label 'Prompt CSV / text' -Value 'Skipped (-NoPromptExport)'
        }
        else {
            Write-PromptField -Label 'Prompts CSV' -Value ("{0}  ({1} row(s))" -f $csvFile, $exportedPromptCount) -Color Green
            Write-PromptField -Label 'Prompts text' -Value $txtFile -Color Green
        }

        if ($summaryObj.promptsWithTextCount -eq 0 -and $interactionSucceededForAny) {
            Write-PromptNote 'No prompts were found in this window. Try a longer window, e.g. -Days 30.'
        }
        if ($reportWarnings.Count -gt 0) {
            Write-PromptHeader -Title 'Warnings'
            $wIndex = 0
            foreach ($w in $reportWarnings) { $wIndex++; Write-PromptConsole ("    {0}. {1}" -f $wIndex, $w) -Color Yellow }
        }

        if (-not $SkipLaunch) {
            Write-PromptNote 'Opening the HTML report in your default browser...'
            try {
                Start-Process -FilePath $htmlFile -ErrorAction Stop | Out-Null
            }
            catch {
                $launchWarn = "HTML report saved to '$htmlFile', but automatic browser launch failed: $($_.Exception.Message)"
                Write-PromptWarning -Indent 2 -WarningList $reportWarnings -Message $launchWarn
            }
        }

        Write-PromptConsole ''

        if ($EmitResult) {
            return [pscustomobject]@{
                HtmlReportPath                = $htmlFile
                JsonReportPath                = $jsonFile
                PromptsCsvPath                = $csvFile
                PromptsTxtPath                = $txtFile
                PromptsExportedCount          = $(if ($OmitPromptExport) { 0 } else { $exportedPromptCount })
                TenantId                      = $activeTenantId
                Environment                   = $GraphEnvironment
                AuthenticationMode            = $authModeLabel
                ApplicationName               = $appDisplayLabel
                AppSelection                  = $appSelection
                PromptTextCollected           = $promptTextCollectedLabel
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
        Write-PromptConsole ''
        Write-PromptError 'The AI prompt report could not be completed.' -Indent 2
        Write-PromptConsole ("      Reason: {0}" -f $_.Exception.Message) -Color Red
        Write-PromptNote 'Run again with -Verbose or -Debug for technical detail. No report files were written.' -Indent 6
        Write-PromptConsole ''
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
    $modeSwitches = @($CreateApp, $GrantMissingPermissions, $AddCertificateToApp) | Where-Object { $_ }
    if (@($modeSwitches).Count -gt 1) {
        Write-PromptError 'Use only one of -CreateApp, -GrantMissingPermissions and -AddCertificateToApp at a time.' -Indent 2
        $global:LASTEXITCODE = 1
        exit 1
    }
    if (($GrantMissingPermissions -or $AddCertificateToApp) -and [string]::IsNullOrWhiteSpace($AppId)) {
        Write-PromptError '-GrantMissingPermissions and -AddCertificateToApp need -AppId <application (client) ID>.' -Indent 2
        Write-PromptNote 'Find the ID with: .\ai-prompt-report.ps1 -DiscoverApp -CertificateSearchPath <folder>' -Indent 4
        $global:LASTEXITCODE = 1
        exit 1
    }
    if ($GrantMissingPermissions -or $AddCertificateToApp) {
        $modParams = @{
            TargetAppId      = $AppId
            TargetTenantId   = $TenantId
            DeviceCode       = [bool]$UseDeviceCode
            GraphEnvironment = $Environment
        }
        if ($GrantMissingPermissions) { $modParams['WithAudit'] = [bool]$IncludePurviewAudit }
        if ($AddCertificateToApp) { $modParams['CertificateFile'] = $CertificateOutputPath }
        if ($PSBoundParameters.ContainsKey('WhatIf')) { $modParams['WhatIf'] = $WhatIfPreference }
        if ($PSBoundParameters.ContainsKey('Confirm')) { $modParams['Confirm'] = $ConfirmPreference }
        try {
            if ($GrantMissingPermissions) { Invoke-PromptGrantMissingPermission @modParams }
            else { Invoke-PromptAddCertificateToApp @modParams }
        }
        catch {
            Write-PromptConsole ''
            Write-PromptError 'The app change did not complete.' -Indent 2
            Write-PromptConsole ("      Reason: {0}" -f $_.Exception.Message) -Color Red
            Write-PromptNote 'Re-running is safe: items that are already in place are left alone.' -Indent 6
            $global:LASTEXITCODE = 1
            exit 1
        }
        return
    }
    if ($CreateApp) {
        $setupParams = @{
            Name             = $AppName
            TargetTenantId   = $TenantId
            CertificateFile  = $CertificateOutputPath
            WithAudit        = [bool]$IncludePurviewAudit
            DeviceCode       = [bool]$UseDeviceCode
            GraphEnvironment = $Environment
        }
        if ($PSBoundParameters.ContainsKey('WhatIf')) { $setupParams['WhatIf'] = $WhatIfPreference }
        if ($PSBoundParameters.ContainsKey('Confirm')) { $setupParams['Confirm'] = $ConfirmPreference }
        try {
            Invoke-AiPromptReportAppSetup @setupParams
        }
        catch {
            Write-PromptConsole ''
            Write-PromptError 'App setup did not complete.' -Indent 2
            Write-PromptConsole ("      Reason: {0}" -f $_.Exception.Message) -Color Red
            Write-PromptNote 'Nothing further was changed. Re-running -CreateApp is safe: existing items are reused.' -Indent 6
            $global:LASTEXITCODE = 1
            exit 1
        }
        return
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
        WithPurviewAudit       = $IncludePurviewAudit
        AllUsers               = $AllUsers
        ParallelCount          = $ThrottleLimit
        WindowChunkDays        = $ChunkDays
        OmitInteractionHistory = $SkipInteractionHistory
        UserCap               = $MaxUsers
        PollSeconds           = $PollIntervalSeconds
        TimeoutSeconds        = $QueryTimeoutSeconds
        SkipLaunch            = $NoLaunch
        OmitPromptExport      = $NoPromptExport
        DoDiscoverApp         = $DiscoverApp
        NoAutoDiscover        = $NoAutoDiscover
        CertSearchPath        = $CertificateSearchPath
        DeviceCode            = $UseDeviceCode
        EmitResult            = $PassThru
    }
    if ($PSBoundParameters.ContainsKey('WhatIf')) {
        $invokeParams['WhatIf'] = $WhatIfPreference
    }
    if ($PSBoundParameters.ContainsKey('Confirm')) {
        $invokeParams['Confirm'] = $ConfirmPreference
    }
    try {
        Invoke-AiPromptReport @invokeParams
    }
    catch {
        # The failure has already been explained on screen; set a failing exit code instead of dumping a stack trace.
        $global:LASTEXITCODE = 1
        Write-Verbose ($_ | Out-String)
        exit 1
    }
}
