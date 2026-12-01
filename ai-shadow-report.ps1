<#
.SYNOPSIS
    Reports discovered cloud and Shadow AI apps, traffic, and associated users.
.DESCRIPTION
    Uses the Microsoft Graph beta Cloud Discovery API to export Shadow IT and
    Shadow AI reports: app-level traffic CSV, app-to-user associations CSV, and
    an interactive self-contained HTML summary report that opens automatically
    in your default browser upon completion (use -NoLaunch to skip launching).
    Discovered apps are classified against the AI application catalog (by app
    name and domain), Microsoft Defender for Cloud Apps AI categories
    (generativeAi, aiModelProvider, mcpServer, clientAiApp), and AI keyword
    heuristics. The HTML report includes interactive AI scope filters to focus
    on non-Microsoft AI and filter out Microsoft 365 / Microsoft AI services
    such as Copilot.

    The API does not provide traffic amounts per user; app totals must not be
    attributed to each user. By default, all discovered apps are exported
    whether sanctioned or not; use -AiOnly to export only AI-classified apps
    and skip non-AI user lookups.

    Requires Microsoft.Graph.Authentication, CloudApp-Discovery.Read.All with
    admin consent, appropriate Defender for Cloud Apps access, and populated
    Cloud Discovery reports. Only data visible in the selected streams and
    period is included. Streams can overlap; do not sum them indiscriminately.
    Transfer fields may be blank if the source does not supply that information.
    The Graph beta API can change and is not supported for production use.
    CSV values beginning with spreadsheet formula characters are prefixed with
    an apostrophe to prevent formula execution.
.PARAMETER Days
    The lookback period: 7, 30, or 90 days. The default is 30.
.PARAMETER StreamId
    Optional discovery stream ID. If omitted, all available streams are used.
.PARAMETER TenantId
    Optional tenant ID or domain for interactive Graph authentication.
.PARAMETER Environment
    Microsoft Graph cloud environment: Global, USGov, or USGovDoD. Defaults to Global.
.PARAMETER OutputDirectory
    Existing directory for the generated report files. Defaults to the script's directory.
.PARAMETER CatalogPath
    Path to an AI application catalog JSON file (ai-apps-catalog.json next to
    the script by default). Entries are merged with the built-in offline catalog;
    if missing or unreadable, the built-in catalog is used as a fallback.
.PARAMETER UpdateCatalog
    Downloads the latest JSON catalog from CatalogUri before classifying apps,
    caches it to CatalogPath when writable, and falls back to local/built-in
    rules if offline.
.PARAMETER CatalogUri
    HTTPS URL used by -UpdateCatalog to fetch the latest catalog JSON.
.PARAMETER AiOnly
    Exports only AI-classified apps (Known AI-capable product and Possible AI
    product) and skips per-app Graph user queries for non-AI apps.
.PARAMETER AiUsersOnly
    Exports all discovered apps, but queries per-app Graph user associations
    only for AI-classified apps to speed up collection on large tenants.
.PARAMETER SkipUsers
    Skips per-app Graph user queries and leaves the app-user report header-only.
.PARAMETER NoLaunch
    Saves the HTML summary report without opening it in the default browser.
.PARAMETER PassThru
    Emits a structured summary object containing report paths, counts, and warnings.
.EXAMPLE
    .\ai-shadow-report.ps1 -Days 30
.EXAMPLE
    .\ai-shadow-report.ps1 -Days 30 -AiOnly -UpdateCatalog
.EXAMPLE
    .\ai-shadow-report.ps1 -Days 90 -StreamId 'stream-id' -NoLaunch -PassThru -Debug
.EXAMPLE
    .\ai-shadow-report.ps1 -Days 30 -Environment USGov -WhatIf
.LINK
    https://learn.microsoft.com/en-us/defender-cloud-apps/discovered-apps-api-graph
.LINK
    https://learn.microsoft.com/en-us/graph/api/resources/security-discoveredcloudappuser?view=graph-rest-beta
.LINK
    https://github.com/directorcia/Office365/wiki/Shadow-AI-and-Cloud-Discovery-Report
.NOTES
    CIAOPS - Provided as is, without warranty.
    Source - https://github.com/directorcia/Office365/blob/master/ai-shadow-report.ps1
#>

#requires -Version 5.1
[CmdletBinding(SupportsShouldProcess)]
param(
    [ValidateSet(7, 30, 90)]
    [int]$Days = 30,

    [ValidatePattern('\S')]
    [string]$StreamId,

    [ValidatePattern('\S')]
    [string]$TenantId,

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
    [string]$CatalogPath = $(
        if ($PSScriptRoot) {
            Join-Path $PSScriptRoot 'ai-apps-catalog.json'
        }
        else {
            Join-Path (Get-Location).ProviderPath 'ai-apps-catalog.json'
        }
    ),

    [switch]$UpdateCatalog,

    [ValidatePattern('^https://\S+$')]
    [string]$CatalogUri = 'https://raw.githubusercontent.com/directorcia/Office365/master/ai-apps-catalog.json',

    [switch]$AiOnly,

    [switch]$AiUsersOnly,

    [switch]$SkipUsers,

    [switch]$NoLaunch,

    [switch]$PassThru
)

$script:ShadowCatalogPathExplicit = $PSBoundParameters.ContainsKey('CatalogPath')
$script:ShadowBuiltInCatalogVersion = '2026.11.30-builtin'
$script:ShadowDefaultKeywordPattern = '(?i)\b(?:artificial intelligence|generative ai|chatgpt|openai|anthropic|large language model|llm|gpt[- ]?[345](?:\b|[.])|ai[- ](?:assistant|chat|writer|powered|search|agent|model)|powered by ai)\b'
$script:ShadowAiCategories = @(
    'generativeAi',
    'aiModelProvider',
    'mcpServer',
    'clientAiApp',
    'Generative AI',
    'AI Model Provider',
    'MCP Server',
    'Client AI App'
)
$script:ShadowBuiltInProducts = @(
    @{ Product = 'ChatGPT'; Pattern = '\bchatgpt\b|^OpenAI[._ -]ChatGPT' },
    @{ Product = 'OpenAI Codex'; Pattern = '\bcodex\b' },
    @{ Product = 'Claude'; Pattern = '\bclaude\b|^Anthropic[._ -]' },
    @{ Product = 'Microsoft / GitHub Copilot'; Pattern = '\bcopilot\b|^Microsoft[._ -]Copilot' },
    @{ Product = 'Google Gemini'; Pattern = '\bgemini\b' },
    @{ Product = 'xAI Grok'; Pattern = '\bgrok\b|^xai[._ -]' },
    @{ Product = 'DeepSeek'; Pattern = '\bdeepseek\b' },
    @{ Product = 'Mistral / Le Chat'; Pattern = '\bmistral\b|\ble[ -]chat\b' },
    @{ Product = 'Meta AI / Llama'; Pattern = '\bmeta[ -]ai\b|\bollama\b|\bllama(?:file|cpp)\b' },
    @{ Product = 'Qwen'; Pattern = '\bqwen\b' },
    @{ Product = 'HuggingChat / Hugging Face'; Pattern = '\bhugging[ -]?(?:chat|face)\b' },
    @{ Product = 'Perplexity'; Pattern = '\bperplexity\b' },
    @{ Product = 'Ollama'; Pattern = '\bollama\b' },
    @{ Product = 'LM Studio'; Pattern = '\blm[ ._-]*studio\b' },
    @{ Product = 'GPT4All'; Pattern = '\bgpt4all\b' },
    @{ Product = 'KoboldCPP / Text Generation WebUI'; Pattern = '\bkoboldcpp\b|\boobabooga\b|\btext-generation-webui\b' },
    @{ Product = 'Msty'; Pattern = '^msty(?:\.exe)?$|\bmsty[ -]ai\b' },
    @{ Product = 'Jan'; Pattern = '^jan(?:\.exe)?$|^jan[- ]ai\b' },
    @{ Product = 'AnythingLLM'; Pattern = '\banything[ ._-]*llm\b' },
    @{ Product = 'Open WebUI'; Pattern = '\bopen[ ._-]*webui\b' },
    @{ Product = 'Chatbox'; Pattern = '\bchatbox(?:[ ._-]*ai)?\b' },
    @{ Product = 'Cursor'; Pattern = '^cursor(?:\.exe)?$|^cursor[ -](?:ai|editor)\b|^Anysphere[._ -]' },
    @{ Product = 'Windsurf / Codeium'; Pattern = '\bwindsurf\b|\bcodeium\b' },
    @{ Product = 'Amazon Q / CodeWhisperer'; Pattern = '\bamazon[ ._-]*q\b|\bcodewhisperer\b' },
    @{ Product = 'JetBrains AI / Junie'; Pattern = '\bjetbrains[ ._-]*ai\b|\bjunie\b' },
    @{ Product = 'Supermaven'; Pattern = '\bsupermaven\b' },
    @{ Product = 'Augment Code'; Pattern = '\baugment[ ._-]*code\b' },
    @{ Product = 'Sourcegraph Cody'; Pattern = '\bsourcegraph[ ._-]*cody\b|^sourcegraph\.cody-ai$' },
    @{ Product = 'Kilo Code / Goose'; Pattern = '\bkilo[ ._-]*code\b|^goose(?:-ai)?(?:\.exe)?$' },
    @{ Product = 'Tabnine'; Pattern = '\btabnine\b' },
    @{ Product = 'Continue'; Pattern = '^continue(?:\.continue)?$|^continue[ -].*\bai\b' },
    @{ Product = 'Cline / Roo Code'; Pattern = '\bcline\b|\broo[ ._-]*code\b|^saoudriz\.claude-dev$' },
    @{ Product = 'Aider'; Pattern = '^aider(?:\.exe)?$|^aider[- ]chat\b' },
    @{ Product = 'Grammarly'; Pattern = '\bgrammarly\b' },
    @{ Product = 'Microsoft Editor'; Pattern = '^microsoft[ -]editor\b' },
    @{ Product = 'QuillBot'; Pattern = '\bquillbot\b' },
    @{ Product = 'Wordtune'; Pattern = '\bwordtune\b' },
    @{ Product = 'DeepL'; Pattern = '\bdeepl\b' },
    @{ Product = 'Krisp'; Pattern = '\bkrisp\b' },
    @{ Product = 'Read AI'; Pattern = '^read[ ._-]*ai\b' },
    @{ Product = 'Granola'; Pattern = '^granola(?:\.exe)?$|\bgranola[ -]ai\b' },
    @{ Product = 'Tactiq'; Pattern = '\btactiq\b' },
    @{ Product = 'tl;dv'; Pattern = '\btldv\b|\btl;dv\b' },
    @{ Product = 'ElevenLabs'; Pattern = '\belevenlabs\b' },
    @{ Product = 'Suno / Udio'; Pattern = '^suno[ -]ai\b|^udio[ -]ai\b' },
    @{ Product = 'HeyGen / Synthesia'; Pattern = '\bheygen\b|\bsynthesia\b' },
    @{ Product = 'Luma / Kling'; Pattern = '\bluma[ -]ai\b|\bkling[ -]ai\b' },
    @{ Product = 'Adobe Firefly'; Pattern = '\bfirefly\b' },
    @{ Product = 'Midjourney'; Pattern = '\bmidjourney\b' },
    @{ Product = 'Leonardo AI'; Pattern = '\bleonardo[ ._-]*ai\b' },
    @{ Product = 'DALL-E'; Pattern = '\bdall[ ._-]*e\b' },
    @{ Product = 'Runway'; Pattern = '\brunway(?:ml)?\b' },
    @{ Product = 'Canva'; Pattern = '\bcanva(?:[ -]ai)?\b' },
    @{ Product = 'Gamma'; Pattern = '^gamma[ -]ai\b' },
    @{ Product = 'NotebookLM'; Pattern = '\bnotebooklm\b' },
    @{ Product = 'Notion'; Pattern = '^notion(?:\.exe)?$|^notion[ -]ai\b' },
    @{ Product = 'Jasper'; Pattern = '^jasper(?:[ ._-]*ai)?(?:\.exe)?$' },
    @{ Product = 'Otter.ai'; Pattern = '\botter[ ._-]ai\b' },
    @{ Product = 'Fireflies.ai'; Pattern = '\bfireflies[ ._-]ai\b' },
    @{ Product = 'Fathom'; Pattern = '^fathom(?:\.exe)?$|^fathom[ -].*(?:ai|notetaker)' },
    @{ Product = 'Descript'; Pattern = '\bdescript\b' },
    @{ Product = 'Rewind / Limitless'; Pattern = '^rewind(?:\.exe)?$|^limitless(?:\.exe)?$' },
    @{ Product = 'Poe'; Pattern = '^poe(?:\.exe)?$|^poe[ -].*\bai\b' },
    @{ Product = 'Monica'; Pattern = '^monica(?:\.exe)?$|^monica[ :|-]' },
    @{ Product = 'Merlin'; Pattern = '^merlin.*\b(?:ai|chatgpt)\b' },
    @{ Product = 'Sider'; Pattern = '^sider(?:[ :|-]|$)' },
    @{ Product = 'HARPA AI'; Pattern = '\bharpa\b' },
    @{ Product = 'MaxAI'; Pattern = '\bmaxai\b' },
    @{ Product = 'Superpower ChatGPT'; Pattern = '\bsuperpower[ -]chatgpt\b' },
    @{ Product = 'You.com'; Pattern = '^you\.com\b|\byou[ -]ai\b' },
    @{ Product = 'ComfyUI'; Pattern = '\bcomfyui\b' },
    @{ Product = 'Stable Diffusion / Fooocus'; Pattern = '\bstable[ -]diffusion\b|\bfooocus\b|\bautomatic1111\b' },
    @{ Product = 'InvokeAI'; Pattern = '\binvoke[ ._-]*ai\b' },
    @{ Product = 'Pinokio'; Pattern = '^pinokio(?:\.exe)?$' }
)
$script:ShadowKnownAiDomains = @{
    'chatgpt.com'           = 'ChatGPT'
    'openai.com'            = 'ChatGPT'
    'claude.ai'             = 'Claude'
    'anthropic.com'         = 'Claude'
    'copilot.microsoft.com'       = 'Microsoft / GitHub Copilot'
    'copilot.cloud.microsoft'     = 'Microsoft / GitHub Copilot'
    'githubcopilot.com'           = 'Microsoft / GitHub Copilot'
    'gemini.google.com'     = 'Google Gemini'
    'aistudio.google.com'   = 'Google Gemini'
    'notebooklm.google.com' = 'NotebookLM'
    'grok.com'              = 'xAI Grok'
    'x.ai'                  = 'xAI Grok'
    'deepseek.com'          = 'DeepSeek'
    'mistral.ai'            = 'Mistral / Le Chat'
    'meta.ai'               = 'Meta AI / Llama'
    'huggingface.co'        = 'HuggingChat / Hugging Face'
    'perplexity.ai'         = 'Perplexity'
    'ollama.com'            = 'Ollama'
    'lmstudio.ai'           = 'LM Studio'
    'cursor.com'            = 'Cursor'
    'cursor.sh'             = 'Cursor'
    'codeium.com'           = 'Windsurf / Codeium'
    'windsurf.com'          = 'Windsurf / Codeium'
    'supermaven.com'        = 'Supermaven'
    'augmentcode.com'       = 'Augment Code'
    'tabnine.com'           = 'Tabnine'
    'continue.dev'          = 'Continue'
    'aider.chat'            = 'Aider'
    'grammarly.com'         = 'Grammarly'
    'quillbot.com'          = 'QuillBot'
    'wordtune.com'          = 'Wordtune'
    'deepl.com'             = 'DeepL'
    'krisp.ai'              = 'Krisp'
    'read.ai'               = 'Read AI'
    'granola.ai'            = 'Granola'
    'tactiq.io'             = 'Tactiq'
    'tldv.io'               = 'tl;dv'
    'elevenlabs.io'         = 'ElevenLabs'
    'suno.com'              = 'Suno / Udio'
    'suno.ai'               = 'Suno / Udio'
    'udio.com'              = 'Suno / Udio'
    'heygen.com'            = 'HeyGen / Synthesia'
    'synthesia.io'          = 'HeyGen / Synthesia'
    'lumalabs.ai'           = 'Luma / Kling'
    'klingai.com'           = 'Luma / Kling'
    'firefly.adobe.com'     = 'Adobe Firefly'
    'midjourney.com'        = 'Midjourney'
    'leonardo.ai'           = 'Leonardo AI'
    'runwayml.com'          = 'Runway'
    'gamma.app'             = 'Gamma'
    'notion.so'             = 'Notion'
    'jasper.ai'             = 'Jasper'
    'otter.ai'              = 'Otter.ai'
    'fireflies.ai'          = 'Fireflies.ai'
    'fathom.video'          = 'Fathom'
    'descript.com'          = 'Descript'
    'limitless.ai'          = 'Rewind / Limitless'
    'poe.com'               = 'Poe'
    'monica.im'             = 'Monica'
    'sider.ai'              = 'Sider'
    'harpa.ai'              = 'HARPA AI'
    'maxai.me'              = 'MaxAI'
    'you.com'               = 'You.com'
    'openrouter.ai'         = 'OpenRouter'
    'cohere.com'            = 'Cohere'
    'replicate.com'         = 'Replicate'
    'together.ai'           = 'Together AI'
    'groq.com'              = 'Groq'
    'v0.dev'                = 'Vercel v0'
    'bolt.new'              = 'Bolt.new'
    'lovable.dev'           = 'Lovable'
}

# Writes formatted progress and summary lines to the console without polluting pipeline output.
function Write-ShadowConsole {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '')]
    param(
        [AllowEmptyString()][string]$Message = '',
        [System.ConsoleColor]$Color = [System.ConsoleColor]::Gray
    )

    Write-Host $Message -ForegroundColor $Color
}

# Formats an aligned key-value console line for consistent readability across stages.
function Write-ShadowField {
    param(
        [Parameter(Mandatory)][string]$Label,
        [AllowNull()][object]$Value,
        [int]$Indent = 4,
        [System.ConsoleColor]$Color = [System.ConsoleColor]::Gray
    )

    $pad = ' ' * $Indent
    Write-ShadowConsole -Message ('{0}{1,-23}: {2}' -f $pad, $Label, $Value) -Color $Color
}

# Displays an indented warning/notice line in the console layout and records it for report output.
function Write-ShadowWarning {
    param(
        [Parameter(Mandatory)][string]$Message,
        [int]$Indent = 4,
        [AllowNull()][System.Collections.Generic.List[string]]$WarningList
    )

    if ($null -ne $WarningList) {
        $WarningList.Add($Message)
    }
    $pad = ' ' * $Indent
    Write-ShadowConsole -Message ("{0}[!] {1}" -f $pad, $Message) -Color Yellow
    Write-Debug "Warning: $Message"
}

# Safely reads an optional property from a PSObject or dictionary without failing under StrictMode.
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
    $property = $InputObject.PSObject.Properties[$Name]
    if ($null -ne $property) {
        return $property.Value
    }
    return $null
}

# Resolves the Retry-After delay in seconds from HTTP response headers or error text, clamped to 1..120s.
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
        elseif ($headers -is [System.Collections.IEnumerable] -and $headers -isnot [string]) {
            foreach ($entry in $headers) {
                $headerKey = [string](Get-SafePropertyValue -InputObject $entry -Name 'Key')
                if ($headerKey -ieq 'Retry-After') {
                    foreach ($val in @(Get-SafePropertyValue -InputObject $entry -Name 'Value')) {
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

# Follows Microsoft Graph OData pagination while enforcing HTTPS host/URI safety and loop detection.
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

        [uri]$nextUri = $null
        if (-not [System.Uri]::TryCreate($Uri, [System.UriKind]::Absolute, [ref]$nextUri) -or
            $nextUri.Scheme -ne 'https' -or
            -not $nextUri.Host.Equals($AllowedHost, [System.StringComparison]::OrdinalIgnoreCase) -or
            $nextUri.Port -ne 443 -or
            -not [string]::IsNullOrEmpty($nextUri.UserInfo) -or
            -not [string]::IsNullOrEmpty($nextUri.Fragment)) {
            throw "Refusing an unexpected Graph request URL: $Uri"
        }

        Write-Debug "Requesting Graph collection page: $($nextUri.AbsolutePath)"
        $response = Invoke-GraphRequestWithRetry -Uri $Uri
        $hasValue = ($null -ne $response) -and (
            ($response -is [System.Collections.IDictionary] -and $response.Contains('value')) -or
            ($null -ne $response.PSObject.Properties['value'])
        )
        if (-not $hasValue) {
            throw "Graph returned an invalid collection response for $($nextUri.AbsolutePath)."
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

# Extracts an HTTP status code from an exception or Graph error record when available.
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
    return $null
}

# Executes a Graph GET request with Prefer header for evolvable AI categories and retry/backoff for 429/5xx.
function Invoke-GraphRequestWithRetry {
    param(
        [Parameter(Mandatory)][string]$Uri,
        [ValidateRange(1, 10)]
        [int]$MaxAttempts = 4
    )

    $headers = @{
        Prefer = 'include-unknown-enum-members'
    }

    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        try {
            return Invoke-MgGraphRequest -Method GET -Uri $Uri -Headers $headers -OutputType PSObject -ErrorAction Stop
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
                Write-Debug "Graph request failed permanently on attempt $attempt of $MaxAttempts for '$Uri': $message"
                throw
            }

            $defaultBackoff = [int][Math]::Pow(2, $attempt)
            $retrySeconds = Get-GraphRetryDelay `
                -Response $responseObj `
                -ErrorText $combinedError `
                -DefaultSeconds $defaultBackoff

            Write-ShadowWarning -Indent 6 -Message "Microsoft Graph throttled or returned a transient error; retrying in $retrySeconds seconds (attempt $attempt of $MaxAttempts)."
            Write-Debug "Graph retry URI: $Uri (StatusCode: $statusCode, Error: $message)"
            Start-Sleep -Seconds $retrySeconds
        }
    }
}

# Neutralizes leading spreadsheet formula characters and embedded line breaks to keep CSV exports safe.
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

# Builds a compiled AI catalog object from built-in rules optionally merged with parsed JSON catalog entries.
function ConvertTo-AiCatalogObject {
    param(
        [AllowNull()][object]$ParsedCatalog,
        [Parameter(Mandatory)][string]$SourceLabel,
        [AllowNull()][System.Collections.Generic.List[string]]$WarningList
    )

    $mergedEntries = [System.Collections.Generic.List[object]]::new()
    $indexByProduct = @{}
    foreach ($item in $script:ShadowBuiltInProducts) {
        $normKey = ([string]$item.Product).ToLowerInvariant()
        $indexByProduct[$normKey] = $mergedEntries.Count
        $mergedEntries.Add([pscustomobject]@{
            Product = [string]$item.Product
            Pattern = [string]$item.Pattern
        })
    }

    $version = $script:ShadowBuiltInCatalogVersion
    $keywordPattern = $script:ShadowDefaultKeywordPattern

    if ($null -ne $ParsedCatalog) {
        $rawProducts = Get-SafePropertyValue -InputObject $ParsedCatalog -Name 'products'
        if ($null -eq $rawProducts) {
            throw "AI catalog '$SourceLabel' does not contain a 'products' array."
        }
        foreach ($entry in @($rawProducts)) {
            $product = [string](Get-SafePropertyValue -InputObject $entry -Name 'product')
            $pattern = [string](Get-SafePropertyValue -InputObject $entry -Name 'pattern')
            if ([string]::IsNullOrWhiteSpace($product) -or [string]::IsNullOrWhiteSpace($pattern)) {
                $msg = "Catalog ($SourceLabel): Skipped catalog entry with missing product or pattern."
                Write-ShadowWarning -Indent 4 -Message $msg -WarningList $WarningList
                continue
            }
            try {
                $null = [regex]::new($pattern, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            }
            catch {
                $msg = "Catalog ($SourceLabel): Ignoring invalid regex for '$product': $($_.Exception.Message)"
                Write-ShadowWarning -Indent 4 -Message $msg -WarningList $WarningList
                continue
            }
            $normKey = $product.ToLowerInvariant()
            $newEntry = [pscustomobject]@{ Product = $product; Pattern = $pattern }
            if ($indexByProduct.ContainsKey($normKey)) {
                $mergedEntries[$indexByProduct[$normKey]] = $newEntry
            }
            else {
                $indexByProduct[$normKey] = $mergedEntries.Count
                $mergedEntries.Add($newEntry)
            }
        }

        $candidateKeyword = [string](Get-SafePropertyValue -InputObject $ParsedCatalog -Name 'keywordPattern')
        if (-not [string]::IsNullOrWhiteSpace($candidateKeyword)) {
            try {
                $null = [regex]::new($candidateKeyword, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
                $keywordPattern = $candidateKeyword
            }
            catch {
                $msg = "Catalog ($SourceLabel): Ignoring invalid keywordPattern regex; keeping built-in pattern: $($_.Exception.Message)"
                Write-ShadowWarning -Indent 4 -Message $msg -WarningList $WarningList
            }
        }

        $parsedVersion = [string](Get-SafePropertyValue -InputObject $ParsedCatalog -Name 'version')
        $version = if (-not [string]::IsNullOrWhiteSpace($parsedVersion)) { $parsedVersion } else { 'custom' }
    }

    $compiledRules = [System.Collections.Generic.List[object]]::new()
    foreach ($entry in $mergedEntries) {
        $compiledRules.Add([pscustomobject]@{
            Product = $entry.Product
            Regex   = [regex]::new($entry.Pattern, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        })
    }

    [pscustomobject]@{
        Rules        = $compiledRules.ToArray()
        KeywordRegex = [regex]::new($keywordPattern, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        Version      = $version
        Source       = $SourceLabel
        RuleCount    = $compiledRules.Count
    }
}

# Downloads remote AI catalog JSON over HTTPS with strict URI validation.
function Invoke-AiCatalogDownload {
    param([Parameter(Mandatory)][string]$Uri)

    [uri]$parsedUri = $null
    if (-not [System.Uri]::TryCreate($Uri, [System.UriKind]::Absolute, [ref]$parsedUri) -or
        $parsedUri.Scheme -ne 'https' -or
        -not [string]::IsNullOrEmpty($parsedUri.UserInfo) -or
        -not [string]::IsNullOrEmpty($parsedUri.Fragment)) {
        throw "CatalogUri must be a valid HTTPS URL without userinfo or fragment: '$Uri'"
    }

    $webParams = @{
        Uri         = $Uri
        TimeoutSec  = 15
        ErrorAction = 'Stop'
    }
    if ($PSVersionTable.PSVersion.Major -lt 6) {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $webParams.UseBasicParsing = $true
    }
    $response = Invoke-WebRequest @webParams
    return [string]$response.Content
}

# Loads and merges an AI catalog JSON file with built-in product rules.
function Import-AiCatalog {
    param(
        [Parameter(Mandatory)][string]$Path,
        [AllowNull()][System.Collections.Generic.List[string]]$WarningList
    )

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw "AI catalog '$Path' was not found."
    }

    try {
        $rawJson = Get-Content -LiteralPath $Path -Raw -ErrorAction Stop
        $parsed = $rawJson | ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        throw "AI catalog '$Path' could not be read as JSON: $($_.Exception.Message)"
    }

    return ConvertTo-AiCatalogObject -ParsedCatalog $parsed -SourceLabel "Local JSON ($Path)" -WarningList $WarningList
}

# Resolves the active AI catalog from online refresh, local sidecar JSON, or built-in offline fallback.
function Initialize-AiShadowCatalog {
    param(
        [string]$Path,
        [switch]$RefreshOnline,
        [string]$Uri = 'https://raw.githubusercontent.com/directorcia/Office365/master/ai-apps-catalog.json',
        [bool]$PathExplicit = $false,
        [AllowNull()][System.Collections.Generic.List[string]]$WarningList
    )

    if ($RefreshOnline) {
        try {
            $rawRemote = Invoke-AiCatalogDownload -Uri $Uri
            $parsedRemote = $rawRemote | ConvertFrom-Json -ErrorAction Stop
            $sourceLabel = "Updated online ($Uri)"
            if (-not [string]::IsNullOrWhiteSpace($Path)) {
                try {
                    $resolvedSave = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
                    $saveParent = Split-Path -Parent $resolvedSave
                    if ($saveParent -and -not (Test-Path -LiteralPath $saveParent -PathType Container)) {
                        New-Item -ItemType Directory -Path $saveParent -Force -ErrorAction Stop | Out-Null
                    }
                    [System.IO.File]::WriteAllText($resolvedSave, $rawRemote, [System.Text.UTF8Encoding]::new($false))
                    $sourceLabel = "Updated online & cached ($resolvedSave)"
                }
                catch {
                    $cacheMsg = "Catalog cache: Downloaded catalog applied in memory, but could not save to '$Path': $($_.Exception.Message)"
                    Write-ShadowWarning -Indent 4 -Message $cacheMsg -WarningList $WarningList
                }
            }
            return ConvertTo-AiCatalogObject -ParsedCatalog $parsedRemote -SourceLabel $sourceLabel -WarningList $WarningList
        }
        catch {
            $updateMsg = "Catalog update: Could not download catalog from '$Uri'; falling back to local/built-in catalog: $($_.Exception.Message)"
            Write-ShadowWarning -Indent 4 -Message $updateMsg -WarningList $WarningList
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($Path)) {
        $resolvedLocal = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
        if (Test-Path -LiteralPath $resolvedLocal -PathType Leaf) {
            try {
                return Import-AiCatalog -Path $resolvedLocal -WarningList $WarningList
            }
            catch {
                $fileMsg = "Catalog file: Failed to load '$resolvedLocal'; using built-in offline catalog: $($_.Exception.Message)"
                Write-ShadowWarning -Indent 4 -Message $fileMsg -WarningList $WarningList
            }
        }
        elseif ($PathExplicit) {
            $missingMsg = "Catalog file: Specified CatalogPath '$resolvedLocal' was not found; using built-in offline catalog."
            Write-ShadowWarning -Indent 4 -Message $missingMsg -WarningList $WarningList
        }
    }

    return ConvertTo-AiCatalogObject -ParsedCatalog $null -SourceLabel 'Built-in offline catalog' -WarningList $WarningList
}

# Evaluates individual app names, domains, and Defender for Cloud Apps categories against AI rules.
function Get-AiAppClassification {
    param(
        [AllowNull()][string]$AppName,
        [AllowNull()][string[]]$Domains,
        [AllowNull()][string]$Category,
        [AllowNull()][object]$Catalog
    )

    $candidates = [System.Collections.Generic.List[string]]::new()
    if (-not [string]::IsNullOrWhiteSpace($AppName)) {
        $candidates.Add($AppName.Trim())
    }
    foreach ($domain in @($Domains)) {
        if (-not [string]::IsNullOrWhiteSpace($domain)) {
            $trimmedDomain = $domain.Trim().TrimEnd('.')
            if (-not [string]::IsNullOrWhiteSpace($trimmedDomain)) {
                $candidates.Add($trimmedDomain)
            }
        }
    }

    $trimmedCategory = if ([string]::IsNullOrWhiteSpace($Category)) { '' } else { $Category.Trim() }
    $isMdcaAiCategory = $false
    if ($trimmedCategory) {
        foreach ($aiCategory in $script:ShadowAiCategories) {
            if ($trimmedCategory.Equals($aiCategory, [System.StringComparison]::OrdinalIgnoreCase)) {
                $isMdcaAiCategory = $true
                break
            }
        }
    }

    if ($candidates.Count -eq 0 -and -not $isMdcaAiCategory) {
        if ($null -eq $Catalog) {
            return [pscustomobject]@{
                Confidence = 'Classification unavailable'
                Products   = ''
                Evidence   = ''
            }
        }
        return [pscustomobject]@{
            Confidence = 'No AI match'
            Products   = ''
            Evidence   = 'No app name, domain, or AI category was present.'
        }
    }

    $matchedProducts = [System.Collections.Generic.HashSet[string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )
    $matchedViaDomain = $false
    foreach ($domain in @($Domains)) {
        if ([string]::IsNullOrWhiteSpace($domain)) {
            continue
        }
        $normalizedDomain = $domain.Trim().TrimEnd('.').ToLowerInvariant()
        if ([string]::IsNullOrWhiteSpace($normalizedDomain)) {
            continue
        }
        foreach ($knownDomain in $script:ShadowKnownAiDomains.Keys) {
            if ($normalizedDomain -eq $knownDomain -or $normalizedDomain.EndsWith(".$knownDomain")) {
                $matchedProducts.Add([string]$script:ShadowKnownAiDomains[$knownDomain]) | Out-Null
                $matchedViaDomain = $true
            }
        }
    }

    $matchedViaCatalog = $false
    if ($null -ne $Catalog) {
        foreach ($rule in @($Catalog.Rules)) {
            foreach ($candidate in $candidates) {
                if ($rule.Regex.IsMatch($candidate)) {
                    $matchedProducts.Add([string]$rule.Product) | Out-Null
                    $matchedViaCatalog = $true
                    break
                }
            }
        }
    }

    if ($matchedProducts.Count -gt 0 -or $isMdcaAiCategory) {
        $sortedProducts = @($matchedProducts | Sort-Object)
        if ($sortedProducts.Count -eq 0 -and -not [string]::IsNullOrWhiteSpace($AppName)) {
            $sortedProducts = @($AppName.Trim())
        }
        $evidenceParts = [System.Collections.Generic.List[string]]::new()
        if ($matchedViaCatalog -or $matchedViaDomain) {
            $evidenceParts.Add("Catalog/domain match: $($sortedProducts -join '; ')")
        }
        if ($isMdcaAiCategory) {
            $evidenceParts.Add("Defender category: $trimmedCategory")
        }
        return [pscustomobject]@{
            Confidence = 'Known AI-capable product'
            Products   = $sortedProducts -join '; '
            Evidence   = $evidenceParts -join ' | '
        }
    }

    if ($null -ne $Catalog -and $null -ne $Catalog.KeywordRegex) {
        foreach ($candidate in $candidates) {
            $keywordMatch = $Catalog.KeywordRegex.Match($candidate)
            if ($keywordMatch.Success) {
                return [pscustomobject]@{
                    Confidence = 'Possible AI product'
                    Products   = ''
                    Evidence   = "AI keyword in app name or domain: $($keywordMatch.Value)"
                }
            }
        }
    }

    if ($null -eq $Catalog) {
        return [pscustomobject]@{
            Confidence = 'Classification unavailable'
            Products   = ''
            Evidence   = ''
        }
    }

    return [pscustomobject]@{
        Confidence = 'No AI match'
        Products   = ''
        Evidence   = 'No app name, domain, or category matched AI rules.'
    }
}

# Formats a byte count into a human-readable string while preserving raw bytes for sorting.
function Format-ByteSize {
    param([AllowNull()][object]$Bytes)

    [long]$numericBytes = 0
    if ($null -eq $Bytes -or -not [long]::TryParse([string]$Bytes, [ref]$numericBytes) -or $numericBytes -lt 0) {
        return ''
    }
    if ($numericBytes -ge 1TB) { return ('{0:N2} TB' -f ($numericBytes / 1TB)) }
    if ($numericBytes -ge 1GB) { return ('{0:N2} GB' -f ($numericBytes / 1GB)) }
    if ($numericBytes -ge 1MB) { return ('{0:N2} MB' -f ($numericBytes / 1MB)) }
    if ($numericBytes -ge 1KB) { return ('{0:N2} KB' -f ($numericBytes / 1KB)) }
    return "$numericBytes B"
}

function Export-ReportCsv {
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Rows,
        [Parameter(Mandatory)][object]$Template,
        [Parameter(Mandatory)][string]$Path
    )

    if ($PSVersionTable.PSVersion.Major -lt 6) {
        if ($Rows.Count -gt 0) {
            $Rows | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
        }
        else {
            $Template | ConvertTo-Csv -NoTypeInformation | Select-Object -First 1 |
                Set-Content -LiteralPath $Path -Encoding UTF8 -ErrorAction Stop
        }
    }
    else {
        if ($Rows.Count -gt 0) {
            $Rows | Export-Csv -LiteralPath $Path -Encoding utf8BOM -ErrorAction Stop
        }
        else {
            $Template | ConvertTo-Csv | Select-Object -First 1 |
                Set-Content -LiteralPath $Path -Encoding utf8BOM -ErrorAction Stop
        }
    }
}

# Atomically publishes a staged temporary file without overwriting an existing report file.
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

# Determines whether an AI-classified app row represents first-party Microsoft / M365 AI (such as Copilot).
function Test-MicrosoftAiApp {
    param(
        [AllowNull()][string]$AppName,
        [AllowNull()][string]$Domains,
        [AllowNull()][string]$AiConfidence,
        [AllowNull()][string]$AiProducts
    )

    if ($AiConfidence -notin @('Known AI-capable product', 'Possible AI product')) {
        return $false
    }

    $cleanName = if ([string]::IsNullOrWhiteSpace($AppName)) { '' } else { $AppName.Trim().TrimStart("'").Trim() }

    $msDomains = @(
        'microsoft.com',
        'cloud.microsoft',
        'office.com',
        'office365.com',
        'microsoft365.com',
        'bing.com',
        'sharepoint.com',
        'onedrive.com',
        'live.com',
        'outlook.com',
        'clipchamp.com',
        'visualstudio.com',
        'githubcopilot.com',
        'copilot-proxy.githubusercontent.com',
        'openai.azure.com',
        'ai.azure.com',
        'ml.azure.com',
        'cognitiveservices.azure.com',
        'azureml.net'
    )

    $parsedDomains = [System.Collections.Generic.List[string]]::new()
    if (-not [string]::IsNullOrWhiteSpace($Domains)) {
        foreach ($part in @($Domains -split '[;,]')) {
            $norm = $part.Trim().TrimStart("'").Trim().TrimEnd('.').ToLowerInvariant()
            if (-not [string]::IsNullOrWhiteSpace($norm)) {
                $parsedDomains.Add($norm)
            }
        }
    }

    $msDomainHits = 0
    foreach ($dom in $parsedDomains) {
        foreach ($msDom in $msDomains) {
            if ($dom -eq $msDom -or $dom.EndsWith(".$msDom")) {
                $msDomainHits++
                break
            }
        }
    }

    if ($parsedDomains.Count -gt 0 -and $msDomainHits -eq $parsedDomains.Count) {
        return $true
    }

    $explicitMsAppPattern = '(?i)^(?:Microsoft(?:\s*365)?|M365|Office\s*365)\b|^Azure\s+(?:OpenAI|AI|Cognitive|Machine\s+Learning)\b|^GitHub\s+Copilot\b'
    if ($cleanName -match $explicitMsAppPattern) {
        return $true
    }

    $copilotOrM365NamePattern = '(?i)^Copilot$|^(?:Copilot\s+(?:for\s+(?:Microsoft\s*365|M365|Sales|Service|Finance|Security)|Studio|Pro|Chat|in\s+(?:Bing|Windows|Edge|Teams|Word|Excel|PowerPoint|Outlook|Loop)))\b|^(?:Security|Sales|Service|Finance|Windows|Edge|Bing)\s+Copilot\b|^Bing(?:\s+(?:Chat|AI|Image\s+Creator|Copilot))?$|^Clipchamp$|^Power\s+(?:Virtual\s+Agents|Automate|Apps|BI|Pages)\b'
    if ($cleanName -match $copilotOrM365NamePattern) {
        if ($parsedDomains.Count -eq 0 -or $msDomainHits -gt 0) {
            return $true
        }
    }

    return $false
}

# Generates a self-contained offline HTML dashboard for Cloud Discovery & Shadow AI findings.
function ConvertTo-ShadowReportHtml {
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$AppRows,
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$UserRows,
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Streams,
        [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$Warnings,
        [Parameter(Mandatory)][object]$Catalog,
        [Parameter(Mandatory)][string]$TenantId,
        [Parameter(Mandatory)][string]$EnvironmentName,
        [Parameter(Mandatory)][int]$PeriodDays,
        [Parameter(Mandatory)][bool]$AiOnlyFilter,
        [Parameter(Mandatory)][bool]$UsersSkipped,
        [Parameter(Mandatory)][string]$AppsCsvLeaf,
        [Parameter(Mandatory)][string]$UsersCsvLeaf,
        [Parameter(Mandatory)][datetime]$Started,
        [Parameter(Mandatory)][datetime]$Finished
    )

    $encode = { param($value) [System.Net.WebUtility]::HtmlEncode([string]$value) }
    $formatConfidenceBadge = {
        param([string]$conf)
        $safe = & $encode $conf
        switch ($conf) {
            'Known AI-capable product' { "<span class=`"badge badge-ai`">$safe</span>" }
            'Possible AI product'      { "<span class=`"badge badge-warn`">$safe</span>" }
            default                    { "<span class=`"badge badge-muted`">$safe</span>" }
        }
    }
    $formatSanctionBadge = {
        param([string]$statusText)
        $safe = & $encode $statusText
        if ($statusText -match '\bUnsanctioned\b') {
            return "<span class=`"badge badge-danger`">$safe</span>"
        }
        if ($statusText -match '\bSanctioned\b') {
            return "<span class=`"badge badge-success`">$safe</span>"
        }
        if ($statusText -match '\bMonitored\b') {
            return "<span class=`"badge badge-warn`">$safe</span>"
        }
        return "<span class=`"badge badge-muted`">$safe</span>"
    }

    $knownCount = @($AppRows | Where-Object { $_.AiConfidence -eq 'Known AI-capable product' }).Count
    $possibleCount = @($AppRows | Where-Object { $_.AiConfidence -eq 'Possible AI product' }).Count
    $unsanctionedAiCount = @(
        $AppRows | Where-Object {
            $_.AiConfidence -in @('Known AI-capable product', 'Possible AI product') -and
            ([string]$_.SanctionStatus) -match '\bUnsanctioned\b'
        }
    ).Count
    $nonMicrosoftAiCount = 0
    $msAiById = @{}
    $msAiByName = @{}

    $sortedApps = @(
        $AppRows | Sort-Object `
            @{ Expression = {
                switch ($_.AiConfidence) {
                    'Known AI-capable product' { 0 }
                    'Possible AI product'      { 1 }
                    default                    { 2 }
                }
            } },
            @{ Expression = {
                [long]$val = -1
                if ([long]::TryParse([string]$_.RiskScore, [ref]$val)) { -$val } else { 1 }
            } },
            @{ Expression = {
                [long]$val = -1
                if ([long]::TryParse([string]$_.TotalBytes, [ref]$val)) { -$val } else { 1 }
            } },
            AppName
    )

    $appTableRows = foreach ($row in $sortedApps) {
        $isAiRow = $row.AiConfidence -in @('Known AI-capable product', 'Possible AI product')
        $isMsAiRow = Test-MicrosoftAiApp `
            -AppName ([string]$row.AppName) `
            -Domains ([string]$row.Domains) `
            -AiConfidence ([string]$row.AiConfidence) `
            -AiProducts ([string]$row.AiProducts)
        if ($isAiRow -and -not $isMsAiRow) {
            $nonMicrosoftAiCount++
        }
        $rowStreamId = [string](Get-SafePropertyValue -InputObject $row -Name 'StreamId')
        $rowAppId = [string](Get-SafePropertyValue -InputObject $row -Name 'AppId')
        if (-not [string]::IsNullOrWhiteSpace($rowStreamId) -and -not [string]::IsNullOrWhiteSpace($rowAppId)) {
            $msAiById["$rowStreamId|$rowAppId"] = $isMsAiRow
        }
        $msAiByName["$($row.StreamName)|$($row.AppName)"] = $isMsAiRow

        $sanctionText = [string]$row.SanctionStatus
        $isUnsanctionedRow = [bool]($sanctionText -match '\bUnsanctioned\b')
        $isSanctionedRow = (-not $isUnsanctionedRow) -and [bool]($sanctionText -match '\bSanctioned\b')

        [long]$rawTotal = -1
        $hasTotal = [long]::TryParse([string]$row.TotalBytes, [ref]$rawTotal)
        $totalSort = if ($hasTotal) { $rawTotal } else { -1 }
        $formattedTotal = Format-ByteSize -Bytes $row.TotalBytes
        $totalTitle = if ($hasTotal) { " title=`"$(& $encode ('{0:N0} bytes' -f $rawTotal))`"" } else { '' }

        [long]$rawUpload = -1
        $hasUpload = [long]::TryParse([string]$row.UploadBytes, [ref]$rawUpload)
        $uploadSort = if ($hasUpload) { $rawUpload } else { -1 }
        $formattedUpload = Format-ByteSize -Bytes $row.UploadBytes
        $uploadTitle = if ($hasUpload) { " title=`"$(& $encode ('{0:N0} bytes' -f $rawUpload))`"" } else { '' }

        [long]$rawDownload = -1
        $hasDownload = [long]::TryParse([string]$row.DownloadBytes, [ref]$rawDownload)
        $downloadSort = if ($hasDownload) { $rawDownload } else { -1 }
        $formattedDownload = Format-ByteSize -Bytes $row.DownloadBytes
        $downloadTitle = if ($hasDownload) { " title=`"$(& $encode ('{0:N0} bytes' -f $rawDownload))`"" } else { '' }

        [long]$rawRisk = -1
        $hasRisk = [long]::TryParse([string]$row.RiskScore, [ref]$rawRisk)
        $riskSort = if ($hasRisk) { $rawRisk } else { -1 }
        $riskHtml = if ($hasRisk) {
            $riskClass = if ($rawRisk -ge 7) { 'badge-danger' } elseif ($rawRisk -ge 4) { 'badge-warn' } else { 'badge-success' }
            "<span class=`"badge $riskClass`">$(& $encode $row.RiskScore)</span>"
        }
        else {
            & $encode $row.RiskScore
        }

        [long]$rawUsers = -1
        $userSort = if ([long]::TryParse([string]$row.UserCount, [ref]$rawUsers)) { $rawUsers } else { -1 }

        '<tr data-ai="{0}" data-ms-ai="{1}" data-sanctioned="{2}" data-unsanctioned="{3}"><td><strong>{4}</strong></td><td>{5}</td><td>{6}</td><td>{7}</td><td class="num" data-num="{8}">{9}</td><td class="num" data-num="{10}">{11}</td><td class="num" data-num="{12}"{13}>{14}</td><td class="num" data-num="{15}"{16}>{17}</td><td class="num" data-num="{18}"{19}>{20}</td><td>{21}</td><td class="col-domains">{22}</td><td class="col-evidence">{23}</td><td>{24}</td></tr>' -f `
            $isAiRow.ToString().ToLowerInvariant(),
            $isMsAiRow.ToString().ToLowerInvariant(),
            $isSanctionedRow.ToString().ToLowerInvariant(),
            $isUnsanctionedRow.ToString().ToLowerInvariant(),
            (& $encode $row.AppName),
            (& $formatConfidenceBadge ([string]$row.AiConfidence)),
            (& $encode $row.AiProducts),
            (& $formatSanctionBadge ([string]$row.SanctionStatus)),
            $riskSort, $riskHtml,
            $userSort, (& $encode $row.UserCount),
            $uploadSort, $uploadTitle, (& $encode $formattedUpload),
            $downloadSort, $downloadTitle, (& $encode $formattedDownload),
            $totalSort, $totalTitle, (& $encode $formattedTotal),
            (& $encode $row.Category),
            (& $encode $row.Domains),
            (& $encode $row.AiEvidence),
            (& $encode $row.StreamName)
    }
    if ($sortedApps.Count -eq 0) {
        $appTableRows = @('<tr><td colspan="13">No discovered cloud applications matched the selected report filters and period.</td></tr>')
    }

    $aiUserRows = @(
        $UserRows | Where-Object {
            $AiOnlyFilter -or $_.AiConfidence -in @('Known AI-capable product', 'Possible AI product')
        }
    )
    $candidateUserRows = if ($aiUserRows.Count -gt 0) { $aiUserRows } else { $UserRows }
    $primaryUserRows = [System.Collections.Generic.List[object]]::new()
    $microsoftUserRows = [System.Collections.Generic.List[object]]::new()
    foreach ($candRow in $candidateUserRows) {
        $uStreamId = [string](Get-SafePropertyValue -InputObject $candRow -Name 'StreamId')
        $uAppId = [string](Get-SafePropertyValue -InputObject $candRow -Name 'AppId')
        $uIdKey = "$uStreamId|$uAppId"
        $uNameKey = "$($candRow.StreamName)|$($candRow.AppName)"
        $uIsMsAi = if (-not [string]::IsNullOrWhiteSpace($uStreamId) -and -not [string]::IsNullOrWhiteSpace($uAppId) -and $msAiById.ContainsKey($uIdKey)) {
            [bool]$msAiById[$uIdKey]
        }
        elseif ($msAiByName.ContainsKey($uNameKey)) {
            [bool]$msAiByName[$uNameKey]
        }
        else {
            Test-MicrosoftAiApp `
                -AppName ([string]$candRow.AppName) `
                -Domains ([string](Get-SafePropertyValue -InputObject $candRow -Name 'Domains')) `
                -AiConfidence ([string]$candRow.AiConfidence) `
                -AiProducts ([string](Get-SafePropertyValue -InputObject $candRow -Name 'AiProducts'))
        }
        $wrappedUserRow = [pscustomobject]@{
            Row    = $candRow
            IsMsAi = $uIsMsAi
        }
        if ($uIsMsAi) {
            $microsoftUserRows.Add($wrappedUserRow)
        }
        else {
            $primaryUserRows.Add($wrappedUserRow)
        }
    }
    $displayedUserRows = @($primaryUserRows) + @($microsoftUserRows)
    $maxHtmlUsers = 500
    $truncatedUsers = $displayedUserRows.Count -gt $maxHtmlUsers
    $userSlice = @($displayedUserRows | Select-Object -First $maxHtmlUsers)
    $userTableRows = foreach ($uEntry in $userSlice) {
        $uRow = $uEntry.Row
        $uIsAi = $uRow.AiConfidence -in @('Known AI-capable product', 'Possible AI product')
        $uIsMsAi = [bool]$uEntry.IsMsAi
        $uSanctionText = [string]$uRow.SanctionStatus
        $uIsUnsanctioned = [bool]($uSanctionText -match '\bUnsanctioned\b')
        $uIsSanctioned = (-not $uIsUnsanctioned) -and [bool]($uSanctionText -match '\bSanctioned\b')
        '<tr data-ai="{0}" data-ms-ai="{1}" data-sanctioned="{2}" data-unsanctioned="{3}"><td><strong>{4}</strong></td><td>{5}</td><td>{6}</td><td>{7}</td><td>{8}</td><td>{9}</td></tr>' -f `
            $uIsAi.ToString().ToLowerInvariant(),
            $uIsMsAi.ToString().ToLowerInvariant(),
            $uIsSanctioned.ToString().ToLowerInvariant(),
            $uIsUnsanctioned.ToString().ToLowerInvariant(),
            (& $encode $uRow.AppName),
            (& $formatConfidenceBadge ([string]$uRow.AiConfidence)),
            (& $formatSanctionBadge ([string]$uRow.SanctionStatus)),
            (& $encode $uRow.UserIdentifier),
            (& $encode $uRow.StreamName),
            (& $encode $uRow.AnonymizeUserData)
    }
    if ($UsersSkipped) {
        $userTableRows = @('<tr><td colspan="6">Per-app user queries were skipped (-SkipUsers).</td></tr>')
    }
    elseif ($userSlice.Count -eq 0) {
        $userTableRows = @('<tr><td colspan="6">No user associations were returned for the exported apps.</td></tr>')
    }

    $streamSummaryRows = foreach ($s in $Streams) {
        '<tr><td><strong>{0}</strong></td><td><code>{1}</code></td><td>{2}</td><td>{3}</td><td>{4}</td><td>{5}</td></tr>' -f `
            (& $encode $s.StreamName),
            (& $encode $s.StreamId),
            (& $encode $s.Provider),
            (& $encode $s.LastDataReceived),
            (& $encode $s.DiscoveredApps),
            (& $encode $s.Status)
    }

    $warningItems = if ($Warnings.Count -gt 0) {
        foreach ($w in $Warnings) {
            '<li>{0}</li>' -f ((& $encode $w) -replace '\r?\n', '<br>')
        }
    }
    else {
        @('<li>No operational warnings were recorded. Cloud Discovery coverage notes still apply.</li>')
    }

    $streamOptions = foreach ($streamName in @($AppRows | Select-Object -ExpandProperty StreamName -Unique | Where-Object { $_ } | Sort-Object)) {
        '<option>{0}</option>' -f (& $encode $streamName)
    }
    $sanctionOptions = foreach ($sanction in @($AppRows | Select-Object -ExpandProperty SanctionStatus -Unique | Where-Object { $_ } | Sort-Object)) {
        '<option>{0}</option>' -f (& $encode $sanction)
    }

    $durationSeconds = [Math]::Max(0, [Math]::Round(($Finished - $Started).TotalSeconds))
    $statusBanner = if ($Warnings.Count -gt 0) { 'Completed with warnings' } else { 'Completed' }
    $scopeBanner = if ($AiOnlyFilter) { "AI-only filter active ($PeriodDays-day lookback)" } else { "All discovered apps ($PeriodDays-day lookback)" }
    $catalogBanner = "Catalog v$($Catalog.Version) ($($Catalog.RuleCount) product rules - $($Catalog.Source))"
    $csvBanner = "Companion CSVs: $AppsCsvLeaf | $UsersCsvLeaf"
    $userHeadingNote = if ($truncatedUsers) {
        "Showing first $maxHtmlUsers of $($displayedUserRows.Count) rows in HTML; see $UsersCsvLeaf for the complete list."
    }
    elseif ($aiUserRows.Count -gt 0 -and -not $AiOnlyFilter -and $UserRows.Count -gt $aiUserRows.Count) {
        "Showing $($aiUserRows.Count) AI-related app-user associations in HTML ($($UserRows.Count) total associations saved to $UsersCsvLeaf)."
    }
    else {
        "Total exported app-user associations: $($UserRows.Count)."
    }

    @"
<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Shadow AI &amp; Cloud Discovery Report - $(& $encode $TenantId)</title>
<script>
  (() => {
    const param = new URLSearchParams(window.location.search).get("scoutTheme");
    const theme =
      param || (window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light");
    document.documentElement.setAttribute("data-theme", theme);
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
h1 { margin-bottom: 8px; } h2 { margin-top: 0; }
p { margin: 6px 0; }
.muted { color: var(--cp-text-muted); }
.cards { display: flex; flex-wrap: wrap; gap: 16px; margin: 24px 0; }
.card, section { background: var(--cp-surface); border: 1px solid var(--cp-border); border-radius: 16px; padding: 24px; }
.card { flex: 1; min-width: 180px; }
.number { display: block; font-size: 2rem; font-weight: 600; color: var(--cp-accent); }
section { margin-bottom: 24px; }
.scroll { overflow-x: auto; }
table { width: 100%; border-collapse: collapse; font-size: .875rem; }
th, td { padding: 12px; border-bottom: 1px solid var(--cp-border); text-align: left; vertical-align: top; overflow-wrap: break-word; }
th { background: var(--cp-surface-soft); white-space: nowrap; }
td.num { white-space: nowrap; font-variant-numeric: tabular-nums; }
td.col-domains { min-width: 180px; }
td.col-evidence { min-width: 240px; }
th[data-sort], th[data-usort] { cursor: pointer; user-select: none; }
th[data-sort]:hover, th[data-usort]:hover { background: var(--cp-accent-soft); }
tbody tr:hover { background: var(--cp-accent-soft); }
#findings { min-width: 1360px; }
.badge { display: inline-block; padding: 2px 10px; border-radius: 999px; font-size: .78rem; font-weight: 600; white-space: nowrap; }
.badge-ai { background: var(--cp-accent-soft); color: var(--cp-accent); }
.badge-success { background: var(--cp-success-bg); color: var(--cp-success-fg); }
.badge-danger { background: var(--cp-danger-bg); color: var(--cp-danger-fg); }
.badge-warn { background: var(--cp-warn-bg); color: var(--cp-warn-fg); }
.badge-muted { background: var(--cp-surface-soft); color: var(--cp-text-muted); }
code { font-family: Consolas, "Courier New", Courier, monospace; font-size: .84em; }
input, select, button { max-width: 100%; min-width: 0; padding: 10px 12px; border: 1px solid var(--cp-border-strong); border-radius: .625rem; background: var(--cp-surface); color: var(--cp-text); font: inherit; }
button { background: var(--cp-accent); color: var(--cp-accent-fg); cursor: pointer; font-weight: 500; }
button:hover { background: var(--cp-accent-hover); }
button.secondary { background: var(--cp-surface-soft); color: var(--cp-text); }
button.secondary:hover { background: var(--cp-accent-soft); }
header { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: flex-start; gap: 16px; }
input:focus-visible, select:focus-visible, button:focus-visible, th[data-sort]:focus-visible { outline: 2px solid var(--cp-accent); outline-offset: 2px; }
.filters { display: flex; flex-wrap: wrap; align-items: center; gap: 12px; margin: 16px 0; }
.notice { border-left: 4px solid var(--cp-warning); }
li { margin-bottom: 8px; }
@media (max-width: 600px) { body { padding: 16px; } section { padding: 16px; } }
@media print { .filters, button, #theme-toggle { display: none; } body { padding: 0; } .scroll { overflow: visible; } #findings { min-width: 0; } th, td { padding: 4px; font-size: 8pt; } }
</style>
</head>
<body><main>
<header><div><h1>Shadow AI &amp; Cloud Discovery report</h1>
<p class="muted">Tenant: $(& $encode $TenantId) ($EnvironmentName) | Started: $(& $encode $Started.ToString('yyyy-MM-dd HH:mm:ss zzz')) | Finished: $(& $encode $Finished.ToString('yyyy-MM-dd HH:mm:ss zzz')) (${durationSeconds}s)</p>
<p class="muted">$(& $encode $catalogBanner)</p>
<p class="muted">$(& $encode $csvBanner)</p>
<p><strong>$(& $encode $statusBanner)</strong> | $(& $encode $scopeBanner)</p></div>
<button type="button" id="theme-toggle" class="secondary">Toggle light / dark</button></header>
<div class="cards">
<div class="card"><span class="number">$($AppRows.Count)</span>Exported app rows</div>
<div class="card"><span class="number">$knownCount</span>Known AI-capable matches</div>
<div class="card"><span class="number">$possibleCount</span>Possible AI matches</div>
<div class="card"><span class="number">$nonMicrosoftAiCount</span>Non-Microsoft AI matches</div>
<div class="card"><span class="number">$unsanctionedAiCount</span>Unsanctioned AI matches</div>
<div class="card"><span class="number">$($UserRows.Count)</span>App-user associations</div>
<div class="card"><span class="number">$($Streams.Count)</span>Discovery streams</div>
</div>
<section class="notice"><h2>How to interpret this report</h2>
<p>Traffic metrics come from Microsoft Defender for Cloud Apps Cloud Discovery streams via Microsoft Graph beta. Totals are aggregated per application and stream for the $PeriodDays-day window, <strong>not per user</strong>; do not attribute full app bandwidth to individual users.</p>
<p>Multiple streams (for example Defender for Endpoint and firewall log uploads) can contain overlapping network traffic. Do not sum traffic across streams without verifying data source boundaries. Transfer byte fields may be blank if a log source does not report volume.</p>
<p>Known AI-capable matches combine the AI product &amp; cloud domain catalog with Defender for Cloud Apps AI categories (<code>generativeAi</code>, <code>aiModelProvider</code>, <code>mcpServer</code>, <code>clientAiApp</code>); possible matches flag AI keywords in app names or domains. Use the <strong>AI scope</strong> filter to focus on <strong>Non-Microsoft AI</strong> and filter out Microsoft 365 / Microsoft AI services such as Copilot.</p></section>
<section><h2>Discovered applications</h2>
<div class="filters">
<label for="search">Search</label><input id="search" type="search" placeholder="App, domain, product, category">
<label for="ai-scope">AI scope</label><select id="ai-scope"><option value="">All exported apps</option><option value="non-ms-ai">Non-Microsoft AI only (exclude M365 / Copilot)</option><option value="unapproved-ai">Unapproved AI only (exclude M365 &amp; Sanctioned)</option><option value="ms-ai">Microsoft / M365 AI only</option></select>
<label for="confidence">AI match</label><select id="confidence"><option value="">All matches</option><option value="all-ai">All AI matches</option><option>Known AI-capable product</option><option>Possible AI product</option><option>No AI match</option></select>
<label for="sanction">Sanction status</label><select id="sanction"><option value="">All statuses</option>$($sanctionOptions -join '')</select>
<label for="stream">Stream</label><select id="stream"><option value="">All streams</option>$($streamOptions -join '')</select>
<button type="button" id="csv">Export visible rows to CSV</button>
<button type="button" id="json" class="secondary">Export visible rows to JSON</button>
<button type="button" id="print" class="secondary">Print / save PDF</button><span id="count" class="muted" role="status" aria-live="polite"></span>
</div>
<div class="scroll"><table id="findings"><thead><tr><th data-sort="0" tabindex="0">App name</th><th data-sort="1" tabindex="0">AI match</th><th data-sort="2" tabindex="0">AI product</th><th data-sort="3" tabindex="0">Sanction status</th><th data-sort="4" data-numeric="true" tabindex="0">Risk</th><th data-sort="5" data-numeric="true" tabindex="0">Users</th><th data-sort="6" data-numeric="true" tabindex="0">Upload</th><th data-sort="7" data-numeric="true" tabindex="0">Download</th><th data-sort="8" data-numeric="true" tabindex="0">Total traffic</th><th data-sort="9" tabindex="0">Category</th><th data-sort="10" tabindex="0">Domains</th><th data-sort="11" tabindex="0">Evidence</th><th data-sort="12" tabindex="0">Stream</th></tr></thead>
<tbody>$($appTableRows -join "`n")</tbody></table></div></section>
<section><h2>Associated users</h2>
<p class="muted">$(& $encode $userHeadingNote)</p>
<div class="filters">
<label for="user-search">Filter users</label><input id="user-search" type="search" placeholder="User, app, or stream">
<label for="user-ai-scope">AI scope</label><select id="user-ai-scope"><option value="">All exported rows</option><option value="non-ms-ai">Non-Microsoft AI only (exclude M365 / Copilot)</option><option value="unapproved-ai">Unapproved AI only (exclude M365 &amp; Sanctioned)</option><option value="ms-ai">Microsoft / M365 AI only</option></select>
<span id="user-count" class="muted" role="status" aria-live="polite"></span>
</div>
<div class="scroll"><table id="users-table"><thead><tr><th data-usort="0" tabindex="0">App name</th><th data-usort="1" tabindex="0">AI match</th><th data-usort="2" tabindex="0">Sanction status</th><th data-usort="3" tabindex="0">User identifier</th><th data-usort="4" tabindex="0">Stream</th><th data-usort="5" tabindex="0">Anonymized</th></tr></thead>
<tbody>$($userTableRows -join "`n")</tbody></table></div></section>
<section class="notice"><h2>Warnings &amp; notes</h2><ul>$($warningItems -join "`n")</ul></section>
<section><h2>Discovery stream coverage</h2><div class="scroll"><table><thead><tr><th>Stream name</th><th>Stream ID</th><th>Log provider</th><th>Last data received</th><th>Discovered apps</th><th>Status</th></tr></thead><tbody>$($streamSummaryRows -join "`n")</tbody></table></div></section>
<footer class="muted">CIAOPS | Shadow AI &amp; Cloud Discovery | Offline report; no external dependencies</footer>
</main>
<script>
const tbody = document.querySelector("#findings tbody");
const rows = [...tbody.querySelectorAll("tr")].filter(row => row.cells.length === 13);
const search = document.getElementById("search");
const aiScope = document.getElementById("ai-scope");
const confidence = document.getElementById("confidence");
const sanction = document.getElementById("sanction");
const stream = document.getElementById("stream");
let sortCol = -1;
let sortAsc = true;

function matchesAiScope(row, scopeValue) {
  if (!scopeValue) return true;
  const isAi = row.dataset.ai === "true";
  const isMsAi = row.dataset.msAi === "true";
  const isSanctioned = row.dataset.sanctioned === "true";
  const isUnsanctioned = row.dataset.unsanctioned === "true";
  if (scopeValue === "non-ms-ai") return isAi && !isMsAi;
  if (scopeValue === "unapproved-ai") return isAi && !isSanctioned && (!isMsAi || isUnsanctioned);
  if (scopeValue === "ms-ai") return isAi && isMsAi;
  return true;
}

function filterRows() {
  const query = search.value.toLowerCase().trim();
  const confVal = confidence.value;
  let visible = 0;
  for (const row of rows) {
    const rowConf = row.cells[1].textContent.trim();
    const matchesConfidence = confVal === "" ||
      (confVal === "all-ai" ? row.dataset.ai === "true" : rowConf === confVal);
    row.hidden = !row.textContent.toLowerCase().includes(query) ||
      !matchesAiScope(row, aiScope.value) ||
      !matchesConfidence ||
      (sanction.value !== "" && row.cells[3].textContent.trim() !== sanction.value) ||
      (stream.value !== "" && row.cells[12].textContent.trim() !== stream.value);
    if (!row.hidden) visible++;
  }
  document.getElementById("count").textContent = visible + " of " + rows.length + " app rows shown";
}

function sortTable(col, isNumeric) {
  sortAsc = sortCol === col ? !sortAsc : true;
  sortCol = col;
  rows.sort((a, b) => {
    if (isNumeric) {
      const leftNum = Number(a.cells[col].dataset.num ?? -1);
      const rightNum = Number(b.cells[col].dataset.num ?? -1);
      return sortAsc ? leftNum - rightNum : rightNum - leftNum;
    }
    const left = a.cells[col].textContent.trim();
    const right = b.cells[col].textContent.trim();
    return sortAsc
      ? left.localeCompare(right, undefined, {numeric: true, sensitivity: "base"})
      : right.localeCompare(left, undefined, {numeric: true, sensitivity: "base"});
  });
  for (const row of rows) tbody.appendChild(row);
  for (const th of document.querySelectorAll("#findings th[data-sort]")) {
    const active = Number(th.dataset.sort) === col;
    th.setAttribute("aria-sort", active ? (sortAsc ? "ascending" : "descending") : "none");
  }
}

for (const th of document.querySelectorAll("#findings th[data-sort]")) {
  const colIndex = Number(th.dataset.sort);
  const isNumeric = th.dataset.numeric === "true";
  th.addEventListener("click", () => sortTable(colIndex, isNumeric));
  th.addEventListener("keydown", event => {
    if (event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      sortTable(colIndex, isNumeric);
    }
  });
}

const userTbody = document.querySelector("#users-table tbody");
const userRows = [...userTbody.querySelectorAll("tr")].filter(row => row.cells.length === 6);
const userSearch = document.getElementById("user-search");
const userAiScope = document.getElementById("user-ai-scope");
let userSortCol = -1;
let userSortAsc = true;

function filterUsers() {
  const query = userSearch.value.toLowerCase().trim();
  let visible = 0;
  for (const row of userRows) {
    row.hidden = !row.textContent.toLowerCase().includes(query) ||
      !matchesAiScope(row, userAiScope.value);
    if (!row.hidden) visible++;
  }
  document.getElementById("user-count").textContent = userRows.length > 0
    ? (visible + " of " + userRows.length + " user rows shown")
    : "";
}

function sortUsers(col) {
  userSortAsc = userSortCol === col ? !userSortAsc : true;
  userSortCol = col;
  userRows.sort((a, b) => {
    const left = a.cells[col].textContent.trim();
    const right = b.cells[col].textContent.trim();
    return userSortAsc
      ? left.localeCompare(right, undefined, {numeric: true, sensitivity: "base"})
      : right.localeCompare(left, undefined, {numeric: true, sensitivity: "base"});
  });
  for (const row of userRows) userTbody.appendChild(row);
}

for (const th of document.querySelectorAll("#users-table th[data-usort]")) {
  const colIndex = Number(th.dataset.usort);
  th.addEventListener("click", () => sortUsers(colIndex));
  th.addEventListener("keydown", event => {
    if (event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      sortUsers(colIndex);
    }
  });
}

document.getElementById("theme-toggle").addEventListener("click", () => {
  const next = document.documentElement.getAttribute("data-theme") === "dark" ? "light" : "dark";
  document.documentElement.setAttribute("data-theme", next);
});

search.addEventListener("input", filterRows);
aiScope.addEventListener("change", () => {
  filterRows();
  userAiScope.value = aiScope.value;
  filterUsers();
});
confidence.addEventListener("change", filterRows);
sanction.addEventListener("change", filterRows);
stream.addEventListener("change", filterRows);
userSearch.addEventListener("input", filterUsers);
userAiScope.addEventListener("change", filterUsers);
document.getElementById("print").addEventListener("click", () => window.print());
document.getElementById("csv").addEventListener("click", () => {
  const tableRows = [document.querySelector("#findings thead tr"), ...rows.filter(row => !row.hidden)];
  const escapeCsv = value => {
    let text = value.trim().replace(/\s+/g, " ");
    if (/^[=+\-@]/.test(text)) text = "'" + text;
    return '"' + text.replace(/"/g, '""') + '"';
  };
  const csv = tableRows.map(row =>
    [...row.cells].map(cell => escapeCsv(cell.textContent)).join(",")
  ).join("\r\n");
  const link = document.createElement("a");
  const blob = new Blob(["\ufeff" + csv], {type: "text/csv;charset=utf-8"});
  link.href = URL.createObjectURL(blob);
  link.download = "shadow-ai-apps-filtered.csv";
  link.click();
  URL.revokeObjectURL(link.href);
});
document.getElementById("json").addEventListener("click", () => {
  const headers = [...document.querySelectorAll("#findings thead th")].map(th => th.textContent.trim());
  const records = rows.filter(row => !row.hidden).map(row => {
    const item = {};
    [...row.cells].forEach((cell, index) => { item[headers[index]] = cell.textContent.trim(); });
    return item;
  });
  const link = document.createElement("a");
  const blob = new Blob([JSON.stringify(records, null, 2)], {type: "application/json;charset=utf-8"});
  link.href = URL.createObjectURL(blob);
  link.download = "shadow-ai-apps-filtered.json";
  link.click();
  URL.revokeObjectURL(link.href);
});
const initialScope = new URLSearchParams(window.location.search).get("aiScope");
if (initialScope && [...aiScope.options].some(opt => opt.value === initialScope)) {
  aiScope.value = initialScope;
  userAiScope.value = initialScope;
}
filterRows();
filterUsers();
</script></body></html>
"@
}

# Orchestrates authentication, Cloud Discovery collection, AI classification, and atomic CSV/HTML publication.
function Invoke-AiShadowReport {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [int]$ReportDays = 30,
        [string]$TargetStreamId,
        [string]$TargetTenantId,
        [string]$GraphEnvironment = 'Global',
        [string]$DestinationDirectory,
        [string]$CatalogFile,
        [switch]$RefreshCatalog,
        [string]$RemoteCatalogUri = 'https://raw.githubusercontent.com/directorcia/Office365/master/ai-apps-catalog.json',
        [bool]$CatalogFileExplicit = $false,
        [switch]$FilterAiOnly,
        [switch]$FilterAiUsersOnly,
        [switch]$OmitUsers,
        [switch]$SkipLaunch,
        [switch]$EmitResult
    )

    # Avoid interactive PromptForChoice crashes in non-interactive Windows PowerShell 5.1 when -Debug is specified.
    if ($DebugPreference -eq 'Inquire' -and -not $PSBoundParameters.ContainsKey('Confirm')) {
        $DebugPreference = 'Continue'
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
    $graphConnected = $false

    try {
        $outputPath = (Resolve-Path -LiteralPath $DestinationDirectory -ErrorAction Stop).ProviderPath
        Write-Debug "Reports will be written to '$outputPath' using Graph environment '$GraphEnvironment' ($graphRoot)."

        $targetDescription = if ($TargetStreamId) {
            "Cloud Discovery stream '$TargetStreamId' ($ReportDays-day lookback, $GraphEnvironment) to '$outputPath'"
        }
        else {
            "All Cloud Discovery streams ($ReportDays-day lookback, $GraphEnvironment) to '$outputPath'"
        }
        if (-not $PSCmdlet.ShouldProcess($targetDescription, 'Connect to Microsoft Graph and export Shadow IT / AI reports')) {
            Write-Debug 'Execution skipped because ShouldProcess returned false.'
            return
        }

        $streamScopeText = if ($TargetStreamId) { "Stream '$TargetStreamId'" } else { 'All available streams' }
        $appScopeText = if ($FilterAiOnly) { 'AI-classified apps only (-AiOnly)' } else { 'All discovered apps' }
        $userScopeText = if ($OmitUsers) {
            'Skipped (-SkipUsers)'
        }
        elseif ($FilterAiOnly -or $FilterAiUsersOnly) {
            'AI-classified apps only'
        }
        else {
            'All exported apps'
        }

        Write-ShadowConsole ''
        Write-ShadowConsole '  ============================================================' -Color Cyan
        Write-ShadowConsole '  SHADOW AI AND CLOUD DISCOVERY REPORT' -Color Cyan
        Write-ShadowConsole '  ============================================================' -Color Cyan
        Write-ShadowConsole '  Read-only Microsoft Graph Cloud Discovery export (beta API).' -Color Gray
        Write-ShadowField -Label 'Graph environment' -Value "$GraphEnvironment ($graphRoot)"
        Write-ShadowField -Label 'Lookback period' -Value "$ReportDays days"
        Write-ShadowField -Label 'Stream scope' -Value $streamScopeText
        Write-ShadowField -Label 'Application filter' -Value $appScopeText
        Write-ShadowField -Label 'User associations' -Value $userScopeText
        Write-ShadowField -Label 'Output directory' -Value $outputPath

        Write-ShadowConsole "`n  [1/4] Loading AI application catalog" -Color Cyan
        if ($RefreshCatalog) {
            Write-ShadowConsole "    Downloading latest AI catalog from $RemoteCatalogUri..." -Color Gray
        }
        $aiCatalog = Initialize-AiShadowCatalog `
            -Path $CatalogFile `
            -RefreshOnline:$RefreshCatalog `
            -Uri $RemoteCatalogUri `
            -PathExplicit $CatalogFileExplicit `
            -WarningList $reportWarnings
        Write-ShadowField -Label 'Catalog version' -Value "v$($aiCatalog.Version) ($($aiCatalog.RuleCount) product rules + $($script:ShadowKnownAiDomains.Count) cloud domains)"
        Write-ShadowField -Label 'Catalog source' -Value $aiCatalog.Source
        Write-Debug "Loaded AI catalog '$($aiCatalog.Source)' version '$($aiCatalog.Version)' with $($aiCatalog.RuleCount) rules."

        Write-ShadowConsole "`n  [2/4] Authenticating with Microsoft Graph" -Color Cyan
        $requiredCommands = @('Connect-MgGraph', 'Invoke-MgGraphRequest', 'Get-MgContext', 'Disconnect-MgGraph')
        $missingCommands = @(
            $requiredCommands | Where-Object { -not (Get-Command $_ -ErrorAction SilentlyContinue) }
        )
        if ($missingCommands.Count -gt 0) {
            throw "Microsoft.Graph.Authentication is required (missing: $($missingCommands -join ', ')). Install it before running this script."
        }

        $requiredScope = 'CloudApp-Discovery.Read.All'
        $existingContext = Get-MgContext
        $existingTenantId = [string](Get-SafePropertyValue -InputObject $existingContext -Name 'TenantId')
        $existingEnvironment = [string](Get-SafePropertyValue -InputObject $existingContext -Name 'Environment')
        $existingScopes = @(Get-SafePropertyValue -InputObject $existingContext -Name 'Scopes')
        $environmentMatches = [string]::IsNullOrWhiteSpace($existingEnvironment) -or
            $existingEnvironment.Equals($GraphEnvironment, [System.StringComparison]::OrdinalIgnoreCase)
        $tenantMatches = [string]::IsNullOrWhiteSpace($TargetTenantId) -or
            $existingTenantId.Equals($TargetTenantId, [System.StringComparison]::OrdinalIgnoreCase)
        $canReuseSession = (-not [string]::IsNullOrWhiteSpace($existingTenantId)) -and
            $environmentMatches -and
            ($existingScopes -contains $requiredScope) -and
            $tenantMatches

        if ($canReuseSession) {
            $context = $existingContext
            Write-ShadowField -Label 'Session status' -Value 'Reusing active Microsoft Graph session' -Color Green
            Write-Debug "Reusing existing Microsoft Graph session for tenant '$existingTenantId' in '$GraphEnvironment'."
        }
        else {
            Write-ShadowConsole "    Signing in to Microsoft Graph (scope: $requiredScope)..." -Color Gray
            Write-Debug "Connecting to Microsoft Graph ($GraphEnvironment) for a $ReportDays-day discovery report."
            $connectParameters = @{
                Scopes      = $requiredScope
                Environment = $GraphEnvironment
                ErrorAction = 'Stop'
                NoWelcome   = $true
            }
            if ($TargetTenantId) {
                $connectParameters.TenantId = $TargetTenantId
            }
            Connect-MgGraph @connectParameters | Out-Null
            $graphConnected = $true
            $context = Get-MgContext
            Write-ShadowField -Label 'Session status' -Value 'Connected to Microsoft Graph' -Color Green
        }

        $activeTenantId = [string](Get-SafePropertyValue -InputObject $context -Name 'TenantId')
        $activeAccount = [string](Get-SafePropertyValue -InputObject $context -Name 'Account')
        if ([string]::IsNullOrWhiteSpace($activeAccount)) {
            $activeAccount = [string](Get-SafePropertyValue -InputObject $context -Name 'ClientId')
        }
        if ($null -eq $context -or [string]::IsNullOrWhiteSpace($activeTenantId)) {
            throw 'Microsoft Graph authentication completed without an active tenant context.'
        }
        Write-ShadowField -Label 'Tenant ID' -Value $activeTenantId
        if (-not [string]::IsNullOrWhiteSpace($activeAccount)) {
            Write-ShadowField -Label 'Authenticated as' -Value $activeAccount
        }
        Write-Debug "Connected to tenant '$activeTenantId' as '$activeAccount'."

        Write-ShadowConsole "`n  [3/4] Collecting Cloud Discovery streams, apps, and users" -Color Cyan
        Write-ShadowConsole '    Querying available Cloud Discovery streams...' -Color Gray
        $baseUri = "$graphRoot/beta/security/dataDiscovery/cloudAppDiscovery/uploadedStreams"
        $streams = @(Get-GraphCollection -Uri $baseUri -AllowedHost $graphHost)
        if ($TargetStreamId) {
            $availableIds = @($streams | ForEach-Object { Get-SafePropertyValue -InputObject $_ -Name 'id' } | Where-Object { $_ })
            $streams = @($streams | Where-Object {
                ([string](Get-SafePropertyValue -InputObject $_ -Name 'id')).Equals($TargetStreamId, [System.StringComparison]::OrdinalIgnoreCase)
            })
            if ($streams.Count -eq 0) {
                Write-Debug "Stream '$TargetStreamId' not found. Available streams ($($availableIds.Count)): $($availableIds -join ', ')"
                throw "Discovery stream '$TargetStreamId' was not found or is not accessible."
            }
        }
        if ($streams.Count -eq 0) {
            throw 'No Cloud Discovery streams were returned. Verify discovery setup and permissions.'
        }
        Write-ShadowField -Label 'Streams selected' -Value $streams.Count
        $previewIndex = 0
        foreach ($previewStream in $streams) {
            $previewIndex++
            $previewStreamId = [string](Get-SafePropertyValue -InputObject $previewStream -Name 'id')
            $previewName = [string](Get-SafePropertyValue -InputObject $previewStream -Name 'displayName')
            $previewProvider = [string](Get-SafePropertyValue -InputObject $previewStream -Name 'logDataProvider')
            $previewLast = [string](Get-SafePropertyValue -InputObject $previewStream -Name 'lastDataReceivedDateTime')
            $previewLabel = if (-not [string]::IsNullOrWhiteSpace($previewName)) { $previewName } else { $previewStreamId }
            $previewProviderPart = if (-not [string]::IsNullOrWhiteSpace($previewProvider)) { " ($previewProvider)" } else { '' }
            $previewLastPart = if (-not [string]::IsNullOrWhiteSpace($previewLast)) { " | Last data: $previewLast" } else { '' }
            Write-ShadowConsole ("      {0}. {1}{2}{3}" -f $previewIndex, $previewLabel, $previewProviderPart, $previewLastPart) -Color Gray
        }
        if ($streams.Count -gt 1) {
            $overlapWarning = 'Streams can contain overlapping traffic; do not sum their totals without checking the data sources.'
            Write-ShadowWarning -Indent 4 -Message $overlapWarning -WarningList $reportWarnings
        }

        $appTemplate = [pscustomobject][ordered]@{
            StreamId                 = ''
            StreamName               = ''
            LogDataProvider          = ''
            LastDataReceivedDateTime = ''
            AnonymizeUserData        = ''
            PeriodDays               = ''
            AppId                    = ''
            AppName                  = ''
            Domains                  = ''
            AiConfidence             = ''
            AiProducts               = ''
            AiEvidence               = ''
            Category                 = ''
            SanctionStatus           = ''
            Tags                     = ''
            RiskScore                = ''
            UploadBytes              = ''
            DownloadBytes            = ''
            TotalBytes               = ''
            TransactionCount         = ''
            UserCount                = ''
            IpAddressCount           = ''
            LastSeenDateTime         = ''
            SupportedTrafficTypes    = ''
        }
        $userTemplate = [pscustomobject][ordered]@{
            StreamId          = ''
            StreamName        = ''
            AnonymizeUserData = ''
            PeriodDays        = ''
            AppId             = ''
            AppName           = ''
            AiConfidence      = ''
            AiProducts        = ''
            Category          = ''
            SanctionStatus    = ''
            RiskScore         = ''
            UserIdentifier    = ''
        }
        $appRows = [System.Collections.Generic.List[object]]::new()
        $userRows = [System.Collections.Generic.List[object]]::new()
        $streamSummaries = [System.Collections.Generic.List[object]]::new()
        $totalDiscoveredApps = 0

        $streamIndex = 0
        foreach ($stream in $streams) {
            $streamIndex++
            $streamStartedUtc = [datetime]::UtcNow
            $streamIdValue = [string](Get-SafePropertyValue -InputObject $stream -Name 'id')
            $streamDisplayName = [string](Get-SafePropertyValue -InputObject $stream -Name 'displayName')
            if ([string]::IsNullOrWhiteSpace($streamIdValue)) {
                throw 'Graph returned a discovery stream without an ID.'
            }
            $providerValue = [string](Get-SafePropertyValue -InputObject $stream -Name 'logDataProvider')
            $streamLabel = if (-not [string]::IsNullOrWhiteSpace($streamDisplayName)) { $streamDisplayName } else { $streamIdValue }
            $providerSuffix = if (-not [string]::IsNullOrWhiteSpace($providerValue)) { " ($providerValue)" } else { '' }

            Write-ShadowConsole "`n    Stream [$streamIndex/$($streams.Count)]: $streamLabel$providerSuffix" -Color Cyan
            Write-ShadowConsole "      Fetching discovered applications ($ReportDays-day window)..." -Color Gray
            Write-Debug "Processing discovery stream '$streamIdValue'."

            $streamPath = [uri]::EscapeDataString($streamIdValue)
            $appsUri = "$baseUri/$streamPath/microsoft.graph.security.aggregatedAppsDetails(period=duration'P${ReportDays}D')"
            $apps = @(Get-GraphCollection -Uri $appsUri -AllowedHost $graphHost)
            $totalDiscoveredApps += $apps.Count
            Write-Debug "Stream '$streamIdValue' contains $($apps.Count) discovered apps."

            $safeStreamId = ConvertTo-SafeCsvText $streamIdValue
            $safeStreamName = ConvertTo-SafeCsvText $streamDisplayName
            $safeProvider = ConvertTo-SafeCsvText $providerValue
            $lastDataReceived = Get-SafePropertyValue -InputObject $stream -Name 'lastDataReceivedDateTime'
            $anonymizeUserData = Get-SafePropertyValue -InputObject $stream -Name 'anonymizeUserData'
            $trafficTypes = @(
                Get-SafePropertyValue -InputObject $stream -Name 'supportedTrafficTypes' |
                    Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }
            )
            $safeTrafficTypes = ConvertTo-SafeCsvText ($trafficTypes -join '; ')
            $entityTypes = @(
                Get-SafePropertyValue -InputObject $stream -Name 'supportedEntityTypes' |
                    Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }
            )
            $streamSupportsUsers = ($entityTypes.Count -eq 0) -or ($entityTypes -contains 'userName')
            if (-not $streamSupportsUsers) {
                Write-Debug "Stream '$streamIdValue' supportedEntityTypes ($($entityTypes -join ', ')) does not include 'userName'; skipping per-app user lookups."
            }

            $streamExportedCount = 0
            $streamKnownAiCount = 0
            $streamPossibleAiCount = 0
            $streamUserCount = 0
            $streamUserFailures = 0
            $pendingUserApps = [System.Collections.Generic.List[object]]::new()

            foreach ($app in $apps) {
                $appIdValue = [string](Get-SafePropertyValue -InputObject $app -Name 'id')
                $appDisplayName = [string](Get-SafePropertyValue -InputObject $app -Name 'displayName')
                if ([string]::IsNullOrWhiteSpace($appIdValue)) {
                    throw "Graph returned an app without an ID in stream '$streamIdValue'."
                }

                $domains = [string[]]@(
                    Get-SafePropertyValue -InputObject $app -Name 'domains' |
                        Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } |
                        ForEach-Object { [string]$_ }
                )
                $rawCategory = [string](Get-SafePropertyValue -InputObject $app -Name 'category')
                $aiClassification = Get-AiAppClassification `
                    -AppName $appDisplayName `
                    -Domains $domains `
                    -Category $rawCategory `
                    -Catalog $aiCatalog

                $isAiMatch = $aiClassification.Confidence -in @('Known AI-capable product', 'Possible AI product')
                if ($FilterAiOnly -and -not $isAiMatch) {
                    continue
                }

                $streamExportedCount++
                if ($aiClassification.Confidence -eq 'Known AI-capable product') {
                    $streamKnownAiCount++
                }
                elseif ($aiClassification.Confidence -eq 'Possible AI product') {
                    $streamPossibleAiCount++
                }

                $rawTags = Get-SafePropertyValue -InputObject $app -Name 'tags'
                $tags = @($rawTags | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
                $status = @($tags | Where-Object { $_ -in @('Sanctioned', 'Unsanctioned', 'Monitored') })
                if ($status.Count -eq 0) {
                    $status = @('Not tagged')
                }

                $safeAppId = ConvertTo-SafeCsvText $appIdValue
                $safeAppName = ConvertTo-SafeCsvText $appDisplayName
                $safeCategory = ConvertTo-SafeCsvText $rawCategory
                $safeSanctionStatus = ConvertTo-SafeCsvText ($status -join '; ')
                $safeAiProducts = ConvertTo-SafeCsvText $aiClassification.Products
                $riskScoreValue = Get-SafePropertyValue -InputObject $app -Name 'riskScore'
                $uploadBytesValue = Get-SafePropertyValue -InputObject $app -Name 'uploadNetworkTrafficInBytes'
                $downloadBytesValue = Get-SafePropertyValue -InputObject $app -Name 'downloadNetworkTrafficInBytes'
                [long]$parsedUpload = 0
                [long]$parsedDownload = 0
                $hasUpload = ($null -ne $uploadBytesValue) -and [long]::TryParse([string]$uploadBytesValue, [ref]$parsedUpload)
                $hasDownload = ($null -ne $downloadBytesValue) -and [long]::TryParse([string]$downloadBytesValue, [ref]$parsedDownload)
                $totalBytesValue = if ($hasUpload -or $hasDownload) {
                    ($parsedUpload * [int]$hasUpload) + ($parsedDownload * [int]$hasDownload)
                }
                else {
                    $null
                }
                $userCountValue = Get-SafePropertyValue -InputObject $app -Name 'userCount'

                $appRows.Add([pscustomobject][ordered]@{
                    StreamId                 = $safeStreamId
                    StreamName               = $safeStreamName
                    LogDataProvider          = $safeProvider
                    LastDataReceivedDateTime = $lastDataReceived
                    AnonymizeUserData        = $anonymizeUserData
                    PeriodDays               = $ReportDays
                    AppId                    = $safeAppId
                    AppName                  = $safeAppName
                    Domains                  = (ConvertTo-SafeCsvText ($domains -join '; '))
                    AiConfidence             = $aiClassification.Confidence
                    AiProducts               = $safeAiProducts
                    AiEvidence               = (ConvertTo-SafeCsvText $aiClassification.Evidence)
                    Category                 = $safeCategory
                    SanctionStatus           = $safeSanctionStatus
                    Tags                     = (ConvertTo-SafeCsvText ($tags -join '; '))
                    RiskScore                = $riskScoreValue
                    UploadBytes              = $uploadBytesValue
                    DownloadBytes            = $downloadBytesValue
                    TotalBytes               = $totalBytesValue
                    TransactionCount         = (Get-SafePropertyValue -InputObject $app -Name 'transactionCount')
                    UserCount                = $userCountValue
                    IpAddressCount           = (Get-SafePropertyValue -InputObject $app -Name 'ipAddressCount')
                    LastSeenDateTime         = (Get-SafePropertyValue -InputObject $app -Name 'lastSeenDateTime')
                    SupportedTrafficTypes    = $safeTrafficTypes
                })

                if ($OmitUsers -or -not $streamSupportsUsers) {
                    continue
                }
                if ($FilterAiUsersOnly -and -not $isAiMatch) {
                    continue
                }
                [long]$parsedUserCount = 0
                if ($null -ne $userCountValue -and
                    [long]::TryParse([string]$userCountValue, [ref]$parsedUserCount) -and
                    $parsedUserCount -le 0) {
                    Write-Debug "Skipping user lookup for app '$appIdValue' in stream '$streamIdValue' because UserCount is $parsedUserCount."
                    continue
                }

                $pendingUserApps.Add([pscustomobject]@{
                    AppId          = $appIdValue
                    AppDisplayName = $appDisplayName
                    SafeAppId      = $safeAppId
                    SafeAppName    = $safeAppName
                    AiConfidence   = $aiClassification.Confidence
                    SafeAiProducts = $safeAiProducts
                    SafeCategory   = $safeCategory
                    SafeSanction   = $safeSanctionStatus
                    RiskScore      = $riskScoreValue
                })
            }

            Write-ShadowField -Indent 6 -Label 'Apps discovered' -Value (
                '{0} total | {1} exported | {2} AI matches ({3} known, {4} possible)' -f
                $apps.Count,
                $streamExportedCount,
                ($streamKnownAiCount + $streamPossibleAiCount),
                $streamKnownAiCount,
                $streamPossibleAiCount
            )

            if ($OmitUsers) {
                Write-ShadowField -Indent 6 -Label 'User associations' -Value 'Skipped (-SkipUsers)'
            }
            elseif (-not $streamSupportsUsers) {
                Write-ShadowField -Indent 6 -Label 'User associations' -Value 'Not exposed by this stream'
            }
            elseif ($pendingUserApps.Count -eq 0) {
                Write-ShadowField -Indent 6 -Label 'User associations' -Value '0 apps require user lookup'
            }
            else {
                $tipSuffix = if (-not $FilterAiOnly -and -not $FilterAiUsersOnly -and $pendingUserApps.Count -gt 30) {
                    ' (tip: use -AiUsersOnly or -AiOnly to query AI apps only)'
                }
                else {
                    ''
                }
                Write-ShadowField -Indent 6 -Label 'Querying app users' -Value "$($pendingUserApps.Count) app(s) with active users$tipSuffix"

                $lastProgressUtc = [datetime]::UtcNow
                $userAppIndex = 0
                foreach ($targetApp in $pendingUserApps) {
                    $userAppIndex++
                    $appPath = [uri]::EscapeDataString($targetApp.AppId)
                    Write-Debug "Retrieving users for app '$($targetApp.AppId)' in stream '$streamIdValue'."
                    try {
                        foreach ($user in @(Get-GraphCollection -Uri "$appsUri/$appPath/users" -AllowedHost $graphHost)) {
                            $streamUserCount++
                            $userRows.Add([pscustomobject][ordered]@{
                                StreamId          = $safeStreamId
                                StreamName        = $safeStreamName
                                AnonymizeUserData = $anonymizeUserData
                                PeriodDays        = $ReportDays
                                AppId             = $targetApp.SafeAppId
                                AppName           = $targetApp.SafeAppName
                                AiConfidence      = $targetApp.AiConfidence
                                AiProducts        = $targetApp.SafeAiProducts
                                Category          = $targetApp.SafeCategory
                                SanctionStatus    = $targetApp.SafeSanction
                                RiskScore         = $targetApp.RiskScore
                                UserIdentifier    = (ConvertTo-SafeCsvText (Get-SafePropertyValue -InputObject $user -Name 'userIdentifier'))
                            })
                        }
                    }
                    catch {
                        $errStatus = Get-GraphErrorStatusCode -ErrorRecord $_
                        if ($errStatus -in @(401, 403)) {
                            throw
                        }
                        $streamUserFailures++
                        $userWarn = "User lookup failed for app '$($targetApp.AppDisplayName)' ($($targetApp.AppId)) in stream '$streamLabel': $($_.Exception.Message)"
                        Write-ShadowWarning -Indent 8 -Message $userWarn -WarningList $reportWarnings
                    }

                    $nowUtc = [datetime]::UtcNow
                    $isMilestone = ($userAppIndex % 25 -eq 0) -or (($nowUtc - $lastProgressUtc).TotalSeconds -ge 8)
                    if ($isMilestone -and $userAppIndex -lt $pendingUserApps.Count) {
                        $pct = [int][Math]::Round(($userAppIndex / $pendingUserApps.Count) * 100)
                        Write-ShadowConsole (
                            '        Progress [{0}/{1}] ({2}%) - {3} user association(s) collected...' -f
                            $userAppIndex,
                            $pendingUserApps.Count,
                            $pct,
                            $streamUserCount
                        ) -Color Gray
                        $lastProgressUtc = $nowUtc
                    }
                }
            }

            $streamStatus = if ($OmitUsers) {
                'Scanned (user lookup skipped)'
            }
            elseif (-not $streamSupportsUsers) {
                'Scanned (stream does not expose userName entities)'
            }
            elseif ($streamUserFailures -gt 0) {
                "Scanned with $streamUserFailures user lookup warning(s)"
            }
            else {
                'Scanned'
            }
            $streamSummaries.Add([pscustomobject]@{
                StreamName       = $streamLabel
                StreamId         = $streamIdValue
                Provider         = $providerValue
                LastDataReceived = [string]$lastDataReceived
                DiscoveredApps   = $apps.Count
                Status           = $streamStatus
            })

            $streamElapsed = [Math]::Max(0, [Math]::Round(([datetime]::UtcNow - $streamStartedUtc).TotalSeconds, 1))
            Write-ShadowField -Indent 6 -Label "Stream [$streamIndex/$($streams.Count)] complete" -Value (
                "{0} exported app(s) | {1} user association(s) ({2}s)" -f
                $streamExportedCount,
                $streamUserCount,
                $streamElapsed
            ) -Color Green
        }

        Write-ShadowConsole "`n  [4/4] Writing CSV and HTML reports" -Color Cyan
        $stamp = Get-Date -Format 'yyyyMMdd-HHmmss-fff'
        $appFile = Join-Path $outputPath "shadow-it-apps-$stamp.csv"
        $userFile = Join-Path $outputPath "shadow-it-users-$stamp.csv"
        $htmlFile = Join-Path $outputPath "shadow-it-report-$stamp.html"

        $stagedAppFile = "$appFile.$([guid]::NewGuid().ToString('N')).tmp"
        $stagedUserFile = "$userFile.$([guid]::NewGuid().ToString('N')).tmp"
        $stagedHtmlFile = "$htmlFile.$([guid]::NewGuid().ToString('N')).tmp"
        $stagedFiles.Add($stagedAppFile)
        $stagedFiles.Add($stagedUserFile)
        $stagedFiles.Add($stagedHtmlFile)

        Write-Debug "Exporting $($appRows.Count) app rows, $($userRows.Count) user rows, and HTML summary."
        Export-ReportCsv -Rows $appRows.ToArray() -Template $appTemplate -Path $stagedAppFile
        Export-ReportCsv -Rows $userRows.ToArray() -Template $userTemplate -Path $stagedUserFile

        $finished = Get-Date
        $htmlContent = ConvertTo-ShadowReportHtml `
            -AppRows $appRows.ToArray() `
            -UserRows $userRows.ToArray() `
            -Streams $streamSummaries.ToArray() `
            -Warnings $reportWarnings.ToArray() `
            -Catalog $aiCatalog `
            -TenantId $activeTenantId `
            -EnvironmentName $GraphEnvironment `
            -PeriodDays $ReportDays `
            -AiOnlyFilter $FilterAiOnly.IsPresent `
            -UsersSkipped $OmitUsers.IsPresent `
            -AppsCsvLeaf (Split-Path -Leaf $appFile) `
            -UsersCsvLeaf (Split-Path -Leaf $userFile) `
            -Started $started `
            -Finished $finished
        [System.IO.File]::WriteAllText($stagedHtmlFile, $htmlContent, [System.Text.UTF8Encoding]::new($true))

        Publish-StagedFile -StagedPath $stagedAppFile -DestinationPath $appFile
        $stagedFiles.Remove($stagedAppFile) | Out-Null
        $publishedFiles.Add($appFile)

        Publish-StagedFile -StagedPath $stagedUserFile -DestinationPath $userFile
        $stagedFiles.Remove($stagedUserFile) | Out-Null
        $publishedFiles.Add($userFile)

        Publish-StagedFile -StagedPath $stagedHtmlFile -DestinationPath $htmlFile
        $stagedFiles.Remove($stagedHtmlFile) | Out-Null
        $publishedFiles.Add($htmlFile)
        $reportPublished = $true

        $knownAiCount = @($appRows | Where-Object { $_.AiConfidence -eq 'Known AI-capable product' }).Count
        $possibleAiCount = @($appRows | Where-Object { $_.AiConfidence -eq 'Possible AI product' }).Count
        $unsanctionedAiCount = @(
            $appRows | Where-Object {
                $_.AiConfidence -in @('Known AI-capable product', 'Possible AI product') -and
                ([string]$_.SanctionStatus) -match '\bUnsanctioned\b'
            }
        ).Count

        $productCounts = @{}
        foreach ($row in $appRows) {
            if ($row.AiConfidence -ne 'Known AI-capable product') {
                continue
            }
            $rawProd = [string]$row.AiProducts
            foreach ($prodName in @($rawProd -split ';' | ForEach-Object { $_.Trim().TrimStart("'") } | Where-Object { $_ })) {
                if ($productCounts.ContainsKey($prodName)) {
                    $productCounts[$prodName] = [int]$productCounts[$prodName] + 1
                }
                else {
                    $productCounts[$prodName] = 1
                }
            }
        }
        if ($productCounts.Count -gt 0) {
            Write-ShadowConsole "`n    Detected AI products (app rows):" -Color Cyan
            $topProducts = @(
                $productCounts.GetEnumerator() |
                    Sort-Object -Property @{ Expression = { -$_.Value } }, Name |
                    Select-Object -First 10
            )
            foreach ($entry in $topProducts) {
                Write-ShadowConsole ('      - {0,-28} : {1}' -f $entry.Key, $entry.Value) -Color Gray
            }
        }

        $durationSec = [Math]::Max(0, [Math]::Round(($finished - $started).TotalSeconds, 1))
        Write-ShadowConsole "`n    Report summary:" -Color Cyan
        Write-ShadowField -Indent 6 -Label 'Streams processed' -Value $streams.Count
        Write-ShadowField -Indent 6 -Label 'Total discovered apps' -Value $totalDiscoveredApps
        Write-ShadowField -Indent 6 -Label 'Exported app rows' -Value $appRows.Count -Color Green
        Write-ShadowField -Indent 6 -Label 'Known AI-capable apps' -Value $knownAiCount -Color $(if ($knownAiCount -gt 0) { [System.ConsoleColor]::Green } else { [System.ConsoleColor]::Gray })
        Write-ShadowField -Indent 6 -Label 'Possible AI apps' -Value $possibleAiCount -Color $(if ($possibleAiCount -gt 0) { [System.ConsoleColor]::Yellow } else { [System.ConsoleColor]::Gray })
        Write-ShadowField -Indent 6 -Label 'Unsanctioned AI apps' -Value $unsanctionedAiCount -Color $(if ($unsanctionedAiCount -gt 0) { [System.ConsoleColor]::Yellow } else { [System.ConsoleColor]::Green })
        Write-ShadowField -Indent 6 -Label 'App-user associations' -Value $userRows.Count
        Write-ShadowField -Indent 6 -Label 'Operational warnings' -Value $reportWarnings.Count -Color $(if ($reportWarnings.Count -gt 0) { [System.ConsoleColor]::Yellow } else { [System.ConsoleColor]::Green })
        Write-ShadowField -Indent 6 -Label 'Elapsed time' -Value "${durationSec}s"

        Write-ShadowConsole "`n    Saved report files:" -Color Cyan
        Write-ShadowField -Indent 6 -Label 'Apps CSV' -Value $appFile -Color Green
        Write-ShadowField -Indent 6 -Label 'Users CSV' -Value $userFile -Color Green
        Write-ShadowField -Indent 6 -Label 'HTML report' -Value $htmlFile -Color Green

        if (-not $SkipLaunch) {
            Write-ShadowConsole "`n  Opening HTML report in your default browser..." -Color Cyan
            try {
                Start-Process -FilePath $htmlFile -ErrorAction Stop | Out-Null
            }
            catch {
                $launchWarn = "HTML report saved to '$htmlFile', but automatic browser launch failed: $($_.Exception.Message)"
                Write-ShadowWarning -Indent 2 -Message $launchWarn -WarningList $reportWarnings
            }
        }

        Write-ShadowConsole '  Note: Traffic totals are per app and stream (not per user); review stream overlap notes in the HTML report.' -Color Gray
        Write-ShadowConsole "  Report complete.`n" -Color Cyan

        if ($EmitResult) {
            return [pscustomobject]@{
                AppReportPath         = $appFile
                UserReportPath        = $userFile
                HtmlReportPath        = $htmlFile
                TenantId              = $activeTenantId
                Environment           = $GraphEnvironment
                PeriodDays            = $ReportDays
                StreamCount           = $streams.Count
                TotalDiscoveredApps   = $totalDiscoveredApps
                ExportedAppCount      = $appRows.Count
                KnownAiAppCount       = $knownAiCount
                PossibleAiAppCount    = $possibleAiCount
                UnsanctionedAiCount   = $unsanctionedAiCount
                UserAssociationCount  = $userRows.Count
                CatalogVersion        = $aiCatalog.Version
                CatalogSource         = $aiCatalog.Source
                Warnings              = $reportWarnings.ToArray()
            }
        }
    }
    catch {
        Write-ShadowConsole "`n  [ERROR] Shadow IT / AI report failed: $($_.Exception.Message)`n" -Color Red
        throw "Shadow IT report failed: $($_.Exception.Message)"
    }
    finally {
        if ($graphConnected) {
            try {
                Disconnect-MgGraph -ErrorAction Stop | Out-Null
            }
            catch {
                Write-ShadowWarning -Indent 2 -Message "Unable to disconnect from Microsoft Graph: $($_.Exception.Message)"
            }
        }
        if (-not $reportPublished) {
            foreach ($publishedFile in $publishedFiles) {
                if (Test-Path -LiteralPath $publishedFile) {
                    Write-Debug "Rolling back incomplete report file '$publishedFile'."
                    Remove-Item -LiteralPath $publishedFile -Force -ErrorAction SilentlyContinue
                }
            }
        }
        foreach ($stagedFile in $stagedFiles) {
            if (Test-Path -LiteralPath $stagedFile) {
                Write-Debug "Removing incomplete report file '$stagedFile'."
                Remove-Item -LiteralPath $stagedFile -Force -ErrorAction SilentlyContinue
            }
        }
    }
}

if ($MyInvocation.InvocationName -ne '.') {
    if ($DebugPreference -eq 'Inquire' -and -not $PSBoundParameters.ContainsKey('Confirm')) {
        $DebugPreference = 'Continue'
    }
    $invokeParams = @{
        ReportDays           = $Days
        TargetStreamId       = $StreamId
        TargetTenantId       = $TenantId
        GraphEnvironment     = $Environment
        DestinationDirectory = $OutputDirectory
        CatalogFile          = $CatalogPath
        RefreshCatalog       = $UpdateCatalog
        RemoteCatalogUri     = $CatalogUri
        CatalogFileExplicit  = $script:ShadowCatalogPathExplicit
        FilterAiOnly         = $AiOnly
        FilterAiUsersOnly    = $AiUsersOnly
        OmitUsers            = $SkipUsers
        SkipLaunch           = $NoLaunch
        EmitResult           = $PassThru
    }
    Invoke-AiShadowReport @invokeParams
}
