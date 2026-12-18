<#
.SYNOPSIS
    Inventories locally detectable AI applications and extensions on Windows.
.DESCRIPTION
    Reads uninstall registrations, Store packages, running processes, common portable
    locations, browser extension manifests and Visual Studio Code extensions.
    Saves a self-contained HTML report and opens it in the default browser.
    No software is installed, no user hives are mounted, and no data is uploaded.
    Detection is evidence-based, not a guarantee that every AI feature is found.
    Administrator access is optional; when not elevated, instructions for a
    broader scan are shown in the console and saved in the report.
.PARAMETER OutputPath
    HTML destination. Defaults to a timestamped report in the current directory.
.PARAMETER NoLaunch
    Saves the report without opening the browser.
.PARAMETER Elevate
    Requests Windows elevation before scanning. If consent is declined, the script
    reports the result without beginning an unelevated scan.
.PARAMETER CatalogPath
    Path to a JSON catalog file (`ai-apps-catalog.json` next to the script by default).
    Entries are merged with the built-in offline catalog; if missing or unreadable,
    the built-in catalog is used as a fallback.
.PARAMETER UpdateCatalog
    Downloads the latest JSON catalog from CatalogUri before scanning, saves it to
    CatalogPath when writable, and falls back to local/built-in rules if offline.
.PARAMETER CatalogUri
    HTTPS URL used by -UpdateCatalog to fetch the latest catalog JSON.
.PARAMETER PassThru
    Emits a structured summary object containing the report path, counts, and findings.
.PARAMETER NoBrowser
    Alias of -NoLaunch. Saves the report without opening the browser.
.EXAMPLE
    .\ai-apps-report.ps1
.EXAMPLE
    .\ai-apps-report.ps1 -UpdateCatalog
.EXAMPLE
    .\ai-apps-report.ps1 -CatalogPath C:\Config\custom-ai-catalog.json -OutputPath C:\Reports\AI-inventory.html -NoLaunch
.EXAMPLE
    .\ai-apps-report.ps1 -Elevate
.LINK
    https://github.com/directorcia/Office365/wiki/Windows-AI-Application-Inventory
.NOTES
    CIAOPS - Provided as is, without warranty.
    Source - https://github.com/directorcia/Office365/blob/master/ai-apps-report.ps1
    Documentation - https://github.com/directorcia/Office365/wiki/Windows-AI-Application-Inventory
    Version - 1.1 (2026-12-19)
    Windows PowerShell 5.1 or PowerShell 7 on Windows. No additional modules required.
    Run elevated for broader coverage of other users and Store packages.
#>

#Requires -Version 5.1
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Interactive console inventory tool; coloured host output is the intended user interface.')]
[CmdletBinding()]
param(
    [string]$OutputPath = (Join-Path (Get-Location) ("AI-apps-{0}.html" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))),
    [Alias('NoBrowser')]
    [switch]$NoLaunch,
    [switch]$Elevate,
    [string]$CatalogPath = (Join-Path $PSScriptRoot 'ai-apps-catalog.json'),
    [switch]$UpdateCatalog,
    [string]$CatalogUri = 'https://raw.githubusercontent.com/directorcia/Office365/master/ai-apps-catalog.json',
    [switch]$PassThru
)

Set-StrictMode -Version 3.0
$script:AiReportVersion = '1.1'

$script:AiScriptPath = $PSCommandPath
$script:AiCatalogPathExplicit = $PSBoundParameters.ContainsKey('CatalogPath')
$script:AiBuiltInCatalogVersion = '2026.11.30-builtin'
$script:AiDefaultCliTools = @('ollama', 'aider', 'claude', 'codex', 'gemini', 'gpt4all', 'lmstudio', 'goose', 'open-webui', 'llama-cli', 'koboldcpp')
$script:AiDefaultKeywordPattern = '(?i)\b(?:artificial intelligence|generative ai|chatgpt|openai|anthropic|large language model|llm|gpt[- ]?[345](?:\b|[.])|ai[- ](?:assistant|chat|writer|powered|search|agent|model)|powered by ai)\b'
$script:AiBuiltInProducts = @(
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
$script:AiProductCatalog = @($script:AiBuiltInProducts)
$script:AiCliTools = @($script:AiDefaultCliTools)
$script:AiKeywordPattern = $script:AiDefaultKeywordPattern
$script:AiCatalogMeta = [pscustomobject]@{
    Version = $script:AiBuiltInCatalogVersion
    Source = 'Built-in offline catalog'
    RuleCount = $script:AiProductCatalog.Count
}

function Reset-AiCatalog {
    [CmdletBinding(SupportsShouldProcess)]
    param()

    if (-not $PSCmdlet.ShouldProcess('AI detection catalog', 'Reset to built-in rules')) { return }
    $script:AiProductCatalog = @($script:AiBuiltInProducts)
    $script:AiCliTools = @($script:AiDefaultCliTools)
    $script:AiKeywordPattern = $script:AiDefaultKeywordPattern
    $script:AiCatalogMeta = [pscustomobject]@{
        Version = $script:AiBuiltInCatalogVersion
        Source = 'Built-in offline catalog'
        RuleCount = $script:AiProductCatalog.Count
    }
}

function Merge-AiCatalogData {
    param($State, $Parsed, [string]$SourceLabel)
    if ($null -eq $Parsed) { throw "Catalog data from '$SourceLabel' is empty." }

    $merged = New-Object 'System.Collections.Generic.List[object]'
    $indexByProduct = @{}
    foreach ($item in $script:AiBuiltInProducts) {
        $indexByProduct[$item.Product.ToLowerInvariant()] = $merged.Count
        $merged.Add(@{ Product = [string]$item.Product; Pattern = [string]$item.Pattern })
    }

    $products = $Parsed['products']
    if ($null -eq $products) { throw "Catalog '$SourceLabel' does not contain a 'products' array." }
    foreach ($rawEntry in $products) {
        $product = [string]$rawEntry['product']
        if (-not $product) { $product = [string]$rawEntry['Product'] }
        $pattern = [string]$rawEntry['pattern']
        if (-not $pattern) { $pattern = [string]$rawEntry['Pattern'] }
        if (-not $product -or -not $pattern) {
            if ($State) { Add-AiScanWarning -State $State -Source "Catalog ($SourceLabel)" -Message 'Skipped catalog entry with missing product or pattern.' }
            continue
        }
        try {
            $null = [regex]::new($pattern)
        }
        catch {
            if ($State) { Add-AiScanWarning -State $State -Source "Catalog ($SourceLabel)" -Message "Invalid regex for '$product': $($_.Exception.Message)" }
            continue
        }
        $normKey = $product.ToLowerInvariant()
        if ($indexByProduct.ContainsKey($normKey)) {
            $merged[$indexByProduct[$normKey]] = @{ Product = $product; Pattern = $pattern }
        }
        else {
            $indexByProduct[$normKey] = $merged.Count
            $merged.Add(@{ Product = $product; Pattern = $pattern })
        }
    }

    $cliSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $cliList = New-Object 'System.Collections.Generic.List[string]'
    foreach ($tool in $script:AiDefaultCliTools) {
        if ($cliSet.Add($tool)) { $cliList.Add($tool) }
    }
    if ($Parsed['cliTools']) {
        foreach ($tool in $Parsed['cliTools']) {
            $toolName = ([string]$tool).Trim()
            if ($toolName -and $cliSet.Add($toolName)) { $cliList.Add($toolName) }
        }
    }

    $keywordRegex = $script:AiDefaultKeywordPattern
    if ($Parsed['keywordPattern']) {
        $candidateRegex = [string]$Parsed['keywordPattern']
        try {
            $null = [regex]::new($candidateRegex)
            $keywordRegex = $candidateRegex
        }
        catch {
            if ($State) { Add-AiScanWarning -State $State -Source "Catalog ($SourceLabel)" -Message "Invalid keywordPattern regex; keeping built-in pattern: $($_.Exception.Message)" }
        }
    }

    $version = [string]$Parsed['version']
    if (-not $version) { $version = 'custom' }

    $script:AiProductCatalog = $merged.ToArray()
    $script:AiCliTools = $cliList.ToArray()
    $script:AiKeywordPattern = $keywordRegex
    $script:AiCatalogMeta = [pscustomobject]@{
        Version = $version
        Source = $SourceLabel
        RuleCount = $script:AiProductCatalog.Count
    }
}

function Invoke-AiCatalogDownload {
    param([string]$Uri)
    if ($Uri -notmatch '^https://') {
        throw "CatalogUri must use HTTPS: '$Uri'"
    }
    # Enable TLS 1.2 for this download only (Windows PowerShell 5.1 may default to older protocols), then restore.
    $previousProtocol = $null
    try {
        $previousProtocol = [Net.ServicePointManager]::SecurityProtocol
        [Net.ServicePointManager]::SecurityProtocol = $previousProtocol -bor [Net.SecurityProtocolType]::Tls12
    }
    catch {
        $previousProtocol = $null
    }
    try {
        $requestParams = @{
            Uri = $Uri
            UseBasicParsing = $true
            TimeoutSec = 15
            ErrorAction = 'Stop'
        }
        $response = Invoke-WebRequest @requestParams
        return [string]$response.Content
    }
    finally {
        if ($null -ne $previousProtocol) {
            try { [Net.ServicePointManager]::SecurityProtocol = $previousProtocol } catch { $null = $_ }
        }
    }
}

function Initialize-AiCatalog {
    param(
        $State,
        [string]$Path = $CatalogPath,
        [switch]$RefreshOnline,
        [string]$Uri = $CatalogUri,
        [bool]$PathExplicit = $false
    )
    Reset-AiCatalog

    if ($RefreshOnline) {
        try {
            $rawRemote = Invoke-AiCatalogDownload -Uri $Uri
            $parsedRemote = ConvertFrom-AiJson -Json $rawRemote
            Merge-AiCatalogData -State $State -Parsed $parsedRemote -SourceLabel "Updated online ($Uri)"
            if ($Path) {
                try {
                    $resolvedSave = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
                    $saveParent = Split-Path -Parent $resolvedSave
                    if ($saveParent -and -not (Test-Path -LiteralPath $saveParent -ErrorAction Stop)) {
                        New-Item -ItemType Directory -Path $saveParent -Force -ErrorAction Stop | Out-Null
                    }
                    [IO.File]::WriteAllText($resolvedSave, $rawRemote, (New-Object System.Text.UTF8Encoding($false)))
                    $script:AiCatalogMeta.Source = "Updated online & cached ($resolvedSave)"
                }
                catch {
                    if ($State) { Add-AiScanWarning -State $State -Source 'Catalog cache' -Message "Downloaded catalog applied in memory, but could not save to '$Path': $($_.Exception.Message)" }
                }
            }
            if ($State) { $State.Coverage.Add([pscustomobject]@{ Source = "AI catalog: $($script:AiCatalogMeta.Source)"; Status = "Loaded v$($script:AiCatalogMeta.Version) ($($script:AiCatalogMeta.RuleCount) rules)" }) }
            return $script:AiCatalogMeta
        }
        catch {
            if ($State) { Add-AiScanWarning -State $State -Source 'Catalog update' -Message "Could not download catalog from '$Uri'; falling back to local/built-in catalog: $($_.Exception.Message)" }
        }
    }

    if ($Path) {
        $resolvedLocal = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
        if (Test-Path -LiteralPath $resolvedLocal -PathType Leaf -ErrorAction SilentlyContinue) {
            try {
                $rawLocal = Read-AiTextFile -Path $resolvedLocal
                $parsedLocal = ConvertFrom-AiJson -Json $rawLocal
                Merge-AiCatalogData -State $State -Parsed $parsedLocal -SourceLabel "Local JSON ($resolvedLocal)"
                if ($State) { $State.Coverage.Add([pscustomobject]@{ Source = "AI catalog: $resolvedLocal"; Status = "Loaded v$($script:AiCatalogMeta.Version) ($($script:AiCatalogMeta.RuleCount) rules)" }) }
                return $script:AiCatalogMeta
            }
            catch {
                if ($State) { Add-AiScanWarning -State $State -Source 'Catalog file' -Message "Failed to load '$resolvedLocal'; using built-in catalog: $($_.Exception.Message)" }
            }
        }
        elseif ($PathExplicit -and $State) {
            Add-AiScanWarning -State $State -Source 'Catalog file' -Message "Specified CatalogPath '$resolvedLocal' was not found; using built-in catalog."
        }
    }

    if ($State) {
        $State.Coverage.Add([pscustomobject]@{ Source = 'AI catalog: Built-in offline catalog'; Status = "Loaded v$($script:AiCatalogMeta.Version) ($($script:AiCatalogMeta.RuleCount) rules)" })
    }
    return $script:AiCatalogMeta
}

function Get-AiMatch {
    param([string]$Name, [string]$Description = '', [string]$Identifier = '')

    foreach ($entry in $script:AiProductCatalog) {
        if ($Name -match $entry.Pattern -or ($Identifier -and $Identifier -match $entry.Pattern)) {
            return [pscustomobject]@{
                Confidence = 'Known AI-capable product'
                Evidence = "Name or identifier matches catalog: $($entry.Product)"
            }
        }
    }
    if ("$Name $Description" -match $script:AiKeywordPattern) {
        return [pscustomobject]@{
            Confidence = 'Possible AI product'
            Evidence = "AI keyword in name or description: $($Matches[0])"
        }
    }
}

function Add-AiFinding {
    param($State, [string]$Name, [string]$Description, [string]$Version,
        [string]$Kind, [string]$User, [string]$Source, [string]$Location,
        [string]$Id = '', [string]$Status = 'Detected; usage unknown')

    $match = Get-AiMatch -Name $Name -Description $Description -Identifier $Id
    if ($null -eq $match) { return }
    $key = "$Kind|$User|$Source|$Location|$Id|$Name|$Version"
    if (-not $State.Keys.Add($key)) { return }
    $State.Findings.Add([pscustomobject]@{
        Name = $Name; Version = $Version; Kind = $Kind; User = $User
        Source = $Source; Location = $Location; Id = $Id; Status = $Status
        Confidence = $match.Confidence; Evidence = $match.Evidence
    })
}

function Add-AiScanWarning {
    param($State, [string]$Source, [string]$Message)
    $State.Warnings.Add([pscustomobject]@{ Source = $Source; Message = $Message })
    Write-Warning ("{0}: {1}" -f $Source, $Message)
}

function Test-AiIsElevated {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function ConvertTo-AiPowerShellLiteral {
    param([string]$Value)
    return "'" + $Value.Replace("'", "''") + "'"
}

function Invoke-AiElevation {
    param(
        [string]$ScriptPath,
        [string]$ReportPath,
        [switch]$SkipLaunch,
        [switch]$EmitResult,
        [string]$CustomCatalogPath = '',
        [switch]$RefreshCatalog,
        [string]$CustomCatalogUri = ''
    )

    $command = "& $(ConvertTo-AiPowerShellLiteral -Value $ScriptPath) -OutputPath $(ConvertTo-AiPowerShellLiteral -Value $ReportPath)"
    if ($CustomCatalogPath) { $command += " -CatalogPath $(ConvertTo-AiPowerShellLiteral -Value $CustomCatalogPath)" }
    if ($RefreshCatalog) { $command += ' -UpdateCatalog' }
    if ($CustomCatalogUri) { $command += " -CatalogUri $(ConvertTo-AiPowerShellLiteral -Value $CustomCatalogUri)" }
    if ($SkipLaunch) { $command += ' -NoLaunch' }
    if ($EmitResult) { $command += ' -PassThru' }
    $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($command))
    $powerShellPath = (Get-Process -Id $PID -ErrorAction Stop).Path
    try {
        Start-Process -FilePath $powerShellPath -Verb RunAs -ArgumentList @(
            '-NoLogo',
            '-NoProfile',
            '-EncodedCommand',
            $encoded
        ) -ErrorAction Stop | Out-Null
    }
    catch {
        throw "Administrator elevation was not approved or could not be started: $($_.Exception.Message)"
    }
}

function Get-AiElevationGuidance {
    param(
        [bool]$Elevated,
        [string]$ScriptPath,
        [string]$ReportPath,
        [switch]$SkipLaunch,
        [string]$CustomCatalogPath = '',
        [switch]$RefreshCatalog,
        [string]$CustomCatalogUri = ''
    )
    if ($Elevated) { return }

    $folderExpression = "(Join-Path $(ConvertTo-AiPowerShellLiteral -Value (Split-Path -Parent $ReportPath)) ('AI-apps-admin-{0}.html' -f (Get-Date -Format 'yyyyMMdd-HHmmss')))"
    $scriptLiteral = ConvertTo-AiPowerShellLiteral -Value $ScriptPath
    $extraArgs = ''
    if ($CustomCatalogPath) { $extraArgs += " -CatalogPath $(ConvertTo-AiPowerShellLiteral -Value $CustomCatalogPath)" }
    if ($RefreshCatalog) { $extraArgs += ' -UpdateCatalog' }
    if ($CustomCatalogUri) { $extraArgs += " -CatalogUri $(ConvertTo-AiPowerShellLiteral -Value $CustomCatalogUri)" }
    if ($SkipLaunch) { $extraArgs += ' -NoLaunch' }
    $command = "& $scriptLiteral -OutputPath $folderExpression$extraArgs"
    $elevateCommand = "& $scriptLiteral -OutputPath $folderExpression -Elevate$extraArgs"
    @"
Not elevated: other-user files and all-user Store packages may be inaccessible.
Administrator access is optional. Choose either option for broader coverage:
  Option A - Request elevation from this session:
     $elevateCommand
  Option B - Open Start, search for PowerShell, choose Run as administrator,
             approve the Windows prompt, then run:
     $command
This creates a separate timestamped report in the same output folder.
"@
}

function Invoke-AiSource {
    param($State, [string]$Source, [scriptblock]$Action)
    Write-Progress -Id 1 -Activity 'Scanning AI applications and extensions' -Status $Source
    $before = $State.Warnings.Count
    try {
        & $Action
        $status = 'Scanned'
        if ($State.Warnings.Count -gt $before) { $status = 'Partial' }
    }
    catch {
        Add-AiScanWarning -State $State -Source $Source -Message $_.Exception.Message
        $status = 'Partial / failed'
    }
    $State.Coverage.Add([pscustomobject]@{ Source = $Source; Status = $status })
}

function Read-AiTextFile {
    param([string]$Path)
    # Reads as UTF-8 (BOM detected automatically). Windows PowerShell 5.1 Get-Content defaults to the ANSI code page.
    return [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
}

function Get-AiMemberValue {
    param($InputObject, [string]$Name)
    # StrictMode-safe member lookup for JSON dictionaries, hashtables, registry and process objects.
    if ($null -eq $InputObject -or -not $Name) { return $null }
    if ($InputObject -is [System.Collections.IDictionary]) {
        if ($InputObject.Contains($Name)) { return $InputObject[$Name] }
        return $null
    }
    $property = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $property) { return $null }
    return $property.Value
}

function ConvertFrom-AiJson {
    param([string]$Json)
    if ($PSVersionTable.PSVersion.Major -ge 6) {
        return ConvertFrom-Json -InputObject $Json -AsHashtable -ErrorAction Stop
    }
    # PowerShell 5.1 cannot preserve case-distinct localization keys with ConvertFrom-Json.
    Add-Type -AssemblyName System.Web.Extensions -ErrorAction Stop
    $serializer = New-Object System.Web.Script.Serialization.JavaScriptSerializer
    $serializer.MaxJsonLength = [Math]::Max($serializer.MaxJsonLength, $Json.Length)
    return $serializer.DeserializeObject($Json)
}

function Get-AiManifestText {
    param($Manifest, [string]$Property, [string]$Directory)
    $text = [string](Get-AiMemberValue -InputObject $Manifest -Name $Property)
    if ($text -match '^__MSG_(.+)__$') {
        $key = $Matches[1]
        $defaultLocale = [string](Get-AiMemberValue -InputObject $Manifest -Name "default_locale")
        if (-not $defaultLocale) {
            throw "Localized $Property has no default_locale in $Directory"
        }
        $localeCandidates = @(
            $defaultLocale,
            ($defaultLocale -replace '-', '_'),
            ($defaultLocale -replace '_', '-'),
            'en',
            'en_US',
            'en-US'
        ) | Where-Object { $_ } | Select-Object -Unique
        $localePath = $null
        foreach ($locale in $localeCandidates) {
            $candidate = Join-Path $Directory ("_locales\{0}\messages.json" -f $locale)
            if (Test-Path -LiteralPath $candidate -PathType Leaf -ErrorAction Stop) {
                $localePath = $candidate
                break
            }
        }
        if (-not $localePath) {
            throw "Localized $Property has no accessible messages.json in $Directory"
        }
        $messages = ConvertFrom-AiJson -Json (Read-AiTextFile -Path $localePath)
        $text = [string](Get-AiMemberValue -InputObject (Get-AiMemberValue -InputObject $messages -Name $key) -Name 'message')
        if (-not $text) { throw "Missing localized $Property key '$key' in $localePath" }
    }
    return $text
}

function Get-AiChromiumExtensionState {
    param($State, [string]$ProfilePath)
    $states = @{}
    foreach ($fileName in @('Secure Preferences', 'Preferences')) {
        $prefPath = Join-Path $ProfilePath $fileName
        if (-not (Test-Path -LiteralPath $prefPath -PathType Leaf -ErrorAction Stop)) { continue }
        try {
            $prefs = ConvertFrom-AiJson -Json (Read-AiTextFile -Path $prefPath)
            if ($prefs -and $prefs['extensions'] -and $prefs['extensions']['settings']) {
                $settings = $prefs['extensions']['settings']
                foreach ($id in $settings.Keys) {
                    if ($states.ContainsKey($id)) { continue }
                    $extEntry = $settings[$id]
                    if ($null -eq $extEntry) { continue }
                    $stateCode = $extEntry['state']
                    $disableReasons = $extEntry['disable_reasons']
                    $hasDisableReasons = ($null -ne $disableReasons -and @($disableReasons).Count -gt 0)
                    if ($stateCode -eq 0 -or $hasDisableReasons) {
                        $states[$id] = "Disabled ($fileName)"
                    }
                    elseif ($stateCode -eq 1 -or ($null -eq $stateCode -and ($extEntry['manifest'] -or $extEntry['path']))) {
                        $states[$id] = "Enabled ($fileName)"
                    }
                }
            }
        }
        catch {
            Add-AiScanWarning -State $State -Source $prefPath -Message $_.Exception.Message
        }
    }
    return $states
}

function Read-AiExtensionManifest {
    param($State, [string]$Path, [string]$Browser, [string]$User, [string]$ProfileName, [string]$Id,
        [string]$ExtensionStatus = 'Manifest present; enabled state unknown')
    try {
        $manifest = ConvertFrom-AiJson -Json (Read-AiTextFile -Path $Path)
        $directory = Split-Path -Parent $Path
        $name = Get-AiManifestText -Manifest $manifest -Property 'name' -Directory $directory
        $description = Get-AiManifestText -Manifest $manifest -Property 'description' -Directory $directory
        Add-AiFinding -State $State -Name $name -Description $description -Version ([string](Get-AiMemberValue -InputObject $manifest -Name 'version')) `
            -Kind 'Browser extension' -User $User -Source "$Browser / $ProfileName" `
            -Location $Path -Id $Id -Status $ExtensionStatus
    }
    catch {
        Add-AiScanWarning -State $State -Source $Path -Message $_.Exception.Message
    }
}

function Read-AiChromiumExtension {
    param($State, [string]$Root, [string]$Browser, [string]$User)
    foreach ($browserProfile in Get-ChildItem -LiteralPath $Root -Directory -ErrorAction Stop) {
        $extensionRoot = Join-Path $browserProfile.FullName 'Extensions'
        if (-not (Test-Path -LiteralPath $extensionRoot -ErrorAction Stop)) { continue }
        $extStates = Get-AiChromiumExtensionState -State $State -ProfilePath $browserProfile.FullName
        foreach ($extension in Get-ChildItem -LiteralPath $extensionRoot -Directory -ErrorAction Stop) {
            $status = 'Manifest present; enabled state unknown'
            if ($extStates.ContainsKey($extension.Name)) { $status = $extStates[$extension.Name] }
            foreach ($version in Get-ChildItem -LiteralPath $extension.FullName -Directory -ErrorAction Stop) {
                $path = Join-Path $version.FullName 'manifest.json'
                if (Test-Path -LiteralPath $path -ErrorAction Stop) {
                    Read-AiExtensionManifest -State $State -Path $path -Browser $Browser -User $User -ProfileName $browserProfile.Name -Id $extension.Name -ExtensionStatus $status
                }
            }
        }
    }
    # Opera stores its default profile directly under the supplied root.
    $direct = Join-Path $Root 'Extensions'
    if (Test-Path -LiteralPath $direct -ErrorAction Stop) {
        $extStates = Get-AiChromiumExtensionState -State $State -ProfilePath $Root
        foreach ($extension in Get-ChildItem -LiteralPath $direct -Directory -ErrorAction Stop) {
            $status = 'Manifest present; enabled state unknown'
            if ($extStates.ContainsKey($extension.Name)) { $status = $extStates[$extension.Name] }
            foreach ($version in Get-ChildItem -LiteralPath $extension.FullName -Directory -ErrorAction Stop) {
                $path = Join-Path $version.FullName 'manifest.json'
                if (Test-Path -LiteralPath $path -ErrorAction Stop) {
                    Read-AiExtensionManifest -State $State -Path $path -Browser $Browser -User $User -ProfileName 'Default' -Id $extension.Name -ExtensionStatus $status
                }
            }
        }
    }
}

function Get-AiFirefoxExtensionState {
    param($State, [string]$ProfilePath)
    $states = @{}
    $extensionsJson = Join-Path $ProfilePath 'extensions.json'
    if (-not (Test-Path -LiteralPath $extensionsJson -PathType Leaf -ErrorAction Stop)) { return $states }
    try {
        $parsed = ConvertFrom-AiJson -Json (Read-AiTextFile -Path $extensionsJson)
        if ($parsed -and $parsed['addons']) {
            foreach ($addon in $parsed['addons']) {
                $id = [string]$addon['id']
                if (-not $id) { continue }
                if ($addon['userDisabled'] -eq $true -or $addon['appDisabled'] -eq $true -or $addon['active'] -eq $false) {
                    $states[$id] = 'Disabled (extensions.json)'
                }
                elseif ($addon['active'] -eq $true) {
                    $states[$id] = 'Enabled (extensions.json)'
                }
            }
        }
    }
    catch {
        Add-AiScanWarning -State $State -Source $extensionsJson -Message $_.Exception.Message
    }
    return $states
}

function Read-AiFirefoxExtension {
    param($State, [string]$Root, [string]$User, [string]$BrowserName = 'Firefox')
    Add-Type -AssemblyName System.IO.Compression -ErrorAction Stop
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop
    foreach ($browserProfile in Get-ChildItem -LiteralPath $Root -Directory -ErrorAction Stop) {
        $extensions = Join-Path $browserProfile.FullName 'extensions'
        if (-not (Test-Path -LiteralPath $extensions -ErrorAction Stop)) { continue }
        $extStates = Get-AiFirefoxExtensionState -State $State -ProfilePath $browserProfile.FullName
        foreach ($item in Get-ChildItem -LiteralPath $extensions -ErrorAction Stop) {
            if ($item.PSIsContainer) {
                $manifestPath = Join-Path $item.FullName 'manifest.json'
                if (Test-Path -LiteralPath $manifestPath -ErrorAction Stop) {
                    $status = 'Manifest present; enabled state unknown'
                    if ($extStates.ContainsKey($item.Name)) { $status = $extStates[$item.Name] }
                    Read-AiExtensionManifest -State $State -Path $manifestPath -Browser $BrowserName -User $User -ProfileName $browserProfile.Name -Id $item.Name -ExtensionStatus $status
                }
            }
            elseif ($item.Extension -eq '.xpi') {
                $archive = $null
                $reader = $null
                try {
                    $archive = [System.IO.Compression.ZipFile]::OpenRead($item.FullName)
                    $entry = $archive.GetEntry('manifest.json')
                    if ($null -eq $entry) { throw 'XPI has no manifest.json' }
                    $reader = New-Object System.IO.StreamReader($entry.Open())
                    $manifest = ConvertFrom-AiJson -Json $reader.ReadToEnd()
                    $reader.Dispose()
                    $reader = $null
                    $texts = @{}
                    foreach ($property in @('name', 'description')) {
                        $text = [string](Get-AiMemberValue -InputObject $manifest -Name $property)
                        if ($text -match '^__MSG_(.+)__$') {
                            $key = $Matches[1]
                            $defaultLocale = [string](Get-AiMemberValue -InputObject $manifest -Name 'default_locale')
                            $localeCandidates = @(
                                $defaultLocale,
                                ($defaultLocale -replace '-', '_'),
                                ($defaultLocale -replace '_', '-'),
                                'en',
                                'en_US',
                                'en-US'
                            ) | Where-Object { $_ } | Select-Object -Unique
                            $localeEntry = $null
                            foreach ($locale in $localeCandidates) {
                                $candidate = $archive.GetEntry("_locales/$locale/messages.json")
                                if ($null -ne $candidate) {
                                    $localeEntry = $candidate
                                    break
                                }
                            }
                            if ($null -eq $localeEntry) { throw "Missing XPI localization for $property" }
                            $reader = New-Object System.IO.StreamReader($localeEntry.Open())
                            $messages = ConvertFrom-AiJson -Json $reader.ReadToEnd()
                            $reader.Dispose()
                            $reader = $null
                            $text = [string](Get-AiMemberValue -InputObject (Get-AiMemberValue -InputObject $messages -Name $key) -Name 'message')
                            if (-not $text) { throw "Missing XPI localization key '$key'" }
                        }
                        $texts[$property] = $text
                    }
                    $status = 'Manifest present; enabled state unknown'
                    if ($extStates.ContainsKey($item.BaseName)) { $status = $extStates[$item.BaseName] }
                    Add-AiFinding -State $State -Name $texts.name -Description $texts.description `
                        -Version ([string](Get-AiMemberValue -InputObject $manifest -Name 'version')) -Kind 'Browser extension' -User $User `
                        -Source "$BrowserName / $($browserProfile.Name)" -Location $item.FullName -Id $item.BaseName `
                        -Status $status
                }
                catch { Add-AiScanWarning -State $State -Source $item.FullName -Message $_.Exception.Message }
                finally {
                    if ($null -ne $reader) { $reader.Dispose() }
                    if ($null -ne $archive) { $archive.Dispose() }
                }
            }
        }
    }
}

function Read-AiShortcut {
    param($State, [string]$Root, [string]$User, [string]$SourceLabel)
    if (-not (Test-Path -LiteralPath $Root -PathType Container -ErrorAction Stop)) { return }
    $shell = New-Object -ComObject WScript.Shell -ErrorAction Stop
    try {
        foreach ($lnk in Get-ChildItem -LiteralPath $Root -Filter '*.lnk' -Recurse -File -ErrorAction Stop) {
            $shortcut = $null
            try {
                $shortcut = $shell.CreateShortcut($lnk.FullName)
                $target = [string]$shortcut.TargetPath
                $arguments = [string]$shortcut.Arguments
                $desc = [string]$shortcut.Description
                $kind = 'Application shortcut'
                $status = 'Shortcut present; target not verified'
                if ($target -and (Test-Path -LiteralPath $target -ErrorAction SilentlyContinue)) {
                    $status = 'Shortcut target present'
                }
                if ($arguments -match '--app-id=([^\s"]+)|--app=([^\s"]+)') {
                    $kind = 'Browser web app shortcut'
                    $status = 'Installed PWA / web app shortcut'
                }
                $location = $lnk.FullName
                if ($target) { $location = "$($lnk.FullName) -> $target $arguments".Trim() }
                Add-AiFinding -State $State -Name $lnk.BaseName -Description "$desc $arguments" -Version '' `
                    -Kind $kind -User $User -Source $SourceLabel -Location $location -Status $status
            }
            catch { Add-AiScanWarning -State $State -Source $lnk.FullName -Message $_.Exception.Message }
            finally {
                if ($null -ne $shortcut) {
                    [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($shortcut)
                }
            }
        }
    }
    finally {
        [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($shell)
    }
}

function Read-AiUninstallKey {
    param($State, [string]$Path, [string]$User)
    if (-not (Test-Path -LiteralPath $Path -ErrorAction Stop)) { return }
    foreach ($key in Get-ChildItem -LiteralPath $Path -ErrorAction Stop) {
        try {
            $app = Get-ItemProperty -LiteralPath $key.PSPath -ErrorAction Stop
            $displayName = [string](Get-AiMemberValue -InputObject $app -Name 'DisplayName')
            if ($displayName) {
                $description = @('Publisher', 'Comments', 'Comment') |
                    ForEach-Object { [string](Get-AiMemberValue -InputObject $app -Name $_) } |
                    Where-Object { $_ } |
                    Select-Object -Unique
                Add-AiFinding -State $State -Name $displayName -Version ([string](Get-AiMemberValue -InputObject $app -Name 'DisplayVersion')) `
                    -Kind 'Installed application' -User $User -Source 'Uninstall registry' `
                    -Location $key.Name -Id $key.PSChildName -Description ($description -join ' ')
            }
        }
        catch { Add-AiScanWarning -State $State -Source $key.Name -Message $_.Exception.Message }
    }
}

function Get-AiDeviceInventory {
    param(
        [string]$ReportPath,
        [switch]$SkipLaunch,
        [string]$ScriptPath = $script:AiScriptPath,
        [string]$CatalogFile = $CatalogPath,
        [switch]$RefreshCatalog,
        [string]$RemoteCatalogUri = $CatalogUri,
        [bool]$CatalogFileExplicit = $script:AiCatalogPathExplicit
    )
    $state = [pscustomobject]@{
        Findings = New-Object 'System.Collections.Generic.List[object]'
        Warnings = New-Object 'System.Collections.Generic.List[object]'
        Coverage = New-Object 'System.Collections.Generic.List[object]'
        Keys = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        Catalog = $null
    }
    $catalogInfo = Initialize-AiCatalog -State $state -Path $CatalogFile -RefreshOnline:$RefreshCatalog `
        -Uri $RemoteCatalogUri -PathExplicit $CatalogFileExplicit
    $state.Catalog = $catalogInfo
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $elevated = Test-AiIsElevated
    Write-Host ("  Account   : {0}" -f $identity.Name) -ForegroundColor Gray
    Write-Host ("  Elevated  : {0}" -f $elevated) -ForegroundColor Gray
    Write-Host ("  Catalog   : v{0} ({1} rules - {2})" -f $catalogInfo.Version, $catalogInfo.RuleCount, $catalogInfo.Source) -ForegroundColor Gray
    $guidanceCustomCatalog = if ($CatalogFileExplicit) { $CatalogFile } else { '' }
    $guidanceCustomUri = if ($RefreshCatalog -and $RemoteCatalogUri -ne 'https://raw.githubusercontent.com/directorcia/Office365/master/ai-apps-catalog.json') { $RemoteCatalogUri } else { '' }
    $guidance = Get-AiElevationGuidance -Elevated $elevated -ScriptPath $ScriptPath `
        -ReportPath $ReportPath -SkipLaunch:$SkipLaunch -CustomCatalogPath $guidanceCustomCatalog `
        -RefreshCatalog:$RefreshCatalog -CustomCatalogUri $guidanceCustomUri
    if ($guidance) {
        Add-AiScanWarning -State $state -Source 'Permissions' -Message $guidance
    }
    $profiles = New-Object 'System.Collections.Generic.List[object]'
    Invoke-AiSource -State $state -Source 'Windows user profiles' -Action {
        foreach ($key in Get-ChildItem 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList' -ErrorAction Stop) {
            $value = Get-ItemProperty -LiteralPath $key.PSPath -ErrorAction Stop
            if ($key.PSChildName -notmatch '^S-1-(?:5-21|12-1)-') { continue }
            $imagePath = [string](Get-AiMemberValue -InputObject $value -Name 'ProfileImagePath')
            if (-not $imagePath) { continue }
            $path = [Environment]::ExpandEnvironmentVariables($imagePath)
            $profiles.Add([pscustomobject]@{ Path = $path; Sid = $key.PSChildName; User = (Split-Path $path -Leaf) })
        }
    }
    if (-not @($profiles | Where-Object { $_.Path -eq $env:USERPROFILE }).Count) {
        $profiles.Add([pscustomobject]@{ Path = $env:USERPROFILE; Sid = $identity.User.Value; User = $env:USERNAME })
    }

    Write-Host "`n  [1/6] Installed applications and Store packages" -ForegroundColor Cyan
    foreach ($path in @('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
            'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall',
            'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
            'HKCU:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall')) {
        $user = 'All users'
        if ($path.StartsWith('HKCU:')) { $user = $env:USERNAME }
        Invoke-AiSource -State $state -Source $path -Action { Read-AiUninstallKey -State $state -Path $path -User $user }
    }
    foreach ($userProfile in $profiles) {
        if ($userProfile.Sid -eq $identity.User.Value) { continue }
        Invoke-AiSource -State $state -Source "User registry: $($userProfile.User)" -Action {
            $hive = "Registry::HKEY_USERS\$($userProfile.Sid)"
            if (Test-Path -LiteralPath $hive -ErrorAction Stop) {
                foreach ($relative in @('Software\Microsoft\Windows\CurrentVersion\Uninstall',
                        'Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall')) {
                    Read-AiUninstallKey -State $state -Path "$hive\$relative" -User $userProfile.User
                }
            }
            else { Add-AiScanWarning -State $state -Source $userProfile.User -Message 'User registry hive is not loaded; per-user uninstall entries were not scanned.' }
        }
    }
    Invoke-AiSource -State $state -Source 'Microsoft Store packages' -Action {
        if ($elevated) { $packages = @(Get-AppxPackage -AllUsers -ErrorAction Stop) }
        else { $packages = @(Get-AppxPackage -ErrorAction Stop) }
        foreach ($package in $packages) {
            $user = $env:USERNAME
            if ($elevated) { $user = 'All users (package inventory)' }
            Add-AiFinding -State $state -Name $package.Name -Version ([string]$package.Version) `
                -Kind 'Store application' -User $user -Source 'Appx package inventory' `
                -Location ([string](Get-AiMemberValue -InputObject $package -Name 'InstallLocation')) -Id ([string](Get-AiMemberValue -InputObject $package -Name 'PackageFullName')) -Description ''
        }
    }

    Write-Host "  [2/6] Running processes" -ForegroundColor Cyan
    Invoke-AiSource -State $state -Source 'Running processes' -Action {
        foreach ($process in Get-Process -ErrorAction Stop) {
            # Process names remain usable even when executable metadata is unavailable.
            $path = ''
            $version = ''
            $description = ''
            try {
                $path = [string](Get-AiMemberValue -InputObject $process -Name 'Path')
                if ($path) {
                    $versionInfo = Get-AiMemberValue -InputObject $process -Name 'FileVersionInfo'
                    $description = [string](Get-AiMemberValue -InputObject $versionInfo -Name 'FileDescription')
                    $version = [string](Get-AiMemberValue -InputObject $versionInfo -Name 'FileVersion')
                }
            }
            catch {
                Add-AiScanWarning -State $state -Source "Process $($process.Id) / $($process.ProcessName)" -Message $_.Exception.Message
            }
            Add-AiFinding -State $state -Name $process.ProcessName -Description $description -Version $version `
                -Kind 'Running process' -User 'Owner not queried' -Source 'Process snapshot' `
                -Location $path -Id ([string]$process.Id) -Status 'Running at scan time'
        }
    }

    Write-Host "  [3/6] Common portable and per-user application locations" -ForegroundColor Cyan
    $portableRoots = @(
        @{ Path = $env:ProgramFiles; User = 'All users' },
        @{ Path = ${env:ProgramFiles(x86)}; User = 'All users' },
        @{ Path = $env:ProgramData; User = 'All users' }
    )
    foreach ($userProfile in $profiles) {
        foreach ($sub in @('AppData\Local\Programs', 'AppData\Local', 'Applications', 'Desktop', 'Downloads')) {
            $portableRoots += @{ Path = (Join-Path $userProfile.Path $sub); User = $userProfile.User }
        }
    }
    $seenRoots = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($entry in $portableRoots) {
        $root = $entry.Path
        if (-not $root -or -not $seenRoots.Add($root)) { continue }
        Invoke-AiSource -State $state -Source "Application location: $root" -Action {
            if (Test-Path -LiteralPath $root -ErrorAction Stop) {
                foreach ($item in Get-ChildItem -LiteralPath $root -ErrorAction Stop) {
                    if (-not $item.PSIsContainer -and $item.Extension -ne '.exe') { continue }
                    Add-AiFinding -State $state -Name $item.BaseName -Description '' -Version '' `
                        -Kind 'Application path candidate' -User $entry.User -Source 'Common location (top level)' `
                        -Location $item.FullName -Status 'Name evidence only; may be installer or leftover files'
                }
            }
        }
    }
    Invoke-AiSource -State $state -Source 'AI command-line tools on PATH' -Action {
        foreach ($name in $script:AiCliTools) {
            $commands = @(Get-Command -Name $name -CommandType Application -ErrorAction SilentlyContinue)
            foreach ($command in $commands) {
                $description = ''
                if ($name -eq 'codex') { $description = 'OpenAI AI agent' }
                Add-AiFinding -State $state -Name $name -Description $description -Version '' `
                    -Kind 'Command-line tool' -User $env:USERNAME -Source 'Current process PATH' `
                    -Location $command.Source -Status 'Executable available on PATH; usage unknown'
            }
        }
    }

    Write-Host "  [4/6] Start Menu and browser web app shortcuts" -ForegroundColor Cyan
    $commonStartMenu = Join-Path $env:ProgramData 'Microsoft\Windows\Start Menu\Programs'
    Invoke-AiSource -State $state -Source "Start Menu: All users" -Action {
        Read-AiShortcut -State $state -Root $commonStartMenu -User 'All users' -SourceLabel 'Common Start Menu'
    }
    foreach ($userProfile in $profiles) {
        $userStartMenu = Join-Path $userProfile.Path 'AppData\Roaming\Microsoft\Windows\Start Menu\Programs'
        Invoke-AiSource -State $state -Source "Start Menu: $($userProfile.User)" -Action {
            Read-AiShortcut -State $state -Root $userStartMenu -User $userProfile.User -SourceLabel 'User Start Menu'
        }
    }

    Write-Host "  [5/6] Browser extensions (all accessible profiles)" -ForegroundColor Cyan
    $browsers = @(
        @{ Name = 'Chrome'; Path = 'AppData\Local\Google\Chrome\User Data' },
        @{ Name = 'Chrome Beta'; Path = 'AppData\Local\Google\Chrome Beta\User Data' },
        @{ Name = 'Chrome Canary'; Path = 'AppData\Local\Google\Chrome SxS\User Data' },
        @{ Name = 'Edge'; Path = 'AppData\Local\Microsoft\Edge\User Data' },
        @{ Name = 'Edge Beta'; Path = 'AppData\Local\Microsoft\Edge Beta\User Data' },
        @{ Name = 'Edge Dev'; Path = 'AppData\Local\Microsoft\Edge Dev\User Data' },
        @{ Name = 'Edge Canary'; Path = 'AppData\Local\Microsoft\Edge SxS\User Data' },
        @{ Name = 'Brave'; Path = 'AppData\Local\BraveSoftware\Brave-Browser\User Data' },
        @{ Name = 'Arc'; Path = 'AppData\Local\Arc\User Data' },
        @{ Name = 'Perplexity Comet'; Path = 'AppData\Local\Perplexity\Comet\User Data' },
        @{ Name = 'Vivaldi'; Path = 'AppData\Local\Vivaldi\User Data' },
        @{ Name = 'Chromium'; Path = 'AppData\Local\Chromium\User Data' },
        @{ Name = 'Opera'; Path = 'AppData\Roaming\Opera Software\Opera Stable' },
        @{ Name = 'Opera GX'; Path = 'AppData\Roaming\Opera Software\Opera GX Stable' }
    )
    foreach ($userProfile in $profiles) {
        foreach ($browser in $browsers) {
            $root = Join-Path $userProfile.Path $browser.Path
            Invoke-AiSource -State $state -Source "$($browser.Name): $($userProfile.User)" -Action {
                if (Test-Path -LiteralPath $root -ErrorAction Stop) {
                    Read-AiChromiumExtension -State $state -Root $root -Browser $browser.Name -User $userProfile.User
                }
            }
        }
        foreach ($ffVariant in @(
            @{ Name = 'Firefox'; Path = 'AppData\Roaming\Mozilla\Firefox\Profiles' },
            @{ Name = 'Zen Browser'; Path = 'AppData\Roaming\zen\Profiles' }
        )) {
            $root = Join-Path $userProfile.Path $ffVariant.Path
            Invoke-AiSource -State $state -Source "$($ffVariant.Name): $($userProfile.User)" -Action {
                if (Test-Path -LiteralPath $root -ErrorAction Stop) {
                    Read-AiFirefoxExtension -State $state -Root $root -User $userProfile.User -BrowserName $ffVariant.Name
                }
            }
        }
    }

    Write-Host "  [6/6] Code editor extensions" -ForegroundColor Cyan
    foreach ($userProfile in $profiles) {
        foreach ($relative in @('.vscode\extensions', '.vscode-insiders\extensions', '.cursor\extensions', '.windsurf\extensions', '.trae\extensions')) {
            $root = Join-Path $userProfile.Path $relative
            Invoke-AiSource -State $state -Source "Editor extensions: $root" -Action {
                if (-not (Test-Path -LiteralPath $root -ErrorAction Stop)) { return }
                foreach ($directory in Get-ChildItem -LiteralPath $root -Directory -ErrorAction Stop) {
                    $path = Join-Path $directory.FullName 'package.json'
                    if (-not (Test-Path -LiteralPath $path -ErrorAction Stop)) { continue }
                    try {
                        $manifest = ConvertFrom-AiJson -Json (Read-AiTextFile -Path $path)
                        $name = [string](Get-AiMemberValue -InputObject $manifest -Name 'displayName')
                        $manifestName = [string](Get-AiMemberValue -InputObject $manifest -Name 'name')
                        if (-not $name -or $name -match '^%.*%$') { $name = $manifestName }
                        $id = "$(Get-AiMemberValue -InputObject $manifest -Name 'publisher').$manifestName"
                        Add-AiFinding -State $state -Name $name -Description "$id $(Get-AiMemberValue -InputObject $manifest -Name 'description')" `
                            -Version ([string](Get-AiMemberValue -InputObject $manifest -Name 'version')) -Kind 'Editor extension' -User $userProfile.User `
                            -Source $relative -Location $path -Id $id -Status 'Files present; enabled state unknown'
                    }
                    catch { Add-AiScanWarning -State $state -Source $path -Message $_.Exception.Message }
                }
            }
        }
    }
    return $state
}

function ConvertTo-AiHtml {
    param($Inventory, [string]$Device, [datetime]$Started, [datetime]$Finished)
    $encode = { param($value) [System.Net.WebUtility]::HtmlEncode([string]$value) }
    $rows = foreach ($finding in $Inventory.Findings | Sort-Object Kind, Name, User, Source) {
        $cells = foreach ($property in @('Name', 'Kind', 'Version', 'User', 'Source', 'Confidence', 'Evidence', 'Status', 'Id', 'Location')) {
            '<td>{0}</td>' -f (& $encode $finding.$property)
        }
        '<tr>{0}</tr>' -f ($cells -join '')
    }
    if ($Inventory.Findings.Count -eq 0) {
        $rows = '<tr><td colspan="10">No AI matches found in the scanned sources. This does not prove that no AI applications are present.</td></tr>'
    }
    $warningRows = foreach ($warning in $Inventory.Warnings) {
        $message = (& $encode $warning.Message) -replace '\r?\n', '<br>'
        '<li><strong>{0}</strong>: {1}</li>' -f (& $encode $warning.Source), $message
    }
    if ($Inventory.Warnings.Count -eq 0) { $warningRows = '<li>No scan errors were recorded. Detection limitations still apply.</li>' }
    $coverageRows = foreach ($source in $Inventory.Coverage) {
        '<tr><td>{0}</td><td>{1}</td></tr>' -f (& $encode $source.Source), (& $encode $source.Status)
    }
    $known = @($Inventory.Findings | Where-Object Confidence -eq 'Known AI-capable product').Count
    $possible = $Inventory.Findings.Count - $known
    $distinctNames = @($Inventory.Findings | Select-Object -ExpandProperty Name -Unique).Count
    $kindOptions = foreach ($kind in @($Inventory.Findings | Select-Object -ExpandProperty Kind -Unique | Sort-Object)) {
        '<option>{0}</option>' -f (& $encode $kind)
    }
    $durationSeconds = [Math]::Max(0, [Math]::Round(($Finished - $Started).TotalSeconds))
    $status = 'Scan completed'
    if ($Inventory.Warnings.Count -gt 0) { $status = 'Scan completed with coverage warnings' }
    $catalogMeta = $Inventory.Catalog
    if (-not $catalogMeta) { $catalogMeta = $script:AiCatalogMeta }
    $catalogBanner = "Catalog v$($catalogMeta.Version) ($($catalogMeta.RuleCount) rules - $($catalogMeta.Source))"
    @"
<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>AI application inventory - $(& $encode $Device)</title>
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
  --cp-bg-elevated: #fcfbf8;
  --cp-surface: #ffffff;
  --cp-surface-soft: #f5f5f5;
  --cp-border: #dedede;
  --cp-border-strong: #919191;
  --cp-text: #242424;
  --cp-text-muted: #5c5c5c;
  --cp-text-soft: #6f6f6f;
  --cp-accent: #b11f4b;
  --cp-accent-hover: #9a1a41;
  --cp-accent-soft: rgba(177, 31, 75, 0.08);
  --cp-accent-fg: #ffffff;
  --cp-success: #16a34a;
  --cp-danger: #dc2626;
  --cp-warning: #f59e0b;
  --cp-link: #0078d4;
  --cp-shadow: 0 18px 48px rgba(0, 0, 0, 0.12);
  --cp-overlay: rgba(255, 255, 255, 0.8);
  --cp-panel: rgba(255, 255, 255, 0.86);
  --cp-panel-strong: rgba(255, 255, 255, 0.96);
  --cp-sheen: rgba(255, 255, 255, 0.55);
  --cp-highlight: rgba(177, 31, 75, 0.12);
}
html[data-theme="dark"] {
  color-scheme: dark;
  --cp-bg: #3d3b3a;
  --cp-bg-elevated: #343231;
  --cp-surface: #292929;
  --cp-surface-soft: #2e2e2e;
  --cp-border: #474747;
  --cp-border-strong: #5f5f5f;
  --cp-text: #dedede;
  --cp-text-muted: #919191;
  --cp-text-soft: #b0b0b0;
  --cp-accent: #fd8ea1;
  --cp-accent-hover: #fb7b91;
  --cp-accent-soft: rgba(253, 142, 161, 0.14);
  --cp-accent-fg: #1a1a1a;
  --cp-success: #4ade80;
  --cp-danger: #f87171;
  --cp-warning: #fbbf24;
  --cp-link: #4da6ff;
  --cp-shadow: 0 18px 48px rgba(0, 0, 0, 0.32);
  --cp-overlay: rgba(41, 41, 41, 0.88);
  --cp-panel: rgba(41, 41, 41, 0.72);
  --cp-panel-strong: rgba(41, 41, 41, 0.96);
  --cp-sheen: rgba(255, 255, 255, 0.04);
  --cp-highlight: rgba(253, 142, 161, 0.12);
}
* { box-sizing: border-box; }
body { margin: 0; padding: 32px; background: var(--cp-bg); color: var(--cp-text); font-family: "Segoe UI", Aptos, Calibri, -apple-system, BlinkMacSystemFont, sans-serif; line-height: 1.5; overflow-wrap: anywhere; }
main { max-width: 1800px; margin: auto; }
h1 { margin-bottom: 8px; } h2 { margin-top: 0; }
.muted { color: var(--cp-text-muted); }
.cards { display: flex; flex-wrap: wrap; gap: 16px; margin: 24px 0; }
.card, section { background: var(--cp-surface); border: 1px solid var(--cp-border); border-radius: 16px; padding: 24px; }
.card { flex: 1; min-width: 180px; }
.number { display: block; font-size: 2rem; font-weight: 600; color: var(--cp-accent); }
section { margin-bottom: 24px; }
.scroll { overflow-x: auto; }
table { width: 100%; border-collapse: collapse; font-size: .875rem; }
th, td { padding: 12px; border-bottom: 1px solid var(--cp-border); text-align: left; vertical-align: top; overflow-wrap: anywhere; }
th { background: var(--cp-surface-soft); }
th[data-sort] { cursor: pointer; user-select: none; }
th[data-sort]:hover { background: var(--cp-accent-soft); }
tbody tr:hover { background: var(--cp-accent-soft); }
#findings { min-width: 1100px; }
input, select, button { max-width: 100%; min-width: 0; padding: 12px; border: 1px solid var(--cp-border-strong); border-radius: .625rem; background: var(--cp-surface); color: var(--cp-text); font: inherit; }
button { background: var(--cp-accent); color: var(--cp-accent-fg); cursor: pointer; }
button:hover { background: var(--cp-accent-hover); }
button.secondary { background: var(--cp-surface-soft); color: var(--cp-text); }
button.secondary:hover { background: var(--cp-accent-soft); }
header { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: flex-start; gap: 16px; }
input:focus-visible, select:focus-visible, button:focus-visible, th[data-sort]:focus-visible { outline: 2px solid var(--cp-accent); outline-offset: 2px; }
.filters { display: flex; flex-wrap: wrap; align-items: center; gap: 12px; margin: 16px 0; }
.notice { border-left: 4px solid var(--cp-warning); }
code { font-family: Consolas, "Courier New", Courier, monospace; }
li { margin-bottom: 8px; }
@media (max-width: 600px) { body { padding: 16px; } section { padding: 16px; } }
@media print { .filters, button, #theme-toggle { display: none; } body { padding: 0; } .scroll { overflow: visible; } #findings { min-width: 0; } th, td { padding: 4px; font-size: 8pt; } }
</style>
</head>
<body><main>
<header><div><h1>AI application inventory</h1>
<p class="muted">Device: $(& $encode $Device) | Started: $(& $encode $Started.ToString('yyyy-MM-dd HH:mm:ss zzz')) | Finished: $(& $encode $Finished.ToString('yyyy-MM-dd HH:mm:ss zzz'))</p>
<p class="muted">$(& $encode $catalogBanner)</p>
<p><strong>$status</strong> | Local, read-only inventory</p></div>
<button type="button" id="theme-toggle" class="secondary">Toggle light / dark</button></header>
<div class="cards">
<div class="card"><span class="number">$($Inventory.Findings.Count)</span>Evidence records</div>
<div class="card"><span class="number">$known</span>Known AI-capable matches</div>
<div class="card"><span class="number">$possible</span>Possible matches</div>
<div class="card"><span class="number">$distinctNames</span>Distinct matched names</div>
<div class="card"><span class="number">$($Inventory.Warnings.Count)</span>Coverage warnings</div>
<div class="card"><span class="number">${durationSeconds}s</span>Scan duration</div>
</div>
<section class="notice"><h2>How to interpret this report</h2>
<p>This is a best-effort inventory, not proof of every AI application or of actual AI use. Known matches use a product-name/identifier catalog; possible matches use AI keywords. Review the evidence: names can be misleading, and AI features may require a subscription or be disabled.</p>
<p>Records are evidence, not unique application counts: the same product may appear in the registry, processes, files, shortcuts and multiple extension versions or profiles. Where browser profile preferences are accessible, extension enabled or disabled state is reported; otherwise extension files may be disabled, uninstalled leftovers or old versions.</p>
<p>Not covered: web-only services without local shortcuts, browsing history, custom browser/profile locations, external or unpacked extensions outside standard folders, arbitrary portable locations, WSL, containers, remote environments, Python packages, and AI functionality hidden inside general-purpose applications. Portable checks inspect only top-level names in common locations. Unloaded user registry hives are not mounted. A source marked Scanned may have no standard installation folder.</p>
<p>This report contains device, user and local path information. Store and share it appropriately. No credentials, browser history, messages or document contents were collected.</p></section>
<section><h2>Detected applications and extensions</h2>
<div class="filters">
<label for="search">Search</label><input id="search" type="search" placeholder="Name, user, browser or evidence">
<label for="kind">Evidence type</label><select id="kind"><option value="">All types</option>$($kindOptions -join '')</select>
<label for="confidence">Match type</label><select id="confidence"><option value="">All matches</option><option>Known AI-capable product</option><option>Possible AI product</option></select>
<button type="button" id="csv">Export visible rows to CSV</button>
<button type="button" id="json" class="secondary">Export visible rows to JSON</button>
<button type="button" id="print" class="secondary">Print / save PDF</button><span id="count" role="status" aria-live="polite"></span>
</div>
<div class="scroll"><table id="findings"><thead><tr><th data-sort="0" tabindex="0">Name</th><th data-sort="1" tabindex="0">Type</th><th data-sort="2" tabindex="0">Version</th><th data-sort="3" tabindex="0">User</th><th data-sort="4" tabindex="0">Source / profile</th><th data-sort="5" tabindex="0">Match type</th><th data-sort="6" tabindex="0">Evidence</th><th data-sort="7" tabindex="0">State</th><th data-sort="8" tabindex="0">ID</th><th data-sort="9" tabindex="0">Location</th></tr></thead>
<tbody>$($rows -join "`n")</tbody></table></div></section>
<section class="notice"><h2>Scan warnings</h2><ul>$($warningRows -join "`n")</ul></section>
<section><h2>Source coverage</h2><div class="scroll"><table><thead><tr><th>Source</th><th>Result</th></tr></thead><tbody>$($coverageRows -join "`n")</tbody></table></div></section>
<footer class="muted">CIAOPS | AI inventory | Offline report; no external dependencies</footer>
</main>
<script>
const tbody = document.querySelector("#findings tbody");
const rows = [...tbody.querySelectorAll("tr")].filter(row => row.cells.length === 10);
const search = document.getElementById("search");
const kind = document.getElementById("kind");
const confidence = document.getElementById("confidence");
let sortCol = -1;
let sortAsc = true;

function filterRows() {
  const query = search.value.toLowerCase().trim();
  let visible = 0;
  for (const row of rows) {
    row.hidden = !row.textContent.toLowerCase().includes(query) ||
      (kind.value !== "" && row.cells[1].textContent !== kind.value) ||
      (confidence.value !== "" && row.cells[5].textContent !== confidence.value);
    if (!row.hidden) visible++;
  }
  document.getElementById("count").textContent = visible + " of " + rows.length + " evidence records shown";
}

function sortTable(col) {
  sortAsc = sortCol === col ? !sortAsc : true;
  sortCol = col;
  rows.sort((a, b) => {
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
  th.addEventListener("click", () => sortTable(Number(th.dataset.sort)));
  th.addEventListener("keydown", event => {
    if (event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      sortTable(Number(th.dataset.sort));
    }
  });
}

document.getElementById("theme-toggle").addEventListener("click", () => {
  const next = document.documentElement.getAttribute("data-theme") === "dark" ? "light" : "dark";
  document.documentElement.setAttribute("data-theme", next);
});

search.addEventListener("input", filterRows);
kind.addEventListener("change", filterRows);
confidence.addEventListener("change", filterRows);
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
  link.download = "ai-application-inventory.csv";
  link.click();
  URL.revokeObjectURL(link.href);
});
document.getElementById("json").addEventListener("click", () => {
  const headers = [...document.querySelectorAll("#findings thead th")].map(th => th.textContent.trim());
  const records = rows.filter(row => !row.hidden).map(row => {
    const item = {};
    [...row.cells].forEach((cell, index) => { item[headers[index]] = cell.textContent; });
    return item;
  });
  const link = document.createElement("a");
  const blob = new Blob([JSON.stringify(records, null, 2)], {type: "application/json;charset=utf-8"});
  link.href = URL.createObjectURL(blob);
  link.download = "ai-application-inventory.json";
  link.click();
  URL.revokeObjectURL(link.href);
});
filterRows();
</script></body></html>
"@
}

function Invoke-AiDeviceReport {
    param(
        [string]$Path,
        [switch]$SkipLaunch,
        [switch]$RequestElevation,
        [switch]$EmitResult,
        [string]$CatalogFile = $CatalogPath,
        [switch]$RefreshCatalog,
        [string]$RemoteCatalogUri = $CatalogUri,
        [bool]$CatalogFileExplicit = $script:AiCatalogPathExplicit
    )
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
        throw 'This script supports Windows devices only.'
    }
    if (-not $Path) {
        throw 'OutputPath must not be empty.'
    }
    if ((Test-Path -LiteralPath $Path -PathType Container -ErrorAction SilentlyContinue) -or $Path.EndsWith('\') -or $Path.EndsWith('/')) {
        $Path = Join-Path -Path $Path -ChildPath ("AI-apps-{0}.html" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
    }
    if ([IO.Path]::GetExtension($Path) -notin @('.html', '.htm')) {
        throw 'OutputPath must end in .html or .htm (or be an existing folder).'
    }
    $fullPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    if ($RequestElevation -and -not (Test-AiIsElevated)) {
        Write-Host "`n  Requesting administrator elevation for a complete scan..." -ForegroundColor Cyan
        Write-Host "  Approve the Windows elevation prompt to continue." -ForegroundColor Gray
        $elevatedCatPath = if ($CatalogFileExplicit) { $CatalogFile } else { '' }
        Invoke-AiElevation -ScriptPath $script:AiScriptPath -ReportPath $fullPath -SkipLaunch:$SkipLaunch `
            -EmitResult:$EmitResult -CustomCatalogPath $elevatedCatPath -RefreshCatalog:$RefreshCatalog `
            -CustomCatalogUri $RemoteCatalogUri
        Write-Host "  Elevated scan started. This window will now finish.`n" -ForegroundColor Green
        $elevatedSummary = [pscustomobject]@{
            ReportPath = $null; EvidenceCount = $null; WarningCount = $null; ElevationRequested = $true
        }
        if ($EmitResult -or $MyInvocation.InvocationName -ne 'Invoke-AiDeviceReport') { return $elevatedSummary }
        return $elevatedSummary
    }
    $started = Get-Date
    Write-Host "`n  ============================================================" -ForegroundColor Cyan
    Write-Host "  AI APPLICATION AND EXTENSION INVENTORY" -ForegroundColor Cyan
    Write-Host "  ============================================================" -ForegroundColor Cyan
    if ($RefreshCatalog) {
        Write-Host "  Read-only scan. Downloading latest AI catalog JSON (no device data uploaded)." -ForegroundColor Gray
    }
    else {
        Write-Host "  Read-only scan. No installations or network uploads." -ForegroundColor Gray
    }
    Write-Host "  Scope: accessible Windows profiles and standard locations." -ForegroundColor Gray
    try {
        $inventory = Get-AiDeviceInventory -ReportPath $fullPath -SkipLaunch:$SkipLaunch `
            -CatalogFile $CatalogFile -RefreshCatalog:$RefreshCatalog `
            -RemoteCatalogUri $RemoteCatalogUri -CatalogFileExplicit $CatalogFileExplicit
    }
    finally { Write-Progress -Id 1 -Activity 'Scanning AI applications and extensions' -Completed }
    Write-Host "`n  Writing HTML report..." -ForegroundColor Cyan
    $parent = Split-Path -Parent $fullPath
    if (-not (Test-Path -LiteralPath $parent -ErrorAction Stop)) {
        New-Item -ItemType Directory -Path $parent -Force -ErrorAction Stop | Out-Null
    }
    $html = ConvertTo-AiHtml -Inventory $inventory -Device $env:COMPUTERNAME -Started $started -Finished (Get-Date)
    [IO.File]::WriteAllText($fullPath, $html, (New-Object System.Text.UTF8Encoding($true)))
    if ($inventory.Findings.Count -gt 0) {
        Write-Host "`n  Summary by evidence type:" -ForegroundColor Cyan
        foreach ($group in ($inventory.Findings | Group-Object Kind | Sort-Object Count -Descending)) {
            Write-Host ("    - {0,-28} : {1}" -f $group.Name, $group.Count) -ForegroundColor Gray
        }
    }
    Write-Host ("`n  Evidence records : {0}" -f $inventory.Findings.Count) -ForegroundColor Green
    Write-Host ("  Distinct names   : {0}" -f @($inventory.Findings | Select-Object -ExpandProperty Name -Unique).Count) -ForegroundColor Green
    Write-Host ("  Coverage warnings: {0}" -f $inventory.Warnings.Count) -ForegroundColor Yellow
    Write-Host ("  Report saved     : {0}" -f $fullPath) -ForegroundColor Green
    if (-not $SkipLaunch) {
        Write-Host "  Opening report in your default browser..." -ForegroundColor Cyan
        try { Start-Process -FilePath $fullPath -ErrorAction Stop | Out-Null }
        catch { throw "Report saved to '$fullPath', but automatic launch failed: $($_.Exception.Message)" }
    }
    Write-Host "  Scan complete. Review the report's coverage notes.`n" -ForegroundColor Cyan
    $summary = [pscustomobject]@{
        ReportPath = $fullPath
        EvidenceCount = $inventory.Findings.Count
        DistinctNameCount = @($inventory.Findings | Select-Object -ExpandProperty Name -Unique).Count
        WarningCount = $inventory.Warnings.Count
        CatalogVersion = if ($inventory.Catalog) { $inventory.Catalog.Version } else { $script:AiCatalogMeta.Version }
        CatalogSource = if ($inventory.Catalog) { $inventory.Catalog.Source } else { $script:AiCatalogMeta.Source }
        Findings = $inventory.Findings.ToArray()
    }
    return $summary
}

# Backward-compatible aliases for the previous plural function names.
Set-Alias -Name Get-AiChromiumExtensionStates -Value Get-AiChromiumExtensionState -Scope Script
Set-Alias -Name Read-AiChromiumExtensions -Value Read-AiChromiumExtension -Scope Script
Set-Alias -Name Get-AiFirefoxExtensionStates -Value Get-AiFirefoxExtensionState -Scope Script
Set-Alias -Name Read-AiFirefoxExtensions -Value Read-AiFirefoxExtension -Scope Script
Set-Alias -Name Read-AiShortcuts -Value Read-AiShortcut -Scope Script

if ($MyInvocation.InvocationName -ne '.') {
    $result = Invoke-AiDeviceReport -Path $OutputPath -SkipLaunch:$NoLaunch -RequestElevation:$Elevate `
        -EmitResult:$PassThru -CatalogFile $CatalogPath -RefreshCatalog:$UpdateCatalog `
        -RemoteCatalogUri $CatalogUri -CatalogFileExplicit $script:AiCatalogPathExplicit
    if ($PassThru) { $result }
}
