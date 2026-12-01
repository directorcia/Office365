#requires -Version 5.1
$scriptPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'ai-shadow-report.ps1'
. $scriptPath

# Stubs for Microsoft.Graph.Authentication when the module is not loaded in the test session.
foreach ($stubCmd in @('Connect-MgGraph', 'Invoke-MgGraphRequest', 'Get-MgContext', 'Disconnect-MgGraph')) {
    if (-not (Get-Command $stubCmd -ErrorAction SilentlyContinue)) {
        Set-Item -Path "Function:\global:$stubCmd" -Value { param() }
    }
}

Describe 'Script help and catalog loading, merge, online refresh, and offline fallback' {
    It 'exposes complete comment-based help for Get-Help' {
        $help = Get-Help $scriptPath -Full
        $help.Synopsis | Should Match 'Shadow AI'
        (@($help.parameters.parameter).Count -ge 12) | Should Be $true
    }

    It 'loads and merges the repository sidecar ai-apps-catalog.json cleanly' {
        $repoCatalog = Join-Path (Split-Path -Parent $PSScriptRoot) 'ai-apps-catalog.json'
        $warnings = [System.Collections.Generic.List[string]]::new()
        $catalog = Initialize-AiShadowCatalog -Path $repoCatalog -WarningList $warnings
        $catalog.Version | Should Be '2026.11.30'
        $warnings.Count | Should Be 0
        $catalog.RuleCount | Should Be $script:ShadowBuiltInProducts.Count
    }

    It 'falls back to built-in offline catalog when CatalogPath does not exist' {
        $missing = Join-Path $TestDrive 'missing-catalog.json'
        $warnings = [System.Collections.Generic.List[string]]::new()
        $catalog = Initialize-AiShadowCatalog -Path $missing -PathExplicit $true -WarningList $warnings -WarningAction SilentlyContinue
        $catalog.Version | Should Be $script:ShadowBuiltInCatalogVersion
        $catalog.Source | Should Be 'Built-in offline catalog'
        $warnings.Count | Should Be 1
        (Get-AiAppClassification -AppName 'ChatGPT' -Domains @('chatgpt.com') -Catalog $catalog).Confidence |
            Should Be 'Known AI-capable product'
    }

    Context 'Online catalog refresh' {
        It 'downloads, caches, and merges remote catalog rules when RefreshOnline is specified' {
            Mock Invoke-AiCatalogDownload {
                '{"version":"2027.02.01-remote","products":[{"product":"Contoso GenAI","pattern":"\\bcontoso-genai\\b"}]}'
            }
            $cachePath = Join-Path $TestDrive 'cache\ai-apps-catalog.json'
            $warnings = [System.Collections.Generic.List[string]]::new()
            $catalog = Initialize-AiShadowCatalog -Path $cachePath -RefreshOnline -Uri 'https://example.test/catalog.json' -WarningList $warnings
            $catalog.Version | Should Be '2027.02.01-remote'
            Test-Path -LiteralPath $cachePath | Should Be $true
            $warnings.Count | Should Be 0
            (Get-AiAppClassification -AppName 'contoso-genai-portal' -Domains @() -Catalog $catalog).Products |
                Should Be 'Contoso GenAI'
            (Get-AiAppClassification -AppName 'Claude' -Domains @() -Catalog $catalog).Products |
                Should Be 'Claude'
        }
    }

    It 'rejects non-HTTPS or credentialed catalog download URLs' {
        { Invoke-AiCatalogDownload -Uri 'http://insecure.example.test/catalog.json' } | Should Throw 'HTTPS'
        { Invoke-AiCatalogDownload -Uri 'https://user:pass@example.test/catalog.json' } | Should Throw 'HTTPS'
    }
}

Describe 'Shadow AI app classification accuracy' {
    BeforeAll {
        $script:testCatalog = Initialize-AiShadowCatalog -Path ''
    }

    It 'matches anchored catalog product names even when domains are also present' {
        foreach ($case in @(
            @{ Name = 'Cursor'; Domains = @('cursor.com'); Product = 'Cursor' },
            @{ Name = 'Notion'; Domains = @('notion.so'); Product = 'Notion' },
            @{ Name = 'Poe'; Domains = @('poe.com'); Product = 'Poe' },
            @{ Name = 'Jasper'; Domains = @('jasper.ai'); Product = 'Jasper' },
            @{ Name = 'Granola'; Domains = @('granola.ai'); Product = 'Granola' },
            @{ Name = 'Pinokio'; Domains = @('pinokio.computer'); Product = 'Pinokio' }
        )) {
            $res = Get-AiAppClassification -AppName $case.Name -Domains $case.Domains -Catalog $script:testCatalog
            $res.Confidence | Should Be 'Known AI-capable product'
            $res.Products | Should Be $case.Product
        }
    }

    It 'matches cloud AI subdomains without false positives on shared parent domains' {
        $gemini = Get-AiAppClassification -AppName 'Web Service' -Domains @('gemini.google.com') -Catalog $script:testCatalog
        $gemini.Confidence | Should Be 'Known AI-capable product'
        $gemini.Products | Should Be 'Google Gemini'

        $apiAnthropic = Get-AiAppClassification -AppName 'API Gateway' -Domains @('api.anthropic.com') -Catalog $script:testCatalog
        $apiAnthropic.Confidence | Should Be 'Known AI-capable product'
        $apiAnthropic.Products | Should Be 'Claude'

        $googleDrive = Get-AiAppClassification -AppName 'Google Drive' -Domains @('drive.google.com') -Category 'cloudStorage' -Catalog $script:testCatalog
        $googleDrive.Confidence | Should Be 'No AI match'

        $msLogin = Get-AiAppClassification -AppName 'Microsoft Sign-In' -Domains @('login.microsoft.com') -Category 'security' -Catalog $script:testCatalog
        $msLogin.Confidence | Should Be 'No AI match'
    }

    It 'classifies Defender for Cloud Apps evolvable AI categories as Known AI-capable product' {
        foreach ($cat in @('generativeAi', 'aiModelProvider', 'mcpServer', 'clientAiApp')) {
            $res = Get-AiAppClassification -AppName 'Novel Enterprise Agent' -Domains @('agent.contoso.example') -Category $cat -Catalog $script:testCatalog
            $res.Confidence | Should Be 'Known AI-capable product'
            $res.Products | Should Be 'Novel Enterprise Agent'
            $res.Evidence | Should Match "Defender category: $cat"
        }
    }

    It 'flags keyword-only AI apps as Possible AI product' {
        $res = Get-AiAppClassification -AppName 'Acme AI Assistant' -Domains @('acme.example') -Category 'productivity' -Catalog $script:testCatalog
        $res.Confidence | Should Be 'Possible AI product'
    }
}

Describe 'CSV safety, Graph pagination guards, and atomic file publishing' {
    It 'neutralizes formula injection prefixes and embedded newlines in CSV text' {
        ConvertTo-SafeCsvText '=SUM(A1:A2)' | Should Be "'=SUM(A1:A2)"
        ConvertTo-SafeCsvText '  +cmd|'' /C calc''!A0' | Should Be "'  +cmd|' /C calc'!A0"
        ConvertTo-SafeCsvText "`r`n@malicious" | Should Be "' @malicious"
        ConvertTo-SafeCsvText "Line1`r`nLine2" | Should Be 'Line1 Line2'
        ConvertTo-SafeCsvText $null | Should Be ''
    }

    It 'sends Prefer include-unknown-enum-members header and enforces Graph URL safety' {
        $script:capturedHeaders = $null
        Mock Invoke-MgGraphRequest {
            $script:capturedHeaders = $Headers
            [pscustomobject]@{
                value = @([pscustomobject]@{ id = 'item-1' })
            }
        }

        $items = @(Get-GraphCollection -Uri 'https://graph.microsoft.com/beta/security/dataDiscovery/cloudAppDiscovery/uploadedStreams' -AllowedHost 'graph.microsoft.com')
        $items.Count | Should Be 1
        $script:capturedHeaders['Prefer'] | Should Be 'include-unknown-enum-members'

        { Get-GraphCollection -Uri 'http://graph.microsoft.com/beta/test' -AllowedHost 'graph.microsoft.com' } | Should Throw 'Refusing'
        { Get-GraphCollection -Uri 'https://evil.example.com/beta/test' -AllowedHost 'graph.microsoft.com' } | Should Throw 'Refusing'
    }

    It 'detects repeated pagination loops' {
        Mock Invoke-GraphRequestWithRetry {
            [pscustomobject]@{
                value             = @([pscustomobject]@{ id = '1' })
                '@odata.nextLink' = 'https://graph.microsoft.com/beta/loop'
            }
        }
        { Get-GraphCollection -Uri 'https://graph.microsoft.com/beta/loop' -AllowedHost 'graph.microsoft.com' } | Should Throw 'repeated pagination URL'
    }

    It 'publishes staged files cleanly and refuses to overwrite existing files' {
        $staged = Join-Path $TestDrive 'staged.tmp'
        $dest = Join-Path $TestDrive 'published.csv'
        'header' | Set-Content -LiteralPath $staged
        Publish-StagedFile -StagedPath $staged -DestinationPath $dest
        Test-Path -LiteralPath $dest | Should Be $true
        Test-Path -LiteralPath $staged | Should Be $false

        $staged2 = Join-Path $TestDrive 'staged2.tmp'
        'header2' | Set-Content -LiteralPath $staged2
        { Publish-StagedFile -StagedPath $staged2 -DestinationPath $dest } | Should Throw 'Refusing to overwrite'
    }

    It 'exports populated and header-only CSVs without #TYPE metadata or obsolete-parameter warnings' {
        $WarningPreference = 'Stop'
        $tmpl = [pscustomobject][ordered]@{ ColA = ''; ColB = '' }
        $populatedPath = Join-Path $TestDrive 'pop.csv'
        $emptyPath = Join-Path $TestDrive 'empty.csv'

        Export-ReportCsv -Rows @([pscustomobject][ordered]@{ ColA = '1'; ColB = '2' }) -Template $tmpl -Path $populatedPath
        Export-ReportCsv -Rows @() -Template $tmpl -Path $emptyPath

        @(Get-Content -LiteralPath $populatedPath)[0] | Should Not Match '^#TYPE'
        @(Get-Content -LiteralPath $emptyPath)[0] | Should Match 'ColA'
        @(Get-Content -LiteralPath $emptyPath).Count | Should Be 1
    }
}

Describe 'End-to-end mocked Shadow AI report generation' {
    BeforeEach {
        Mock Get-MgContext {
            [pscustomobject]@{
                TenantId    = '00000000-0000-0000-0000-000000000001'
                Environment = 'Global'
                Account     = 'admin@contoso.com'
                Scopes      = @('CloudApp-Discovery.Read.All')
            }
        }
        Mock Invoke-MgGraphRequest {
            if ($Uri -like '*/uploadedStreams') {
                return [pscustomobject]@{
                    value = @(
                        [pscustomobject]@{
                            id                       = 'stream-mde'
                            displayName              = 'Defender Endpoints'
                            logDataProvider          = 'windowsDefenderAtp'
                            lastDataReceivedDateTime = '2026-11-30T00:00:00Z'
                            anonymizeUserData        = $false
                            supportedTrafficTypes    = @('uploadBytes', 'downloadBytes')
                            supportedEntityTypes     = @('userName', 'ipAddress')
                        }
                    )
                }
            }
            if ($Uri -like '*aggregatedAppsDetails*') {
                if ($Uri -like '*/users') {
                    return [pscustomobject]@{
                        value = @(
                            [pscustomobject]@{ userIdentifier = 'alice@contoso.com' },
                            [pscustomobject]@{ userIdentifier = '=bob@contoso.com' }
                        )
                    }
                }
                return [pscustomobject]@{
                    value = @(
                        [pscustomobject]@{
                            id                            = 'app-cursor'
                            displayName                   = 'Cursor'
                            domains                       = @('cursor.com')
                            category                      = 'generativeAi'
                            tags                          = @('Unsanctioned')
                            riskScore                     = 8
                            uploadNetworkTrafficInBytes   = 1048576
                            downloadNetworkTrafficInBytes = 2097152
                            transactionCount              = 42
                            userCount                     = 2
                            ipAddressCount                = 1
                            lastSeenDateTime              = '2026-11-29T12:00:00Z'
                        },
                        [pscustomobject]@{
                            id                            = 'app-mcp'
                            displayName                   = 'Contoso MCP Bridge'
                            domains                       = @('mcp.contoso.internal')
                            category                      = 'mcpServer'
                            tags                          = @('Monitored')
                            riskScore                     = 6
                            uploadNetworkTrafficInBytes   = 4096
                            downloadNetworkTrafficInBytes = 8192
                            transactionCount              = 10
                            userCount                     = 0
                            ipAddressCount                = 1
                            lastSeenDateTime              = '2026-11-29T10:00:00Z'
                        },
                        [pscustomobject]@{
                            id                            = 'app-box'
                            displayName                   = 'Box'
                            domains                       = @('box.com')
                            category                      = 'cloudStorage'
                            tags                          = @('Sanctioned')
                            riskScore                     = 2
                            uploadNetworkTrafficInBytes   = 500
                            downloadNetworkTrafficInBytes = 1000
                            transactionCount              = 5
                            userCount                     = 1
                            ipAddressCount                = 1
                            lastSeenDateTime              = '2026-11-28T09:00:00Z'
                        }
                    )
                }
            }
            throw "Unexpected Graph URI in mock: $Uri"
        }
    }

    It 'exports Apps CSV, Users CSV, and HTML report with AIOnly filtering and PassThru summary' {
        $outDir = Join-Path $TestDrive 'out-aionly'
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null

        $summary = Invoke-AiShadowReport `
            -ReportDays 30 `
            -GraphEnvironment 'Global' `
            -DestinationDirectory $outDir `
            -CatalogFile (Join-Path (Split-Path -Parent $PSScriptRoot) 'ai-apps-catalog.json') `
            -FilterAiOnly `
            -SkipLaunch `
            -EmitResult `
            -WarningAction SilentlyContinue

        $summary.TotalDiscoveredApps | Should Be 3
        $summary.ExportedAppCount | Should Be 2
        $summary.KnownAiAppCount | Should Be 2
        $summary.UnsanctionedAiCount | Should Be 1
        $summary.UserAssociationCount | Should Be 2

        Test-Path -LiteralPath $summary.AppReportPath | Should Be $true
        Test-Path -LiteralPath $summary.UserReportPath | Should Be $true
        Test-Path -LiteralPath $summary.HtmlReportPath | Should Be $true

        $appsCsv = @(Import-Csv -LiteralPath $summary.AppReportPath)
        $appsCsv.Count | Should Be 2
        $appsCsv[0].AppName | Should Be 'Cursor'
        $appsCsv[0].TotalBytes | Should Be '3145728'
        $appsCsv[1].Category | Should Be 'mcpServer'

        $usersCsv = @(Import-Csv -LiteralPath $summary.UserReportPath)
        $usersCsv.Count | Should Be 2
        $usersCsv[0].AiConfidence | Should Be 'Known AI-capable product'
        $usersCsv[0].SanctionStatus | Should Be 'Unsanctioned'
        $usersCsv[1].UserIdentifier | Should Be "'=bob@contoso.com"

        $html = Get-Content -LiteralPath $summary.HtmlReportPath -Raw
        $html | Should Match 'Shadow AI &amp; Cloud Discovery report'
        $html | Should Match 'Cursor'
        $html | Should Match 'Contoso MCP Bridge'
    }

    It 'automatically launches the HTML report in the default browser upon completion' {
        $script:launchedPath = $null
        Mock Start-Process { $script:launchedPath = $FilePath }
        $outDir = Join-Path $TestDrive 'out-autolaunch'
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null

        $summary = Invoke-AiShadowReport `
            -ReportDays 30 `
            -GraphEnvironment 'Global' `
            -DestinationDirectory $outDir `
            -CatalogFile (Join-Path (Split-Path -Parent $PSScriptRoot) 'ai-apps-catalog.json') `
            -EmitResult `
            -WarningAction SilentlyContinue

        $script:launchedPath | Should Be $summary.HtmlReportPath
        Test-Path -LiteralPath $summary.HtmlReportPath | Should Be $true
    }

    It 'preserves all saved CSV and HTML reports when browser launch fails' {
        Mock Start-Process { throw 'No default browser registered' }
        $outDir = Join-Path $TestDrive 'out-launchfail'
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null

        $summary = Invoke-AiShadowReport `
            -ReportDays 30 `
            -GraphEnvironment 'Global' `
            -DestinationDirectory $outDir `
            -CatalogFile (Join-Path (Split-Path -Parent $PSScriptRoot) 'ai-apps-catalog.json') `
            -EmitResult `
            -WarningAction SilentlyContinue

        Test-Path -LiteralPath $summary.AppReportPath | Should Be $true
        Test-Path -LiteralPath $summary.UserReportPath | Should Be $true
        Test-Path -LiteralPath $summary.HtmlReportPath | Should Be $true
        ($summary.Warnings -join ' ') | Should Match 'automatic browser launch failed'
    }

    It 'handles multiple streams and FilterAiUsersOnly while recording stream overlap notice' {
        Mock Invoke-MgGraphRequest {
            if ($Uri -like '*/uploadedStreams') {
                return [pscustomobject]@{
                    value = @(
                        [pscustomobject]@{
                            id                       = 'stream-1'
                            displayName              = 'Defender Endpoints'
                            logDataProvider          = 'windowsDefenderAtp'
                            lastDataReceivedDateTime = '2026-11-30T01:00:00Z'
                            anonymizeUserData        = $false
                            supportedTrafficTypes    = @('uploadBytes', 'downloadBytes')
                            supportedEntityTypes     = @('userName')
                        },
                        [pscustomobject]@{
                            id                       = 'stream-2'
                            displayName              = 'Firewall Logs'
                            logDataProvider          = 'paloAlto'
                            lastDataReceivedDateTime = '2026-11-29T23:00:00Z'
                            anonymizeUserData        = $false
                            supportedTrafficTypes    = @('uploadBytes', 'downloadBytes')
                            supportedEntityTypes     = @('userName')
                        }
                    )
                }
            }
            if ($Uri -like '*/users') {
                if ($Uri -like '*app-box*') {
                    throw 'Non-AI app user endpoint should not be queried under FilterAiUsersOnly'
                }
                return [pscustomobject]@{
                    value = @([pscustomobject]@{ userIdentifier = 'alice@contoso.com' })
                }
            }
            return [pscustomobject]@{
                value = @(
                    [pscustomobject]@{
                        id                            = 'app-chatgpt'
                        displayName                   = 'ChatGPT'
                        domains                       = @('chatgpt.com')
                        category                      = 'generativeAi'
                        tags                          = @('Unsanctioned')
                        riskScore                     = 7
                        uploadNetworkTrafficInBytes   = 2048
                        downloadNetworkTrafficInBytes = 4096
                        transactionCount              = 10
                        userCount                     = 1
                        ipAddressCount                = 1
                        lastSeenDateTime              = '2026-11-30T00:00:00Z'
                    },
                    [pscustomobject]@{
                        id                            = 'app-box'
                        displayName                   = 'Box'
                        domains                       = @('box.com')
                        category                      = 'cloudStorage'
                        tags                          = @('Sanctioned')
                        riskScore                     = 2
                        uploadNetworkTrafficInBytes   = 1024
                        downloadNetworkTrafficInBytes = 1024
                        transactionCount              = 5
                        userCount                     = 3
                        ipAddressCount                = 1
                        lastSeenDateTime              = '2026-11-30T00:00:00Z'
                    }
                )
            }
        }

        $outDir = Join-Path $TestDrive 'out-multistream'
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null

        $summary = Invoke-AiShadowReport `
            -ReportDays 30 `
            -GraphEnvironment 'Global' `
            -DestinationDirectory $outDir `
            -CatalogFile (Join-Path (Split-Path -Parent $PSScriptRoot) 'ai-apps-catalog.json') `
            -FilterAiUsersOnly `
            -SkipLaunch `
            -EmitResult

        $summary.StreamCount | Should Be 2
        $summary.ExportedAppCount | Should Be 4
        $summary.KnownAiAppCount | Should Be 2
        $summary.UserAssociationCount | Should Be 2
        ($summary.Warnings -join ' ') | Should Match 'overlapping traffic'
    }

    It 'honors WhatIf without calling Graph or creating files' {
        $outDir = Join-Path $TestDrive 'out-whatif'
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null

        Invoke-AiShadowReport -ReportDays 30 -DestinationDirectory $outDir -WhatIf | Out-Null
        @(Get-ChildItem -LiteralPath $outDir).Count | Should Be 0
    }
}

Describe 'Non-Microsoft AI detection and HTML report filtering' {
    BeforeAll {
        $script:testCatalog = Initialize-AiShadowCatalog -Path ''
    }

    It 'classifies copilot.cloud.microsoft as Microsoft / GitHub Copilot and recognizes Microsoft / M365 AI apps' {
        $m365Copilot = Get-AiAppClassification -AppName 'Web Service' -Domains @('copilot.cloud.microsoft') -Catalog $script:testCatalog
        $m365Copilot.Confidence | Should Be 'Known AI-capable product'
        $m365Copilot.Products | Should Be 'Microsoft / GitHub Copilot'

        foreach ($msCase in @(
            @{ Name = 'Microsoft Copilot'; Domains = 'copilot.microsoft.com'; Confidence = 'Known AI-capable product'; Products = 'Microsoft / GitHub Copilot' },
            @{ Name = 'Microsoft 365 Copilot'; Domains = 'copilot.cloud.microsoft; m365.cloud.microsoft'; Confidence = 'Known AI-capable product'; Products = 'Microsoft / GitHub Copilot' },
            @{ Name = 'Copilot'; Domains = ''; Confidence = 'Known AI-capable product'; Products = 'Microsoft / GitHub Copilot' },
            @{ Name = 'Copilot Studio'; Domains = 'copilotstudio.microsoft.com'; Confidence = 'Known AI-capable product'; Products = 'Microsoft / GitHub Copilot' },
            @{ Name = 'Security Copilot'; Domains = ''; Confidence = 'Known AI-capable product'; Products = 'Microsoft / GitHub Copilot' },
            @{ Name = 'Microsoft Editor'; Domains = 'office.com'; Confidence = 'Known AI-capable product'; Products = 'Microsoft Editor' },
            @{ Name = 'Azure OpenAI Service'; Domains = 'openai.azure.com'; Confidence = 'Known AI-capable product'; Products = 'ChatGPT' },
            @{ Name = 'GitHub Copilot'; Domains = 'githubcopilot.com; github.com'; Confidence = 'Known AI-capable product'; Products = 'Microsoft / GitHub Copilot' }
        )) {
            (Test-MicrosoftAiApp -AppName $msCase.Name -Domains $msCase.Domains -AiConfidence $msCase.Confidence -AiProducts $msCase.Products) |
                Should Be $true
        }
    }

    It 'does not misclassify third-party Copilot-named apps, Azure-hosted Shadow AI, or non-AI Microsoft apps as Microsoft AI' {
        foreach ($nonMsCase in @(
            @{ Name = 'Final Round AI Interview Copilot'; Domains = 'finalroundai.com'; Confidence = 'Known AI-capable product'; Products = 'Microsoft / GitHub Copilot' },
            @{ Name = 'Copilot'; Domains = 'roguecopilot.io'; Confidence = 'Known AI-capable product'; Products = 'Microsoft / GitHub Copilot' },
            @{ Name = 'ShadowBot AI'; Domains = 'shadowbot.azurewebsites.net'; Confidence = 'Possible AI product'; Products = '' },
            @{ Name = 'ChatGPT'; Domains = 'chatgpt.com; openai.com'; Confidence = 'Known AI-capable product'; Products = 'ChatGPT' },
            @{ Name = 'Microsoft SharePoint'; Domains = 'contoso.sharepoint.com'; Confidence = 'No AI match'; Products = '' }
        )) {
            (Test-MicrosoftAiApp -AppName $nonMsCase.Name -Domains $nonMsCase.Domains -AiConfidence $nonMsCase.Confidence -AiProducts $nonMsCase.Products) |
                Should Be $false
        }
    }

    It 'renders Non-Microsoft AI summary card, scope filters, row data attributes, and non-Microsoft user row priority' {
        $appRows = @(
            [pscustomobject]@{
                StreamId = 's1'; StreamName = 'Defender Endpoints'; AppId = 'a-copilot'; AppName = 'Microsoft 365 Copilot'
                Domains = 'copilot.cloud.microsoft'; AiConfidence = 'Known AI-capable product'; AiProducts = 'Microsoft / GitHub Copilot'
                AiEvidence = 'Catalog/domain match'; Category = 'generativeAi'; SanctionStatus = 'Not tagged'
                RiskScore = 2; UploadBytes = 1024; DownloadBytes = 2048; TotalBytes = 3072; UserCount = 505
            },
            [pscustomobject]@{
                StreamId = 's1'; StreamName = 'Defender Endpoints'; AppId = 'a-chatgpt'; AppName = 'ChatGPT'
                Domains = 'chatgpt.com'; AiConfidence = 'Known AI-capable product'; AiProducts = 'ChatGPT'
                AiEvidence = 'Catalog/domain match'; Category = 'generativeAi'; SanctionStatus = 'Unsanctioned'
                RiskScore = 8; UploadBytes = 4096; DownloadBytes = 8192; TotalBytes = 12288; UserCount = 1
            },
            [pscustomobject]@{
                StreamId = 's1'; StreamName = 'Defender Endpoints'; AppId = 'a-claude'; AppName = 'Claude'
                Domains = 'claude.ai'; AiConfidence = 'Known AI-capable product'; AiProducts = 'Claude'
                AiEvidence = 'Catalog/domain match'; Category = 'generativeAi'; SanctionStatus = 'Sanctioned'
                RiskScore = 4; UploadBytes = 512; DownloadBytes = 1024; TotalBytes = 1536; UserCount = 1
            },
            [pscustomobject]@{
                StreamId = 's1'; StreamName = 'Defender Endpoints'; AppId = 'a-box'; AppName = 'Box'
                Domains = 'box.com'; AiConfidence = 'No AI match'; AiProducts = ''
                AiEvidence = 'No match'; Category = 'cloudStorage'; SanctionStatus = 'Sanctioned'
                RiskScore = 2; UploadBytes = 100; DownloadBytes = 200; TotalBytes = 300; UserCount = 1
            }
        )

        $userRows = [System.Collections.Generic.List[object]]::new()
        for ($i = 1; $i -le 505; $i++) {
            $userRows.Add([pscustomobject]@{
                StreamId = 's1'; StreamName = 'Defender Endpoints'; AppId = 'a-copilot'; AppName = 'Microsoft 365 Copilot'
                AiConfidence = 'Known AI-capable product'; AiProducts = 'Microsoft / GitHub Copilot'; SanctionStatus = 'Not tagged'
                UserIdentifier = "copilot-user-$i@contoso.com"; AnonymizeUserData = $false
            })
        }
        $userRows.Add([pscustomobject]@{
            StreamId = 's1'; StreamName = 'Defender Endpoints'; AppId = 'a-chatgpt'; AppName = 'ChatGPT'
            AiConfidence = 'Known AI-capable product'; AiProducts = 'ChatGPT'; SanctionStatus = 'Unsanctioned'
            UserIdentifier = 'shadow-user@contoso.com'; AnonymizeUserData = $false
        })

        $streams = @([pscustomobject]@{
            StreamName = 'Defender Endpoints'; StreamId = 's1'; Provider = 'windowsDefenderAtp'
            LastDataReceived = '2026-11-30T00:00:00Z'; DiscoveredApps = 4; Status = 'Scanned'
        })

        $html = ConvertTo-ShadowReportHtml `
            -AppRows $appRows `
            -UserRows $userRows.ToArray() `
            -Streams $streams `
            -Warnings @() `
            -Catalog $script:testCatalog `
            -TenantId '00000000-0000-0000-0000-000000000001' `
            -EnvironmentName 'Global' `
            -PeriodDays 30 `
            -AiOnlyFilter $false `
            -UsersSkipped $false `
            -AppsCsvLeaf 'apps.csv' `
            -UsersCsvLeaf 'users.csv' `
            -Started ([datetime]'2026-12-01T10:00:00Z') `
            -Finished ([datetime]'2026-12-01T10:00:05Z')

        $html | Should Match '<span class="number">2</span>Non-Microsoft AI matches'
        $html | Should Match 'id="ai-scope"'
        $html | Should Match 'id="user-ai-scope"'
        $html | Should Match 'value="non-ms-ai"'
        $html | Should Match 'value="unapproved-ai"'
        $html | Should Match 'value="ms-ai"'
        $html | Should Match '<tr data-ai="true" data-ms-ai="true" data-sanctioned="false" data-unsanctioned="false"><td><strong>Microsoft 365 Copilot</strong>'
        $html | Should Match '<tr data-ai="true" data-ms-ai="false" data-sanctioned="false" data-unsanctioned="true"><td><strong>ChatGPT</strong>'
        $html | Should Match '<tr data-ai="true" data-ms-ai="false" data-sanctioned="true" data-unsanctioned="false"><td><strong>Claude</strong>'
        $html | Should Match '<tr data-ai="false" data-ms-ai="false" data-sanctioned="true" data-unsanctioned="false"><td><strong>Box</strong>'
        $html | Should Match 'shadow-user@contoso\.com'
    }
}

