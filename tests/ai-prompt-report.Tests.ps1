#requires -Version 5.1
$scriptPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'ai-prompt-report.ps1'
. $scriptPath

# Stubs for Microsoft.Graph.Authentication when the module is not loaded in the test session.
foreach ($stubCmd in @('Connect-MgGraph', 'Invoke-MgGraphRequest', 'Get-MgContext', 'Disconnect-MgGraph')) {
    if (-not (Get-Command $stubCmd -ErrorAction SilentlyContinue)) {
        Set-Item -Path "Function:\global:$stubCmd" -Value { param() }
    }
}

Describe 'Script help, Graph URI guards, body parsing, and Purview audit parsing' {
    It 'exposes complete comment-based help for Get-Help' {
        $help = Get-Help $scriptPath -Full
        $help.Synopsis | Should Match 'Purview'
        (@($help.parameters.parameter).Count -ge 20) | Should Be $true
    }

    It 'enforces HTTPS and expected Graph host on requests and detects pagination loops' {
        { Assert-SafeGraphUri -Uri 'http://graph.microsoft.com/v1.0/users' -AllowedHost 'graph.microsoft.com' } | Should Throw 'Refusing'
        { Assert-SafeGraphUri -Uri 'https://attacker.example.com/v1.0/users' -AllowedHost 'graph.microsoft.com' } | Should Throw 'Refusing'
        { Assert-SafeGraphUri -Uri 'https://user:pass@graph.microsoft.com/v1.0/users' -AllowedHost 'graph.microsoft.com' } | Should Throw 'Refusing'

        Mock Invoke-GraphRequestWithRetry {
            [pscustomobject]@{
                value             = @([pscustomobject]@{ id = '1' })
                '@odata.nextLink' = 'https://graph.microsoft.com/v1.0/loop'
            }
        }
        { Get-GraphCollection -Uri 'https://graph.microsoft.com/v1.0/loop' -AllowedHost 'graph.microsoft.com' } | Should Throw 'repeated pagination URL'
    }

    It 'extracts clean text from plain text, HTML bodies, and AdaptiveCard attachments' {
        $htmlBody = [pscustomobject]@{
            contentType = 'html'
            content     = '<p>Summarize &amp; compare Q4 numbers<attachment id="att-1"></attachment></p><p>Include variance</p>'
        }
        $parsedHtml = ConvertFrom-InteractionBody -Body $htmlBody -Attachments @()
        $parsedHtml | Should Match 'Summarize & compare Q4 numbers'
        $parsedHtml | Should Match 'Include variance'
        $parsedHtml | Should Not Match '<attachment'

        $cardJson = '{"type":"AdaptiveCard","version":"1.0","body":[{"type":"TextBlock","text":"Raw markdown"},{"type":"TextBlock","id":"MessageTextField","text":"Clean AdaptiveCard response text"}]}'
        $emptyBody = [pscustomobject]@{ contentType = 'html'; content = '<attachment id="card1"></attachment>' }
        $attachments = @([pscustomobject]@{ contentType = 'application/vnd.microsoft.card.adaptive'; content = $cardJson })
        (ConvertFrom-InteractionBody -Body $emptyBody -Attachments $attachments) | Should Be 'Clean AdaptiveCard response text'
    }

    It 'parses Purview CopilotInteraction and AIAppInteraction audit records including labels, web search, and risk flags' {
        $labelMap = @{
            'f41ab342-8706-4188-bd11-ebb85995028c' = 'Confidential - Finance'
        }
        $auditRecords = @(
            [pscustomobject]@{
                id                 = 'audit-rec-1'
                createdDateTime    = '2026-11-30T10:15:00Z'
                auditLogRecordType = 'CopilotInteraction'
                operation          = 'CopilotInteraction'
                service            = 'Copilot'
                userId             = '11111111-2222-3333-4444-555555555555'
                userPrincipalName  = 'alice@contoso.com'
                clientIp           = '203.0.113.10'
                auditData          = [pscustomobject]@{
                    ClientRegion     = 'AU'
                    AppIdentity      = 'Copilot.MicrosoftCopilot.BizChat'
                    CopilotEventData = [pscustomobject]@{
                        AppHost           = 'BizChat'
                        ThreadId          = '19:thread-abc@thread.v2'
                        AISystemPlugin    = @([pscustomobject]@{ Id = 'BingWebSearch'; Name = 'BuiltIn' })
                        AccessedResources = @(
                            [pscustomobject]@{
                                Name               = 'BoardPack.pptx'
                                SiteUrl            = 'https://contoso.sharepoint.com/sites/Board/BoardPack.pptx'
                                Type               = 'pptx'
                                Action             = 'Read'
                                SensitivityLabelId = 'f41ab342-8706-4188-bd11-ebb85995028c'
                                Status             = 'Success'
                                XPIADetected       = $true
                            }
                        )
                        Messages          = @(
                            [pscustomobject]@{ Id = 'msg-prompt-1'; isPrompt = $true; JailbreakDetected = $true },
                            [pscustomobject]@{ Id = 'msg-resp-1'; isPrompt = $false }
                        )
                    }
                }
            }
        )

        $parsed = @(ConvertFrom-PurviewAuditRecord -Records $auditRecords -SensitivityLabelMap $labelMap)
        $parsed.Count | Should Be 1
        $parsed[0].PromptMessageId | Should Be 'msg-prompt-1'
        $parsed[0].WebSearchUsed | Should Be $true
        $parsed[0].JailbreakDetected | Should Be $true
        $parsed[0].XpiaDetected | Should Be $true
        $parsed[0].SensitivityLabels[0] | Should Be 'Confidential - Finance'
        $parsed[0].AccessedResources[0].name | Should Be 'BoardPack.pptx'
    }
}

Describe 'End-to-end mocked Purview + Graph AI Prompt Report generation' {
    BeforeEach {
        $script:pollCounter = 0
        Mock Invoke-ReportWait {}
        Mock Get-MgContext {
            [pscustomobject]@{
                TenantId    = '00000000-0000-0000-0000-000000000099'
                Environment = 'Global'
                AuthType    = 'AppOnly'
                ClientId    = '99999999-8888-7777-6666-555555555555'
                Scopes      = @('AuditLogsQuery.Read.All', 'AiEnterpriseInteraction.Read.All', 'User.Read.All')
            }
        }
        Mock Invoke-MgGraphRequest {
            if ($Method -eq 'GET' -and $Uri -like '*/security/auditLog/queries[?]*') {
                return [pscustomobject]@{ value = @() }
            }
            if ($Method -eq 'POST' -and $Uri -like '*/security/auditLog/queries') {
                return [pscustomobject]@{
                    id     = 'query-guid-1234'
                    status = 'running'
                }
            }
            if ($Method -eq 'GET' -and $Uri -like '*/security/auditLog/queries/query-guid-1234') {
                $script:pollCounter++
                return [pscustomobject]@{
                    id                         = 'query-guid-1234'
                    status                     = if ($script:pollCounter -ge 1) { 'succeeded' } else { 'running' }
                    isRecordCountLimitExceeded = $false
                }
            }
            if ($Method -eq 'GET' -and $Uri -like '*/security/auditLog/queries/query-guid-1234/records*') {
                return [pscustomobject]@{
                    value = @(
                        [pscustomobject]@{
                            id                 = 'purview-1'
                            createdDateTime    = '2026-11-30T14:00:00Z'
                            auditLogRecordType = 'CopilotInteraction'
                            operation          = 'CopilotInteraction'
                            service            = 'Copilot'
                            userId             = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee'
                            userPrincipalName  = 'alice@contoso.com'
                            auditData          = [pscustomobject]@{
                                AppIdentity      = 'Copilot.MicrosoftCopilot.Word'
                                CopilotEventData = [pscustomobject]@{
                                    AppHost           = 'Word'
                                    ThreadId          = '19:word-session@thread.v2'
                                    AISystemPlugin    = @()
                                    AccessedResources = @(
                                        [pscustomobject]@{
                                            Name               = 'Strategy2027.docx'
                                            Type               = 'docx'
                                            Action             = 'Read'
                                            SensitivityLabelId = 'lbl-highly-conf'
                                            Status             = 'Success'
                                            XPIADetected       = $false
                                        }
                                    )
                                    Messages          = @(
                                        [pscustomobject]@{ Id = '1732975200001'; isPrompt = $true; JailbreakDetected = $false },
                                        [pscustomobject]@{ Id = '1732975200500'; isPrompt = $false }
                                    )
                                }
                            }
                        },
                        [pscustomobject]@{
                            id                 = 'purview-2'
                            createdDateTime    = '2026-11-30T15:00:00Z'
                            auditLogRecordType = 'AIAppInteraction'
                            operation          = 'AIAppInteraction'
                            service            = 'AIApp'
                            userId             = 'bbbbbbbb-cccc-dddd-eeee-ffffffffffff'
                            userPrincipalName  = 'bob@contoso.com'
                            auditData          = [pscustomobject]@{
                                AppIdentity      = 'AIApp.SaaS.ChatGPT'
                                CopilotEventData = [pscustomobject]@{
                                    AppHost  = 'Edge'
                                    Messages = @(
                                        [pscustomobject]@{ Id = 'ext-msg-1'; isPrompt = $true; JailbreakDetected = $true }
                                    )
                                }
                            }
                        }
                    )
                }
            }
            if ($Uri -like '*/security/informationProtection/sensitivityLabels*') {
                return [pscustomobject]@{
                    value = @(
                        [pscustomobject]@{ id = 'lbl-highly-conf'; name = 'Highly Confidential' }
                    )
                }
            }
            if ($Uri -like '*/v1.0/users/aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee*') {
                return [pscustomobject]@{
                    id                = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee'
                    userPrincipalName = 'alice@contoso.com'
                    displayName       = 'Alice Contoso'
                }
            }
            if ($Uri -like '*/v1.0/users/bbbbbbbb-cccc-dddd-eeee-ffffffffffff*') {
                return [pscustomobject]@{
                    id                = 'bbbbbbbb-cccc-dddd-eeee-ffffffffffff'
                    userPrincipalName = 'bob@contoso.com'
                    displayName       = 'Bob Contoso'
                }
            }
            if ($Uri -like '*/copilot/users/aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee/interactionHistory/getAllEnterpriseInteractions*') {
                return [pscustomobject]@{
                    value = @(
                        [pscustomobject]@{
                            id              = '1732975200001'
                            sessionId       = '19:word-session@thread.v2'
                            requestId       = 'req-pair-1'
                            appClass        = 'IPM.SkypeTeams.Message.Copilot.Word'
                            interactionType = 'userPrompt'
                            createdDateTime = '2026-11-30T14:00:00.120Z'
                            body            = [pscustomobject]@{
                                contentType = 'text'
                                content     = 'Draft an executive summary of <script>alert(1)</script> Strategy2027.docx'
                            }
                            attachments     = @()
                            contexts        = @()
                            links           = @()
                        },
                        [pscustomobject]@{
                            id              = '1732975200500'
                            sessionId       = '19:word-session@thread.v2'
                            requestId       = 'req-pair-1'
                            appClass        = 'IPM.SkypeTeams.Message.Copilot.Word'
                            interactionType = 'aiResponse'
                            createdDateTime = '2026-11-30T14:00:02.500Z'
                            body            = [pscustomobject]@{
                                contentType = 'text'
                                content     = 'Here is the executive summary of your 2027 strategy.'
                            }
                            attachments     = @()
                            contexts        = @()
                            links           = @()
                        }
                    )
                }
            }
            if ($Uri -like '*/copilot/users/bbbbbbbb-cccc-dddd-eeee-ffffffffffff/interactionHistory/getAllEnterpriseInteractions*') {
                return [pscustomobject]@{ value = @() }
            }
            throw "Unexpected Graph URI in mock: [$Method] $Uri"
        }
    }

    It 'correlates Purview audit logs with Graph prompt text, writes JSON and HTML reports, and auto-launches the HTML summary' {
        $script:launchedFile = $null
        Mock Start-Process { $script:launchedFile = $FilePath }

        $outDir = Join-Path $TestDrive 'out-e2e'
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null

        $summary = Invoke-AiPromptReport `
            -ReportDays 7 `
            -WithResponses `
            -GraphEnvironment 'Global' `
            -DestinationDirectory $outDir `
            -EmitResult

        $summary.TotalInteractions | Should Be 2
        $summary.PromptsWithTextCount | Should Be 1
        $summary.MetadataOnlyCount | Should Be 1
        $summary.UniqueUsers | Should Be 2
        $summary.SensitiveResourceInteractions | Should Be 1
        $summary.RiskFlaggedInteractions | Should Be 1
        $summary.PurviewAuditQueryId | Should Be 'query-guid-1234'

        Test-Path -LiteralPath $summary.HtmlReportPath | Should Be $true
        Test-Path -LiteralPath $summary.JsonReportPath | Should Be $true
        $script:launchedFile | Should Be $summary.HtmlReportPath

        # Validate JSON output structure and content
        $rawJsonText = Get-Content -LiteralPath $summary.JsonReportPath -Raw
        $rawJsonText | Should Match '"sensitivityLabels":\s*\['
        $json = $rawJsonText | ConvertFrom-Json
        $json.metadata.tenantId | Should Be '00000000-0000-0000-0000-000000000099'
        $json.summary.totalInteractions | Should Be 2
        @($json.prompts).Count | Should Be 2

        $wordPrompt = @($json.prompts | Where-Object { $_.messageId -eq '1732975200001' })[0]
        $wordPrompt.promptSource | Should Be 'PurviewAndInteractionHistory'
        $wordPrompt.promptText | Should Match 'Strategy2027\.docx'
        $wordPrompt.responseText | Should Match 'executive summary of your 2027 strategy'
        @($wordPrompt.sensitivityLabels)[0] | Should Be 'Highly Confidential'
        $wordPrompt.userDisplayName | Should Be 'Alice Contoso'

        $thirdPartyPrompt = @($json.prompts | Where-Object { $_.purviewAuditRecordId -eq 'purview-2' })[0]
        $thirdPartyPrompt.promptSource | Should Be 'PurviewAuditOnly'
        $thirdPartyPrompt.jailbreakDetected | Should Be $true

        # Validate HTML output and XSS escaping of raw user prompt text
        $html = Get-Content -LiteralPath $summary.HtmlReportPath -Raw
        $html | Should Match 'Microsoft 365 &amp; Purview AI Prompt Report'
        $html | Should Match 'Highly Confidential'
        $html | Should Match '&lt;script&gt;alert\(1\)&lt;/script&gt;'
        $html | Should Not Match '<script>alert\(1\)</script>'
    }

    It 'respects -NoLaunch and explicit -HtmlOutputPath / -JsonOutputPath parameters' {
        $script:launchedCount = 0
        Mock Start-Process { $script:launchedCount++ }

        $outDir = Join-Path $TestDrive 'out-custom'
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null
        $customHtml = Join-Path $outDir 'custom-summary.html'
        $customJson = Join-Path $outDir 'custom-prompts.json'

        $summary = Invoke-AiPromptReport `
            -ReportDays 7 `
            -GraphEnvironment 'Global' `
            -DestinationDirectory $outDir `
            -ExplicitHtmlPath $customHtml `
            -ExplicitJsonPath $customJson `
            -SkipLaunch `
            -EmitResult

        $summary.HtmlReportPath | Should Be $customHtml
        $summary.JsonReportPath | Should Be $customJson
        Test-Path -LiteralPath $customHtml | Should Be $true
        Test-Path -LiteralPath $customJson | Should Be $true
        $script:launchedCount | Should Be 0
    }

    It 'gracefully reports Purview metadata with a warning when running under Delegated permissions without AiEnterpriseInteraction.Read.All' {
        Mock Get-MgContext {
            [pscustomobject]@{
                TenantId    = '00000000-0000-0000-0000-000000000099'
                Environment = 'Global'
                AuthType    = 'Delegated'
                Account     = 'admin@contoso.com'
                Scopes      = @('AuditLogsQuery.Read.All')
            }
        }

        $outDir = Join-Path $TestDrive 'out-delegated'
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null

        $summary = Invoke-AiPromptReport `
            -ReportDays 7 `
            -GraphEnvironment 'Global' `
            -DestinationDirectory $outDir `
            -SkipLaunch `
            -EmitResult

        $summary.AuthenticationMode | Should Be 'Delegated'
        $summary.TotalInteractions | Should Be 2
        $summary.PromptsWithTextCount | Should Be 0
        $summary.MetadataOnlyCount | Should Be 2
        (@($summary.Warnings) -join ' ') | Should Match 'AiEnterpriseInteraction\.Read\.All'
    }

    It 'updates Purview poll status in-place with spinner/timer when interactive and avoids duplicate lines when redirected' {
        # 1. Interactive console: single-line carriage-return spinner + timer
        $script:inlineMessages = [System.Collections.Generic.List[string]]::new()
        $script:pollStep = 0
        Mock Test-InteractiveConsole { $true }
        Mock Write-PromptConsole {
            if ($NoNewline) {
                $script:inlineMessages.Add($Message)
            }
        }
        Mock Invoke-MgGraphRequest {
            if ($Method -eq 'GET' -and $Uri -like '*/security/auditLog/queries[?]*') {
                return [pscustomobject]@{ value = @() }
            }
            if ($Method -eq 'POST') {
                return [pscustomobject]@{ id = 'q-spin'; status = 'notStarted' }
            }
            if ($Uri -like '*/q-spin/records*') {
                return [pscustomobject]@{ value = @() }
            }
            $script:pollStep++
            $nextStatus = switch ($script:pollStep) {
                1 { 'running' }
                2 { 'running' }
                default { 'succeeded' }
            }
            return [pscustomobject]@{ id = 'q-spin'; status = $nextStatus; isRecordCountLimitExceeded = $false }
        }

        $resInteractive = Invoke-PurviewAiAuditQuery `
            -GraphRoot 'https://graph.microsoft.com' `
            -AllowedHost 'graph.microsoft.com' `
            -StartUtc ([datetime]::UtcNow.AddDays(-1)) `
            -EndUtc ([datetime]::UtcNow) `
            -PollSeconds 1 `
            -TimeoutSeconds 60

        $resInteractive.Status | Should Be 'succeeded'
        ($script:inlineMessages | Where-Object { $_ -match '^\r\s+\[[|/\\-]\] Waiting for Purview audit search \(.*est\.' }).Count -gt 0 | Should Be $true
        $script:ActiveInlineWidth | Should Be 0

        $estUser7d = Get-PurviewSearchEstimate -StartUtc ([datetime]::UtcNow.AddDays(-7)) -EndUtc ([datetime]::UtcNow) -ScopedUserCount 2
        $estUser7d.ShortRange | Should Be '2-8 min'
        $estTenant30d = Get-PurviewSearchEstimate -StartUtc ([datetime]::UtcNow.AddDays(-30)) -EndUtc ([datetime]::UtcNow) -ScopedUserCount 0
        $estTenant30d.ShortRange | Should Be '10-25 min'

        # 2. Redirected console: prints each distinct status only once even across repeated 'running' polls
        $script:loggedLines = [System.Collections.Generic.List[string]]::new()
        $script:pollStep = 0
        Mock Test-InteractiveConsole { $false }
        Mock Write-PromptConsole {
            if (-not $NoNewline) {
                $script:loggedLines.Add($Message)
            }
        }

        $resRedirected = Invoke-PurviewAiAuditQuery `
            -GraphRoot 'https://graph.microsoft.com' `
            -AllowedHost 'graph.microsoft.com' `
            -StartUtc ([datetime]::UtcNow.AddDays(-1)) `
            -EndUtc ([datetime]::UtcNow) `
            -PollSeconds 1 `
            -TimeoutSeconds 60

        $resRedirected.Status | Should Be 'succeeded'
        @($script:loggedLines | Where-Object { $_ -match 'status: notStarted' }).Count | Should Be 1
        @($script:loggedLines | Where-Object { $_ -match 'status: running' }).Count | Should Be 1
    }

    It 'automatically reuses a recent matching Purview audit query and handles HTTP 412 PreconditionFailed for unlicensed accounts' {
        $nowUtc = [datetime]::UtcNow
        $startUtc = $nowUtc.AddDays(-7)
        $script:postCalled = $false

        Mock Invoke-MgGraphRequest {
            if ($Method -eq 'GET' -and $Uri -like '*/security/auditLog/queries[?]*') {
                return [pscustomobject]@{
                    value = @(
                        [pscustomobject]@{
                            id                  = '0f797f94-6147-4a5a-9356-7950209b84ac'
                            displayName         = 'AI Prompt Report 2026-12-01 22:40:00'
                            status              = 'succeeded'
                            filterStartDateTime = $startUtc.AddMinutes(-5).ToString('yyyy-MM-ddTHH:mm:ssZ')
                            filterEndDateTime   = $nowUtc.AddMinutes(-5).ToString('yyyy-MM-ddTHH:mm:ssZ')
                            isRecordCountLimitExceeded = $false
                        }
                    )
                }
            }
            if ($Method -eq 'POST' -and $Uri -like '*/security/auditLog/queries') {
                $script:postCalled = $true
                throw 'Should not submit a duplicate POST query when a recent succeeded query matches'
            }
            if ($Uri -like '*/0f797f94-6147-4a5a-9356-7950209b84ac/records*') {
                return [pscustomobject]@{
                    value = @(
                        [pscustomobject]@{
                            id                 = 'rec-unlicensed'
                            createdDateTime    = $nowUtc.AddHours(-1).ToString('yyyy-MM-ddTHH:mm:ssZ')
                            auditLogRecordType = 'CopilotInteraction'
                            operation          = 'CopilotInteraction'
                            service            = 'Copilot'
                            userId             = 'cccccccc-dddd-eeee-ffff-000000000000'
                            userPrincipalName  = 'admin@ciaops365.com'
                            auditData          = [pscustomobject]@{
                                CopilotEventData = [pscustomobject]@{
                                    AppHost  = 'BizChat'
                                    Messages = @([pscustomobject]@{ Id = 'msg-99'; isPrompt = $true })
                                }
                            }
                        }
                    )
                }
            }
            if ($Uri -like '*/security/informationProtection/sensitivityLabels*') {
                return [pscustomobject]@{ value = @() }
            }
            if ($Uri -like '*/v1.0/users/cccccccc-dddd-eeee-ffff-000000000000*') {
                return [pscustomobject]@{
                    id                = 'cccccccc-dddd-eeee-ffff-000000000000'
                    userPrincipalName = 'admin@ciaops365.com'
                    displayName       = 'Admin Account'
                }
            }
            if ($Uri -like '*/copilot/users/cccccccc-dddd-eeee-ffff-000000000000/interactionHistory/getAllEnterpriseInteractions*') {
                throw 'Response status code does not indicate success: PreconditionFailed (Precondition Failed).'
            }
            throw "Unexpected URI: [$Method] $Uri"
        }

        $outDir = Join-Path $TestDrive 'out-reuse-412'
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null

        $summary = Invoke-AiPromptReport `
            -ReportDays 7 `
            -GraphEnvironment 'Global' `
            -DestinationDirectory $outDir `
            -SkipLaunch `
            -EmitResult

        $script:postCalled | Should Be $false
        $summary.PurviewAuditQueryId | Should Be '0f797f94-6147-4a5a-9356-7950209b84ac'
        $summary.TotalInteractions | Should Be 1
        (@($summary.Warnings) -join ' ') | Should Match 'HTTP 412/404: admin@ciaops365\.com'
    }
}
