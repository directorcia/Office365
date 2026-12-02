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
            if ($Method -eq 'GET' -and $Uri -like '*/servicePrincipals(appId=*') {
                return [pscustomobject]@{ displayName = 'Contoso Prompt Report' }
            }
            if ($Uri -like '*/v1.0/subscribedSkus*') {
                return [pscustomobject]@{
                    value = @(
                        [pscustomobject]@{
                            skuId         = '11111111-2222-3333-4444-555555555555'
                            skuPartNumber = 'Microsoft_365_Copilot'
                            servicePlans  = @([pscustomobject]@{ servicePlanName = 'M365_COPILOT' })
                        }
                    )
                }
            }
            if ($Uri -like '*/v1.0/users[?]*') {
                return [pscustomobject]@{
                    value = @(
                        [pscustomobject]@{
                            id                = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee'
                            userPrincipalName = 'alice@contoso.com'
                            displayName       = 'Alice Contoso'
                            accountEnabled    = $true
                            userType          = 'Member'
                            assignedLicenses  = @([pscustomobject]@{ skuId = '11111111-2222-3333-4444-555555555555' })
                        },
                        [pscustomobject]@{
                            id                = 'bbbbbbbb-cccc-dddd-eeee-ffffffffffff'
                            userPrincipalName = 'bob@contoso.com'
                            displayName       = 'Bob Contoso'
                            accountEnabled    = $true
                            userType          = 'Member'
                            assignedLicenses  = @([pscustomobject]@{ skuId = '11111111-2222-3333-4444-555555555555' })
                        }
                    )
                }
            }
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
            -WithPurviewAudit `
            -WindowChunkDays 180 `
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
        $summary.AuthenticationMode | Should Be 'AppOnly'
        $summary.ApplicationName | Should Be 'Contoso Prompt Report'
        $summary.PromptTextCollected | Should Be 'Yes'
        Test-Path -LiteralPath $customHtml | Should Be $true
        Test-Path -LiteralPath $customJson | Should Be $true
        $script:launchedCount | Should Be 0
        $meta = (Get-Content -LiteralPath $customJson -Raw | ConvertFrom-Json).metadata
        $meta.applicationName | Should Be 'Contoso Prompt Report'
        $meta.promptTextCollected | Should Be 'Yes'
        $meta.authenticationMode | Should Be 'AppOnly'
        $html = Get-Content -LiteralPath $customHtml -Raw
        $html | Should Match 'Contoso Prompt Report'
        $html | Should Match 'Prompt text collected: Yes'
    }

    It 'stops a non-interactive delegated session instead of writing a metadata-only report' {
        Mock Get-MgContext {
            [pscustomobject]@{
                TenantId    = '00000000-0000-0000-0000-000000000099'
                Environment = 'Global'
                AuthType    = 'Delegated'
                Account     = 'admin@contoso.com'
                Scopes      = @('AuditLogsQuery.Read.All')
            }
        }
        Mock Test-PromptCanAsk { $false }
        Mock Connect-MgGraph { throw 'Connect-MgGraph should not run for a refused delegated report' }

        $outDir = Join-Path $TestDrive 'out-delegated-stop'
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null

        { Invoke-AiPromptReport -ReportDays 7 -GraphEnvironment 'Global' -DestinationDirectory $outDir -SkipLaunch -EmitResult } |
            Should Throw 'not interactive'
        @(Get-ChildItem -LiteralPath $outDir -File -ErrorAction SilentlyContinue).Count | Should Be 0
    }

    It 'writes a delegated metadata report only when interaction history is explicitly skipped' {
        Mock Get-MgContext {
            [pscustomobject]@{
                TenantId    = '00000000-0000-0000-0000-000000000099'
                Environment = 'Global'
                AuthType    = 'Delegated'
                Account     = 'admin@contoso.com'
                Scopes      = @('AuditLogsQuery.Read.All')
            }
        }
        Mock Test-PromptCanAsk { $false }

        $outDir = Join-Path $TestDrive 'out-delegated-skip'
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null

        $summary = Invoke-AiPromptReport `
            -ReportDays 7 `
            -GraphEnvironment 'Global' `
            -DestinationDirectory $outDir `
            -OmitInteractionHistory `
            -SkipLaunch `
            -EmitResult

        $summary.AuthenticationMode | Should Be 'Delegated'
        $summary.ApplicationName | Should Be 'No app - signed-in user (delegated)'
        $summary.PromptTextCollected | Should Be 'No'
        $summary.PromptsWithTextCount | Should Be 0
        $summary.MetadataOnlyCount | Should Be 2
        $html = Get-Content -LiteralPath $summary.HtmlReportPath -Raw
        $html | Should Match 'No app - signed-in user \(delegated\)'
        $html | Should Match 'Prompt text collected: No'
    }

    It 'asks before a delegated report and stops when the answer is No' {
        Mock Get-MgContext { $null }
        Mock Test-PromptCanAsk { $true }
        Mock Connect-MgGraph { throw 'Connect-MgGraph should not run when prompt text is declined' }
        $script:readN = 0
        Mock Read-Host {
            $script:readN++
            if ($script:readN -eq 1) { return 'n' }
            return ''
        }

        $outDir = Join-Path $TestDrive 'out-delegated-decline'
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null

        { Invoke-AiPromptReport -ReportDays 7 -GraphEnvironment 'Global' -DestinationDirectory $outDir -SkipLaunch -EmitResult } |
            Should Throw 'declined'
        $script:readN | Should Be 2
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
            if ($Method -eq 'GET' -and $Uri -like '*/servicePrincipals(appId=*') {
                return [pscustomobject]@{ displayName = 'Contoso Prompt Report' }
            }
            if ($Uri -like '*/v1.0/subscribedSkus*') {
                return [pscustomobject]@{ value = @() }
            }
            if ($Uri -like '*/v1.0/users[?]*') {
                return [pscustomobject]@{
                    value = @(
                        [pscustomobject]@{
                            id                = 'cccccccc-dddd-eeee-ffff-000000000000'
                            userPrincipalName = 'admin@ciaops365.com'
                            displayName       = 'Admin Account'
                            accountEnabled    = $true
                            userType          = 'Member'
                            assignedLicenses  = @()
                        }
                    )
                }
            }
            if ($Method -eq 'GET' -and $Uri -like '*/security/auditLog/queries/0f797f94-6147-4a5a-9356-7950209b84ac' -and $Uri -notlike '*/records*') {
                return [pscustomobject]@{
                    id                         = '0f797f94-6147-4a5a-9356-7950209b84ac'
                    status                     = 'succeeded'
                    isRecordCountLimitExceeded = $false
                }
            }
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
            -WithPurviewAudit `
            -WindowChunkDays 180 `
            -GraphEnvironment 'Global' `
            -DestinationDirectory $outDir `
            -SkipLaunch `
            -EmitResult

        $script:postCalled | Should Be $false
        $summary.PurviewAuditQueryId | Should Be '0f797f94-6147-4a5a-9356-7950209b84ac'
        $summary.TotalInteractions | Should Be 1
        $warningText = @($summary.Warnings) -join ' '
        $warningText | Should Match 'admin@ciaops365\.com'
        $warningText | Should Match 'Copilot licence or mailbox'
    }
}

Describe 'Discovery ranking' {
    function New-DiscoveryApp {
        param($Name, $AppId, [string[]]$Granted, [string[]]$Declared, [string]$Thumb)
        $keys = @()
        if (-not [string]::IsNullOrWhiteSpace($Thumb)) {
            $keys = @([pscustomobject]@{
                    Thumbprint  = $Thumb
                    DisplayName = 'key'
                    Start       = [datetime]::UtcNow.AddYears(-1)
                    End         = [datetime]::UtcNow.AddYears(1)
                    Valid       = $true
                })
        }
        [pscustomobject]@{
            DisplayName   = $Name
            AppId         = $AppId
            ObjectId      = "obj-$AppId"
            SpId          = "sp-$AppId"
            SpExists      = $true
            SpEnabled     = $true
            GrantedRoles  = @($Granted)
            DeclaredRoles = @($Declared)
            Keys          = $keys
        }
    }

    function New-DiscoveryCert {
        param([string]$Thumb)
        [pscustomobject]@{
            Thumbprint = $Thumb
            HasKey     = $true
            ValidNow   = $true
            NotAfter   = [datetime]::UtcNow.AddYears(1)
            BestHolder = [pscustomobject]@{ Kind = 'Store'; Path = 'Cert:\CurrentUser\My'; NeedsPassword = $false }
        }
    }

    $promptRoles = @('AiEnterpriseInteraction.Read.All', 'User.Read.All', 'LicenseAssignment.Read.All')
    $localThumb = 'A' * 40
    $remoteThumb = 'B' * 40
    $reqs = Get-PromptReportRoleRequirement
    $reqsAudit = Get-PromptReportRoleRequirement -WithAudit

    It 'ranks a fully granted app with no local certificate (C) ahead of a local-certificate app that is missing roles (B)' {
        $localCert = New-DiscoveryCert -Thumb $localThumb
        $needsRoles = New-DiscoveryApp -Name 'Local missing roles' -AppId 'app-b' -Granted @('User.Read.All') -Declared @('User.Read.All') -Thumb $localThumb
        $readyRemote = New-DiscoveryApp -Name 'Ready elsewhere' -AppId 'app-c' -Granted $promptRoles -Declared $promptRoles -Thumb $remoteThumb
        $assessment = Get-PromptDiscoveryAssessment -Apps @($needsRoles, $readyRemote) -LocalCerts @($localCert) -Requirements $reqs
        $assessment.Outcome | Should Be 'C'
        $assessment.Recommended.AppId | Should Be 'app-c'
        $assessment.RolesNoCert[0].AppId | Should Be 'app-c'
        $assessment.Partial[0].AppId | Should Be 'app-b'
    }

    It 'keeps a configured-but-not-consented app with no local certificate and describes consent pending' {
        $pending = New-DiscoveryApp -Name 'Consent pending' -AppId 'app-consent' -Granted @() -Declared $promptRoles -Thumb ''
        $ignored = New-DiscoveryApp -Name 'Empty app' -AppId 'app-empty' -Granted @() -Declared @() -Thumb ''
        $assessment = Get-PromptDiscoveryAssessment -Apps @($pending, $ignored) -LocalCerts @() -Requirements $reqs
        $assessment.Outcome | Should Be 'B'
        $assessment.Recommended.AppId | Should Be 'app-consent'
        $assessment.Recommended.ConsentOnly | Should Be $true
        @($assessment.ConsentOnly).Count | Should Be 1
        @($assessment.Partial).Count | Should Be 0
        @($assessment.Closest | Where-Object { $_.AppId -eq 'app-empty' }).Count | Should Be 0
        (Format-PromptCandidateRoleText $assessment.Recommended) | Should Be '0/3 granted (3 configured, consent pending)'
    }

    It 'ranks a consent-only app above an app that still needs new roles' {
        $localCert = New-DiscoveryCert -Thumb $localThumb
        $needsNew = New-DiscoveryApp -Name 'Needs new roles' -AppId 'app-new' -Granted @('User.Read.All') -Declared @('User.Read.All') -Thumb $localThumb
        $consent = New-DiscoveryApp -Name 'Consent only' -AppId 'app-consent' -Granted @() -Declared $promptRoles -Thumb ''
        $assessment = Get-PromptDiscoveryAssessment -Apps @($needsNew, $consent) -LocalCerts @($localCert) -Requirements $reqs
        $assessment.Outcome | Should Be 'B'
        $assessment.Recommended.AppId | Should Be 'app-consent'
        $assessment.Recommended.ConsentOnly | Should Be $true
        $assessment.Partial[0].AppId | Should Be 'app-new'
    }

    It 'scores prompt-text roles first so a prompt-ready app is not hidden by optional audit roles' {
        $localCert = New-DiscoveryCert -Thumb $localThumb
        $promptReady = New-DiscoveryApp -Name 'Prompt ready' -AppId 'app-ready' -Granted @('AiEnterpriseInteraction.Read.All', 'Directory.Read.All') -Declared @('AiEnterpriseInteraction.Read.All', 'Directory.Read.All') -Thumb $localThumb
        $auditOnly = New-DiscoveryApp -Name 'Audit only' -AppId 'app-audit' -Granted @('AuditLogsQuery.Read.All', 'InformationProtectionPolicy.Read.All', 'User.Read.All') -Declared @() -Thumb $localThumb
        $remoteFull = New-DiscoveryApp -Name 'Remote full' -AppId 'app-remote' -Granted (@($promptRoles) + @('AuditLogsQuery.Read.All', 'InformationProtectionPolicy.Read.All')) -Declared $promptRoles -Thumb $remoteThumb
        $assessment = Get-PromptDiscoveryAssessment -Apps @($auditOnly, $remoteFull, $promptReady) -LocalCerts @($localCert) -Requirements $reqsAudit
        $assessment.Outcome | Should Be 'A'
        $assessment.Recommended.AppId | Should Be 'app-ready'
        $assessment.Recommended.RequiredCount | Should Be 3
        @($assessment.Recommended.Satisfied).Count | Should Be 3
        @($assessment.Recommended.Satisfied | Where-Object { $_.Name -eq 'User.Read.All' -and $_.Via -eq 'Directory.Read.All' }).Count | Should Be 1
        @($assessment.Recommended.AuditMissing) -contains 'AuditLogsQuery.Read.All' | Should Be $true
        $assessment.RolesNoCert[0].AppId | Should Be 'app-remote'
        (Format-PromptCandidateRoleText $assessment.Recommended) | Should Be '3/3'
    }

    It 'prints outcome C first, with certificate hints, and treats outcome B as secondary' {
        $localCert = New-DiscoveryCert -Thumb $localThumb
        $needsRoles = New-DiscoveryApp -Name 'Local missing roles' -AppId 'app-b' -Granted @('User.Read.All') -Declared @('User.Read.All') -Thumb $localThumb
        $readyRemote = New-DiscoveryApp -Name 'Ready elsewhere' -AppId 'app-c' -Granted $promptRoles -Declared $promptRoles -Thumb $remoteThumb
        $assessment = Get-PromptDiscoveryAssessment -Apps @($needsRoles, $readyRemote) -LocalCerts @($localCert) -Requirements $reqs
        $script:discLines = [System.Collections.Generic.List[string]]::new()
        Mock Write-PromptConsole { $script:discLines.Add([string]$Message) }
        Write-PromptDiscoveryResult -Assessment $assessment -TenantId 'tenant-id' -Requirements $reqs
        $joined = $script:discLines -join "`n"
        $resultLines = @($script:discLines | Where-Object { $_ -match 'RESULT' })
        $resultLines[0] | Should Match 'RESULT C'
        $resultLines[0] | Should Match 'ready - certificate not on this machine'
        $joined | Should Match 'Secondary option'
        $joined | Should Match '-CertificatePath'
        $joined | Should Match '-AddCertificateToApp -AppId app-c'
        $joined | Should Match 'Cert:\\CurrentUser\\My'
        $joined | Should Not Match '<your certificate password>'
        $joined | Should Not Match 'RESULT B - no app is ready'
    }

    It 'prints a consent-only fix and does not suggest typing a PFX password into history' {
        $pending = New-DiscoveryApp -Name 'Consent pending' -AppId 'app-consent' -Granted @() -Declared $promptRoles -Thumb ''
        $assessment = Get-PromptDiscoveryAssessment -Apps @($pending) -LocalCerts @() -Requirements $reqs
        $script:discLines = [System.Collections.Generic.List[string]]::new()
        Mock Write-PromptConsole { $script:discLines.Add([string]$Message) }
        Write-PromptDiscoveryResult -Assessment $assessment -TenantId 'tenant-id' -Requirements $reqs
        $joined = $script:discLines -join "`n"
        $joined | Should Match '0/3 granted \(3 configured, consent pending\)'
        $joined | Should Match '-GrantMissingPermissions -AppId app-consent'
        $joined | Should Match 'Grant admin consent'

        $script:discLines.Clear()
        $pfx = [pscustomobject]@{
            Thumbprint = $localThumb
            BestHolder = [pscustomobject]@{ Kind = 'Pfx'; Path = 'C:\certs\app.pfx'; NeedsPassword = $true }
        }
        Write-PromptRunCommand -TenantId 'tenant-id' -AppId 'app-ready' -CertRecord $pfx
        $command = $script:discLines -join "`n"
        $command | Should Match "Read-Host 'PFX password' -MaskInput"
        $command | Should Not Match '<your certificate password>'
        $command | Should Match 'Windows PowerShell 5.1'
    }
}
