#requires -Version 5.1
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline Pester 5 tests for Analysis/Secure Score/o365-secure-score-extract.ps1.
.DESCRIPTION
    Every Microsoft Graph and Microsoft.Graph.Authentication call is mocked, so the
    tests need no tenant, network or signed-in session.
.EXAMPLE
    Invoke-Pester -Path ./tests/o365-secure-score-extract.Tests.ps1
#>

BeforeAll {
    $script:scriptPath = Join-Path -Path (Join-Path -Path (Join-Path -Path (Split-Path -Parent $PSScriptRoot) -ChildPath 'Analysis') -ChildPath 'Secure Score') -ChildPath 'o365-secure-score-extract.ps1'
    $script:fixtureDir = Join-Path -Path (Join-Path -Path $PSScriptRoot -ChildPath 'fixtures') -ChildPath 'secure-score-open-controls'
    $script:tenantGuid = '11111111-2222-3333-4444-555555555555'
    $script:appClientId = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee'
    $script:thumbprint = 'A1B2C3D4E5F60718293A4B5C6D7E8F9012345678'
    $script:allScopes = @('SecurityEvents.Read.All', 'Policy.Read.All', 'Reports.Read.All', 'Directory.Read.All', 'AuditLog.Read.All')

    # Pester can only mock commands that exist; define inert stand-ins when the Graph module is not installed.
    $stubs = @{
        'Connect-MgGraph'       = { param([Parameter(ValueFromRemainingArguments)]$Rest) $null = $Rest }
        'Disconnect-MgGraph'    = { param([Parameter(ValueFromRemainingArguments)]$Rest) $null = $Rest }
        'Get-MgContext'         = { param([Parameter(ValueFromRemainingArguments)]$Rest) $null = $Rest }
        'Invoke-MgGraphRequest' = { param($Uri, $Method, [Parameter(ValueFromRemainingArguments)]$Rest) $null = $Uri, $Method, $Rest }
    }
    foreach ($name in $stubs.Keys) {
        if (-not (Get-Command -Name $name -ErrorAction SilentlyContinue)) {
            Set-Item -Path ('Function:\global:' + $name) -Value $stubs[$name]
        }
    }

    function Get-DefaultGraph {
        return @{
            org      = @{
                value = @(
                    @{
                        id              = $script:tenantGuid
                        displayName     = 'Contoso'
                        verifiedDomains = @(
                            @{ name = 'contoso.onmicrosoft.com'; isDefault = $true }
                            @{ name = 'contoso.com'; isDefault = $false }
                        )
                    }
                )
            }
            scores   = @{
                value = @(
                    @{
                        createdDateTime = '2026-03-02T00:00:00Z'
                        currentScore    = 82.5
                        maxScore        = 100
                        controlScores   = @(
                            @{ controlName = 'AdminMFAV2'; score = 4 }
                            @{ controlName = 'BlockLegacyAuth'; score = 8 }
                        )
                    }
                    @{ createdDateTime = '2026-03-01T00:00:00Z'; currentScore = 78.0; maxScore = 100; controlScores = @() }
                )
            }
            profiles = @{
                value = @(
                    @{ id = 'AdminMFAV2'; title = 'Require MFA for administrative roles'; rank = 1; tier = 'Core'; maxScore = 10; controlStateUpdates = @(@{ state = 'Default' }) }
                    @{ id = 'BlockLegacyAuth'; title = 'Block legacy authentication'; rank = 2; tier = 'Core'; maxScore = 8; controlStateUpdates = @(@{ state = 'Default' }) }
                    @{ id = 'InfoControl'; title = 'Informational item'; rank = 3; tier = 'informational'; maxScore = 0; controlStateUpdates = @() }
                )
            }
            ca       = @{
                value = @(
                    @{
                        id              = 'ca-1'
                        displayName     = 'Require MFA for Admins'
                        state           = 'enabled'
                        createdDateTime = '2026-01-10T00:00:00Z'
                        conditions      = @{ users = @{ includeRoles = @('62e90394-69f5-4237-9190-012177145e10') } }
                        grantControls   = @{ builtInControls = @('mfa') }
                    }
                )
            }
            secdef   = @{ id = '00000000-0000-0000-0000-000000000005'; isEnabled = $false }
            activity = @{ value = @(@{ id = 'a1'; feature = 'registration'; authMethod = 'microsoftAuthenticatorPush'; successfulActivityCount = 3; failureActivityCount = 1 }) }
            details  = @{
                value = @(
                    @{ id = 'u1'; userPrincipalName = 'alice@contoso.com'; isAdmin = $true; isMfaRegistered = $true; isMfaCapable = $true; isPasswordlessCapable = $true; isSsprRegistered = $true; isSsprEnabled = $true; isSsprCapable = $true; methodsRegistered = @('microsoftAuthenticatorPush', 'fido2'); defaultMfaMethod = 'microsoftAuthenticatorPush'; userType = 'member' }
                    @{ id = 'u2'; userPrincipalName = 'bob@contoso.com'; isAdmin = $true; isMfaRegistered = $false; isMfaCapable = $false; isPasswordlessCapable = $false; isSsprRegistered = $false; isSsprEnabled = $true; isSsprCapable = $false; methodsRegistered = @(); defaultMfaMethod = 'none'; userType = 'member' }
                    @{ id = 'u3'; userPrincipalName = 'carol@contoso.com'; isAdmin = $false; isMfaRegistered = $true; isMfaCapable = $false; isPasswordlessCapable = $false; isSsprRegistered = $true; isSsprEnabled = $true; isSsprCapable = $true; methodsRegistered = @('mobilePhone'); defaultMfaMethod = 'mobilePhone'; userType = 'member' }
                    @{ id = 'u4'; userPrincipalName = 'dave@fabrikam.com'; isAdmin = $false; isMfaRegistered = $false; isMfaCapable = $false; isPasswordlessCapable = $false; isSsprRegistered = $false; isSsprEnabled = $false; isSsprCapable = $false; methodsRegistered = @('mobilePhone', 'email'); defaultMfaMethod = ''; userType = 'guest' }
                )
            }
        }
    }

    function Get-InfoText {
        param([object[]]$Captured)
        return (@(
                $Captured |
                    Where-Object { $_ -is [System.Management.Automation.InformationRecord] } |
                    ForEach-Object { [string]$_.MessageData }
            ) -join [Environment]::NewLine)
    }

    function Get-SummaryObject {
        param([object[]]$Captured)
        return ($Captured | Where-Object { $_ -isnot [System.Management.Automation.InformationRecord] -and $null -ne $_.PSObject.Properties['StagesSucceeded'] } | Select-Object -First 1)
    }

    function Read-Json {
        param([string]$Path)
        return (Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json)
    }
}

Describe 'o365-secure-score-extract' {
    BeforeEach {
        $mockState = @{ tenantGuid = $script:tenantGuid; appClientId = $script:appClientId; thumbprint = $script:thumbprint; allScopes = $script:allScopes }
        $script:tempDir = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ('ss-extract-tests-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:tempDir -Force | Out-Null

        $mockState.Graph = Get-DefaultGraph
        $mockState.graphCalls = [System.Collections.Generic.List[string]]::new()
        $mockState.contextCalls = 0
        $mockState.sleeps = [System.Collections.Generic.List[int]]::new()
        $mockState.context = [pscustomobject]@{
            Account  = 'secadmin@contoso.com'
            TenantId = $mockState.tenantGuid
            AuthType = 'Delegated'
            Scopes   = $mockState.allScopes
        }

        Mock Import-Module { [pscustomobject]@{ Name = 'Microsoft.Graph.Authentication' } }
        Mock Connect-MgGraph {}
        Mock Disconnect-MgGraph {}
        Mock Start-Sleep -MockWith ({ param($Milliseconds) $mockState.sleeps.Add([int]$Milliseconds) }.GetNewClosure())
        Mock Get-MgContext -MockWith ({ $mockState.context }.GetNewClosure())
        Mock Invoke-MgGraphRequest -MockWith ({
            param($Uri, $Method)
            $null = $Method
            $mockState.graphCalls.Add([string]$Uri)
            $key = switch -Wildcard ($Uri) {
                '*/v1.0/organization*' { 'org' }
                '*/beta/security/secureScoreControlProfiles*' { 'profiles' }
                '*/beta/security/secureScores*' { 'scores' }
                '*/v1.0/identity/conditionalAccess/policies*' { 'ca' }
                '*/v1.0/policies/identitySecurityDefaultsEnforcementPolicy*' { 'secdef' }
                '*userRegistrationActivity*' { 'activity' }
                '*userRegistrationDetails*' { 'details' }
                default { throw "Unexpected Graph URI in test mock: $Uri" }
            }
            $entry = $mockState.Graph[$key]
            if ($entry -is [scriptblock]) {
                return (& $entry $Uri)
            }
            return $entry
        }.GetNewClosure())
    }

    AfterEach {
        if ($script:tempDir -and (Test-Path -LiteralPath $script:tempDir)) {
            Remove-Item -LiteralPath $script:tempDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    Context 'baseline behaviour' {
        It 'extracts full and compact JSON files (supporting spaces in paths) and emits a summary object' {
            $outPath = Join-Path -Path (Join-Path -Path $script:tempDir -ChildPath 'sub folder') -ChildPath 'contoso export.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -Compact

            $summary | Should -Not -BeNullOrEmpty
            $summary.Tenant | Should -Be 'contoso.com'
            $summary.LatestScore | Should -Be 82.5
            $summary.OpenControlCount | Should -Be 1
            $summary.ScoredControlCount | Should -Be 2
            $summary.FullyAchievedCount | Should -Be 1
            $summary.AddressedWithPointsRemaining | Should -Be 0
            $summary.NotApplicableCount | Should -Be 1
            $summary.TotalPointsAvailable | Should -Be 6
            $summary.ConditionalAccessCount | Should -Be 1
            $summary.SecurityDefaultsEnabled | Should -BeFalse
            $summary.MfaRecordCount | Should -Be 1
            $summary.StagesSucceeded | Should -Be 6
            $summary.StagesDegraded | Should -Be 0
            $summary.StagesSkipped | Should -Be 0
            $LASTEXITCODE | Should -Be 0

            Test-Path -LiteralPath $outPath | Should -BeTrue
            Test-Path -LiteralPath $summary.CompactDataFile | Should -BeTrue
            Test-Path -LiteralPath (Join-Path -Path (Join-Path -Path $script:tempDir -ChildPath 'sub folder') -ChildPath 'contoso export_partial.json') | Should -BeFalse

            $full = Read-Json -Path $outPath
            @($full.SecureScoreControls.Open).Count | Should -Be 1
            $full.SecureScoreControls.Open[0].id | Should -Be 'AdminMFAV2'

            $compact = Read-Json -Path $summary.CompactDataFile
            $compact.SecureScore.HistorySummary.Count | Should -Be 2
            $compact.SecureScoreControls.OpenCount | Should -Be 1
            $compact.SecureScoreControls.OpenControlCount | Should -Be 1
            $compact.SecureScoreControls.ScoredControlCount | Should -Be 2
            $compact.MfaRegistrationSummaryDescription | Should -Match 'not a point-in-time'

            Should -Invoke Connect-MgGraph -Times 0 -Exactly -Scope It
        }

        It 'keeps every existing JSON and summary property name and only adds new ones' {
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'compat.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -Compact

            $summaryNames = @($summary.PSObject.Properties.Name)
            foreach ($name in @(
                    'Tenant', 'TenantId', 'CollectedBy', 'CollectionDate', 'FullDataFile', 'FullSizeKB', 'CompactDataFile', 'CompactSizeKB',
                    'LatestScore', 'MaxScore', 'OpenControlCount', 'ScoredControlCount', 'FullyAchievedCount', 'AddressedWithPointsRemaining',
                    'NotApplicableCount', 'TotalPointsAvailable', 'ConditionalAccessCount', 'SecurityDefaultsEnabled', 'MfaRecordCount',
                    'StagesSucceeded', 'StagesDegraded', 'ElapsedSeconds')) {
                $summaryNames | Should -Contain $name
            }

            $full = Read-Json -Path $outPath
            foreach ($name in @('Tenant', 'CollectionDate', 'TenantId', 'CollectedBy', 'SecureScore', 'SecureScoreControls', 'ConditionalAccess', 'SecurityDefaults', 'MfaRegistrationSummary', 'MfaRegistrationSummaryDescription')) {
                @($full.PSObject.Properties.Name) | Should -Contain $name
            }
            foreach ($name in @('All', 'Open', 'TopOpen', 'ScoredControlCount', 'OpenControlCount', 'FullyAchievedCount', 'AddressedWithPointsRemaining', 'NotApplicableCount', 'TotalPointsAvailable')) {
                @($full.SecureScoreControls.PSObject.Properties.Name) | Should -Contain $name
            }
            @($full.SecureScore.PSObject.Properties.Name) | Should -Contain 'Latest'
            @($full.SecureScore.PSObject.Properties.Name) | Should -Contain 'History'
            @($full.ConditionalAccess[0].PSObject.Properties.Name) | Should -Contain 'DisplayName'

            $compact = Read-Json -Path $summary.CompactDataFile
            foreach ($name in @('Tenant', 'TenantId', 'CollectionDate', 'CollectedBy', 'SecureScore', 'SecureScoreControls', 'ConditionalAccess', 'SecurityDefaults', 'MfaRegistrationSummary', 'MfaRegistrationSummaryDescription')) {
                @($compact.PSObject.Properties.Name) | Should -Contain $name
            }
            foreach ($name in @('TotalCount', 'OpenCount', 'ScoredControlCount', 'OpenControlCount', 'FullyAchievedCount', 'AddressedWithPointsRemaining', 'NotApplicableCount', 'TotalPointsAvailable', 'TopOpen')) {
                @($compact.SecureScoreControls.PSObject.Properties.Name) | Should -Contain $name
            }

            @($full.PSObject.Properties.Name) | Should -Contain 'StageStatus'
            @($full.PSObject.Properties.Name) | Should -Contain 'MfaAdoptionSummary'
        }

        It 'reconnects when the active session is missing a required scope' {
            $mockState.context = [pscustomobject]@{ Account = 'secadmin@contoso.com'; TenantId = $mockState.tenantGuid; Scopes = @('SecurityEvents.Read.All') }
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'scope-reconnect.json'
            $null = & $script:scriptPath -TenantDomain 'contoso.onmicrosoft.com' -DataFile $outPath -WarningAction SilentlyContinue

            Should -Invoke Disconnect-MgGraph -Times 1 -Exactly -Scope It
            Should -Invoke Connect-MgGraph -Times 1 -Exactly -Scope It
        }

        It 'requires AuditLog.Read.All: a session without it reconnects and requests it' {
            $mockState.context = [pscustomobject]@{
                Account  = 'secadmin@contoso.com'
                TenantId = $mockState.tenantGuid
                Scopes   = @('SecurityEvents.Read.All', 'Policy.Read.All', 'Reports.Read.All', 'Directory.Read.All')
            }
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'auditlog.json'
            $null = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -WarningAction SilentlyContinue

            Should -Invoke Connect-MgGraph -Times 1 -Exactly -Scope It -ParameterFilter { $Scopes -contains 'AuditLog.Read.All' }
        }

        It 'honors WhatIf without connecting to Graph or creating files' {
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'whatif-test.json'
            $result = @(& $script:scriptPath -TenantDomain 'contoso.onmicrosoft.com' -DataFile $outPath -Compact -WhatIf)

            $result.Count | Should -Be 0
            Test-Path -LiteralPath $outPath | Should -BeFalse
            Should -Invoke Invoke-MgGraphRequest -Times 0 -Exactly -Scope It
            Should -Invoke Connect-MgGraph -Times 0 -Exactly -Scope It
        }

        It 'supports pipeline input across multiple tenants without overwriting DataFile' {
            $baseOutPath = Join-Path -Path $script:tempDir -ChildPath 'batch.json'
            $results = @('contoso.onmicrosoft.com', 'contoso.com' | & $script:scriptPath -DataFile $baseOutPath)

            $results.Count | Should -Be 2
            $results[0].FullDataFile | Should -Not -Be $results[1].FullDataFile
            Test-Path -LiteralPath $results[0].FullDataFile | Should -BeTrue
            Test-Path -LiteralPath $results[1].FullDataFile | Should -BeTrue
        }

        It 'retries transient HTTP 429 responses and follows @odata.nextLink pagination' {
            $mockState.activityCalls = 0
            $mockState.Graph.activity = {
                param($Uri)
                if ($Uri -like '*page2*') {
                    return @{ value = @(@{ id = 'a2'; feature = 'reset'; authMethod = 'mobilePhone'; successfulActivityCount = 1; failureActivityCount = 0 }) }
                }
                $mockState.activityCalls++
                if ($mockState.activityCalls -eq 1) {
                    throw 'Response status code does not indicate success: 429 (TooManyRequests).'
                }
                return @{
                    value             = @(@{ id = 'a1'; feature = 'registration'; authMethod = 'microsoftAuthenticatorPush'; successfulActivityCount = 3; failureActivityCount = 1 })
                    '@odata.nextLink' = 'https://graph.microsoft.com/beta/reports/authenticationMethods/userRegistrationActivity?page2=1'
                }
            }.GetNewClosure()

            $outPath = Join-Path -Path $script:tempDir -ChildPath 'retry-paged.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -InitialBackoffMs 100 -WarningAction SilentlyContinue

            $summary.MfaRecordCount | Should -Be 2
            $summary.StagesDegraded | Should -Be 0
            Should -Invoke Start-Sleep -Times 1 -Exactly -Scope It
        }

        It 'adds capped, jittered exponential backoff between retries' {
            $mockState.Graph.secdef = { throw 'Response status code does not indicate success: 503 (ServiceUnavailable).' }
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'backoff.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -InitialBackoffMs 40000 -MaxRetries 3 -WarningAction SilentlyContinue

            $summary.StagesDegraded | Should -Be 1
            $mockState.sleeps.Count | Should -Be 3
            # attempt 1: 40s base, attempt 2: 80s capped to 60s, attempt 3: 60s; each plus up to 25% jitter
            $mockState.sleeps[0] | Should -BeGreaterOrEqual 40000
            $mockState.sleeps[0] | Should -BeLessOrEqual 50000
            $mockState.sleeps[1] | Should -BeGreaterOrEqual 60000
            $mockState.sleeps[1] | Should -BeLessOrEqual 75000
            $mockState.sleeps[2] | Should -BeGreaterOrEqual 60000
            $mockState.sleeps[2] | Should -BeLessOrEqual 75000
        }

        It 'rejects malformed TenantDomain values via parameter validation' {
            { & $script:scriptPath -TenantDomain 'not a valid domain!' } | Should -Throw -ExpectedMessage '*Cannot validate argument on parameter*'
        }
    }

    Context 'control state and scoring' {
        It 'counts scored, open, fully achieved, addressed, and not-applicable controls from the latest secureScore' {
            $mockState.Graph.scores = Get-Content -LiteralPath (Join-Path -Path $script:fixtureDir -ChildPath 'secureScores.json') -Raw | ConvertFrom-Json
            $mockState.Graph.profiles = Get-Content -LiteralPath (Join-Path -Path $script:fixtureDir -ChildPath 'controlProfiles.json') -Raw | ConvertFrom-Json

            $outPath = Join-Path -Path $script:tempDir -ChildPath 'fixture-counts.json'
            $captured = @(& $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -Compact -InformationAction Continue 6>&1)
            $summary = Get-SummaryObject -Captured $captured
            $infoText = Get-InfoText -Captured $captured

            $summary.ScoredControlCount | Should -Be 3
            $summary.OpenControlCount | Should -Be 1
            $summary.FullyAchievedCount | Should -Be 1
            $summary.AddressedWithPointsRemaining | Should -Be 1
            $summary.NotApplicableCount | Should -Be 2
            $summary.UnknownMaxCount | Should -Be 0
            $summary.TotalPointsAvailable | Should -Be 13
            $summary.LatestScore | Should -Be 15

            $full = Read-Json -Path $outPath
            $full.SecureScoreControls.ScoredControlCount | Should -Be 3
            $full.SecureScoreControls.Open[0].id | Should -Be 'ControlPartial'
            $full.SecureScoreControls.Open[0].pointsAvailable | Should -Be 7
            $full.SecureScoreControls.Open[0].currentScore | Should -Be 3
            $full.SecureScoreControls.Open[0].implementationCost | Should -Be 'low'
            @($full.SecureScoreControls.All).Count | Should -Be 5
            $full.MfaRegistrationSummaryDescription | Should -Match 'registration activity events'

            $ignored = @($full.SecureScoreControls.All | Where-Object { $_.id -eq 'ControlIgnored' })
            $ignored.Count | Should -Be 1
            $ignored[0].pointsAvailable | Should -Be 6
            $ignored[0].effectiveState | Should -Be 'Ignored'

            $compact = Read-Json -Path $summary.CompactDataFile
            $compact.SecureScoreControls.TotalCount | Should -Be 5
            $compact.SecureScoreControls.OpenCount | Should -Be 1
            $compact.SecureScoreControls.TopOpen[0].id | Should -Be 'ControlPartial'
            $compact.SecureScoreControls.TopOpen[0].implementationCost | Should -Be 'Low'
            $compact.SecureScoreControls.TopOpen[0].userImpact | Should -Be 'Moderate'
            $compact.SecureScoreControls.TopOpen[0].pointsAvailable | Should -Be 7

            $infoText | Should -Match 'MFA registration activity \(events\)'
            $infoText | Should -Not -Match 'MFA registration summary'
        }

        It 'orders top open controls by points available, then rank with zero and null last' {
            $mockState.Graph.scores = @{
                value = @(
                    @{
                        createdDateTime = '2026-11-22T00:00:00Z'
                        currentScore    = 11
                        maxScore        = 40
                        controlScores   = @(
                            @{ controlName = 'LowPoints'; score = 8 }
                            @{ controlName = 'HighPointsZeroRank'; score = 1 }
                            @{ controlName = 'HighPointsRank3'; score = 1 }
                            @{ controlName = 'HighPointsNullRank'; score = 1 }
                        )
                    }
                )
            }
            $mockState.Graph.profiles = @{
                value = @(
                    @{ id = 'LowPoints'; title = 'Small gap'; rank = 1; tier = 'Core'; maxScore = 10; controlStateUpdates = @(@{ state = 'Default' }) }
                    @{ id = 'HighPointsZeroRank'; title = 'Unranked device gap'; rank = 0; tier = 'Core'; maxScore = 10; controlStateUpdates = @(@{ state = 'Default' }) }
                    @{ id = 'HighPointsRank3'; title = 'Ranked gap'; rank = 3; tier = 'Core'; maxScore = 10; controlStateUpdates = @(@{ state = 'Default' }) }
                    @{ id = 'HighPointsNullRank'; title = 'Missing rank'; rank = $null; tier = 'Core'; maxScore = 10; controlStateUpdates = @(@{ state = 'Default' }) }
                )
            }

            $outPath = Join-Path -Path $script:tempDir -ChildPath 'ordering.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -Compact

            $summary.OpenControlCount | Should -Be 4
            $summary.TotalPointsAvailable | Should -Be 29

            $ids = @((Read-Json -Path $outPath).SecureScoreControls.TopOpen | ForEach-Object { $_.id })
            $ids[0] | Should -Be 'HighPointsRank3'
            $ids[$ids.Count - 1] | Should -Be 'LowPoints'
            @($ids[1], $ids[2]) | Should -Contain 'HighPointsZeroRank'
            @($ids[1], $ids[2]) | Should -Contain 'HighPointsNullRank'

            $compact = Read-Json -Path $summary.CompactDataFile
            $compact.SecureScoreControls.TopOpen[0].id | Should -Be 'HighPointsRank3'
            $compact.SecureScoreControls.TopOpen[0].pointsAvailable | Should -Be 9
        }

        It 'maps compact Medium and medium cost and impact to Moderate and title-cases other values' {
            $mockState.Graph.scores = @{
                value = @(
                    @{
                        createdDateTime = '2026-11-22T00:00:00Z'
                        currentScore    = 0
                        maxScore        = 20
                        controlScores   = @(
                            @{ controlName = 'mdo_targeteduserprotectionaction'; score = 0 }
                            @{ controlName = 'CustomEffortControl'; score = 0 }
                        )
                    }
                )
            }
            $mockState.Graph.profiles = @{
                value = @(
                    @{ id = 'mdo_targeteduserprotectionaction'; title = 'Targeted user protection action'; rank = 1; tier = 'Core'; maxScore = 10; implementationCost = 'Medium'; userImpact = 'medium'; controlStateUpdates = @(@{ state = 'Default' }) }
                    @{ id = 'CustomEffortControl'; title = 'Unrecognised effort labels'; rank = 2; tier = 'Core'; maxScore = 10; implementationCost = ' CUSTOM '; userImpact = 'x'; controlStateUpdates = @(@{ state = 'Default' }) }
                )
            }

            $outPath = Join-Path -Path $script:tempDir -ChildPath 'cost-normalise.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -Compact

            $compact = Read-Json -Path $summary.CompactDataFile
            $medium = @($compact.SecureScoreControls.TopOpen | Where-Object { $_.id -eq 'mdo_targeteduserprotectionaction' })
            $medium.Count | Should -Be 1
            $medium[0].implementationCost | Should -Be 'Moderate'
            $medium[0].userImpact | Should -Be 'Moderate'
            $custom = @($compact.SecureScoreControls.TopOpen | Where-Object { $_.id -eq 'CustomEffortControl' })
            $custom[0].implementationCost | Should -Be 'Custom'
            $custom[0].userImpact | Should -Be 'X'

            $fullMedium = @((Read-Json -Path $outPath).SecureScoreControls.Open | Where-Object { $_.id -eq 'mdo_targeteduserprotectionaction' })
            $fullMedium[0].implementationCost | Should -Be 'Medium'
            $fullMedium[0].userImpact | Should -Be 'medium'
        }

        It 'puts a control back in Open and TopOpen when its latest state change reverted it to Default' {
            $mockState.Graph.scores = @{ value = @(@{ createdDateTime = '2026-03-02T00:00:00Z'; currentScore = 0; maxScore = 10; controlScores = @(@{ controlName = 'RevertedControl'; score = 0 }) }) }
            $mockState.Graph.profiles = @{
                value = @(
                    @{
                        id                  = 'RevertedControl'; title = 'Reverted'; rank = 1; tier = 'Core'; maxScore = 10
                        controlStateUpdates = @(
                            @{ state = 'Ignored'; updatedDateTime = '2026-01-01T00:00:00Z'; updatedBy = 'a@contoso.com' }
                            @{ state = 'Default'; updatedDateTime = '2026-02-01T00:00:00Z'; updatedBy = 'a@contoso.com' }
                        )
                    }
                )
            }

            $outPath = Join-Path -Path $script:tempDir -ChildPath 'reverted.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -Compact

            $summary.OpenControlCount | Should -Be 1
            $summary.AddressedWithPointsRemaining | Should -Be 0
            $full = Read-Json -Path $outPath
            $full.SecureScoreControls.Open[0].id | Should -Be 'RevertedControl'
            $full.SecureScoreControls.Open[0].effectiveState | Should -Be 'Default'
            $full.SecureScoreControls.TopOpen[0].id | Should -Be 'RevertedControl'
            (Read-Json -Path $summary.CompactDataFile).SecureScoreControls.TopOpen[0].id | Should -Be 'RevertedControl'
        }

        It 'decides by updatedDateTime rather than array order' {
            $mockState.Graph.scores = @{ value = @(@{ createdDateTime = '2026-03-02T00:00:00Z'; currentScore = 0; maxScore = 10; controlScores = @(@{ controlName = 'NewestFirst'; score = 0 }) }) }
            $mockState.Graph.profiles = @{
                value = @(
                    @{
                        id                  = 'NewestFirst'; title = 'Newest entry listed first'; rank = 1; tier = 'Core'; maxScore = 10
                        controlStateUpdates = @(
                            @{ state = 'ThirdParty'; updatedDateTime = '2026-02-01T00:00:00Z' }
                            @{ state = 'Default'; updatedDateTime = '2026-01-01T00:00:00Z' }
                        )
                    }
                )
            }

            $outPath = Join-Path -Path $script:tempDir -ChildPath 'state-order.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath

            $summary.OpenControlCount | Should -Be 0
            $summary.AddressedWithPointsRemaining | Should -Be 1
            (Read-Json -Path $outPath).SecureScoreControls.All[0].effectiveState | Should -Be 'ThirdParty'
        }

        It 'treats <State> as <Expected> (latest state name handling)' -ForEach @(
            @{ State = 'Default'; Expected = 'open' }
            @{ State = 'Ignored'; Expected = 'addressed' }
            @{ State = 'ThirdParty'; Expected = 'addressed' }
            @{ State = 'Reviewed'; Expected = 'addressed' }
            @{ State = 'reviewed'; Expected = 'addressed' }
            @{ State = 'Third Party'; Expected = 'addressed' }
            @{ State = 'completed'; Expected = 'addressed' }
            @{ State = 'riskAccepted'; Expected = 'addressed' }
            @{ State = 'alternativeMitigation'; Expected = 'addressed' }
            @{ State = 'SomethingNew'; Expected = 'open' }
        ) {
            $mockState.Graph.scores = @{ value = @(@{ createdDateTime = '2026-03-02T00:00:00Z'; currentScore = 0; maxScore = 10; controlScores = @(@{ controlName = 'StateControl'; score = 0 }) }) }
            $mockState.Graph.profiles = @{ value = @(@{ id = 'StateControl'; title = 'State'; rank = 1; tier = 'Core'; maxScore = 10; controlStateUpdates = @(@{ state = $State; updatedDateTime = '2026-02-01T00:00:00Z' }) }) }

            $outPath = Join-Path -Path $script:tempDir -ChildPath 'state-names.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath

            if ($Expected -eq 'open') {
                $summary.OpenControlCount | Should -Be 1
                $summary.AddressedWithPointsRemaining | Should -Be 0
            }
            else {
                $summary.OpenControlCount | Should -Be 0
                $summary.AddressedWithPointsRemaining | Should -Be 1
            }
        }

        It 'reports scored controls without a known maximum as unknown instead of fully achieved' {
            $mockState.Graph.scores = @{
                value = @(
                    @{
                        createdDateTime = '2026-03-02T00:00:00Z'
                        currentScore    = 4
                        maxScore        = 20
                        controlScores   = @(
                            @{ controlName = 'AdminMFAV2'; score = 4 }
                            @{ controlName = 'OrphanControl'; score = 0; description = 'Retired control' }
                            @{ controlName = 'NoMaxProfile'; score = 1 }
                        )
                    }
                )
            }
            $mockState.Graph.profiles = @{
                value = @(
                    @{ id = 'AdminMFAV2'; title = 'Admin MFA'; rank = 1; tier = 'Core'; maxScore = 10; controlStateUpdates = @() }
                    @{ id = 'NoMaxProfile'; title = 'Profile without max'; rank = 2; tier = 'Core'; controlStateUpdates = @() }
                )
            }

            $outPath = Join-Path -Path $script:tempDir -ChildPath 'unknown.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -Compact

            $summary.ScoredControlCount | Should -Be 3
            $summary.UnknownMaxCount | Should -Be 2
            $summary.FullyAchievedCount | Should -Be 0
            $summary.OpenControlCount | Should -Be 1
            $summary.TotalPointsAvailable | Should -Be 6

            $full = Read-Json -Path $outPath
            $full.SecureScoreControls.UnknownMaxCount | Should -Be 2
            @($full.SecureScoreControls.Unknown | ForEach-Object { $_.id } | Sort-Object) | Should -Be @('NoMaxProfile', 'OrphanControl')
            (@($full.SecureScoreControls.Unknown | Where-Object { $_.id -eq 'OrphanControl' })[0]).hasProfile | Should -BeFalse
            (Read-Json -Path $summary.CompactDataFile).SecureScoreControls.UnknownMaxCount | Should -Be 2
        }
    }

    Context 'Secure Score history ordering' {
        It 'sorts history client-side when the server ignores $orderby, so Latest is the newest snapshot' {
            $mockState.Graph.scores = {
                return @{
                    value = @(
                        @{ createdDateTime = '2026-03-01T00:00:00Z'; currentScore = 10; maxScore = 100; controlScores = @() }
                        @{ createdDateTime = '2026-03-03T00:00:00Z'; currentScore = 30; maxScore = 100; controlScores = @() }
                        @{ createdDateTime = '2026-03-02T00:00:00Z'; currentScore = 20; maxScore = 100; controlScores = @() }
                    )
                }
            }
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'history-sorted.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -ScoreHistoryCount 2

            $summary.LatestScore | Should -Be 30
            $full = Read-Json -Path $outPath
            @($full.SecureScore.History).Count | Should -Be 2
            $full.SecureScore.History[0].currentScore | Should -Be 30
            $full.SecureScore.History[1].currentScore | Should -Be 20
            $full.SecureScore.HistoryOrdering | Should -Be 'ClientSortedFullFetch'
            @($mockState.graphCalls | Where-Object { $_ -like '*secureScores?$top=90' }).Count | Should -Be 1
        }

        It 'keeps the server order and makes a single request when the response is already newest-first' {
            $mockState.Graph.scores = {
                return @{
                    value = @(
                        @{ createdDateTime = '2026-03-03T00:00:00Z'; currentScore = 30; maxScore = 100; controlScores = @() }
                        @{ createdDateTime = '2026-03-02T00:00:00Z'; currentScore = 20; maxScore = 100; controlScores = @() }
                        @{ createdDateTime = '2026-03-01T00:00:00Z'; currentScore = 10; maxScore = 100; controlScores = @() }
                    )
                }
            }
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'history-ordered.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath

            $summary.LatestScore | Should -Be 30
            (Read-Json -Path $outPath).SecureScore.HistoryOrdering | Should -Be 'ServerOrdered'
            @($mockState.graphCalls | Where-Object { $_ -like '*/beta/security/secureScores*' }).Count | Should -Be 1
        }
    }

    Context 'stage failures and degradation' {
        It 'preserves the _partial recovery file and sets LASTEXITCODE to 1 when a core stage fails' {
            $mockState.Graph.profiles = { throw 'Simulated control profile failure' }
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'fail-recovery.json'
            $partialPath = Join-Path -Path $script:tempDir -ChildPath 'fail-recovery_partial.json'

            { & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -WarningAction SilentlyContinue } |
                Should -Throw -ExpectedMessage '*Simulated control profile failure*'

            $LASTEXITCODE | Should -Be 1
            Test-Path -LiteralPath $outPath | Should -BeFalse
            Test-Path -LiteralPath $partialPath | Should -BeTrue
            (Read-Json -Path $partialPath).SecureScore.Latest.currentScore | Should -Be 82.5
        }

        It 'degrades instead of aborting the tenant when the Conditional Access read fails' {
            $mockState.Graph.ca = { throw 'Response status code does not indicate success: Forbidden (403).' }
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'ca-403.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -Compact -WarningAction SilentlyContinue

            $summary | Should -Not -BeNullOrEmpty
            $LASTEXITCODE | Should -Be 0
            $summary.ConditionalAccessCount | Should -Be 0
            $summary.StagesDegraded | Should -Be 1
            $summary.StagesSucceeded | Should -Be 5
            $summary.StageErrors.Count | Should -Be 1
            $summary.StageErrors[0] | Should -Match '^ConditionalAccess: .*403'

            $full = Read-Json -Path $outPath
            $full.StageStatus.ConditionalAccess.Status | Should -Be 'Degraded'
            $full.StageStatus.ConditionalAccess.Error | Should -Match 'Forbidden'
            $full.StageStatus.SecureScore.Status | Should -Be 'Succeeded'
            @($full.ConditionalAccess).Count | Should -Be 0
            $full.SecureScoreControls.OpenControlCount | Should -Be 1
            Test-Path -LiteralPath $summary.CompactDataFile | Should -BeTrue
            Test-Path -LiteralPath (Join-Path -Path $script:tempDir -ChildPath 'ca-403_partial.json') | Should -BeFalse
        }

        It 'does not hide a first-page MFA activity failure: the stage is degraded with the error recorded' {
            $mockState.Graph.activity = { throw 'Response status code does not indicate success: Forbidden (403).' }
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'mfa-403.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -WarningAction SilentlyContinue

            $summary.StagesDegraded | Should -Be 1
            $summary.StagesSucceeded | Should -Be 5
            $summary.MfaRecordCount | Should -Be 0
            $summary.StageErrors[0] | Should -Match '^MfaRegistrationActivity: .*Forbidden'
            $full = Read-Json -Path $outPath
            $full.StageStatus.MfaRegistrationActivity.Status | Should -Be 'Degraded'
            $full.StageStatus.MfaRegistrationActivity.Error | Should -Match 'Forbidden'
            $full.StageStatus.MfaAdoption.Status | Should -Be 'Succeeded'
        }

        It 'keeps the pages already read and marks the MFA activity stage degraded when a later page fails' {
            $mockState.Graph.activity = {
                param($Uri)
                if ($Uri -like '*page2*') { throw 'Response status code does not indicate success: BadRequest (400).' }
                return @{
                    value             = @(@{ id = 'a1'; feature = 'registration'; authMethod = 'mobilePhone'; successfulActivityCount = 1; failureActivityCount = 0 })
                    '@odata.nextLink' = 'https://graph.microsoft.com/beta/reports/authenticationMethods/userRegistrationActivity?page2=1'
                }
            }
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'mfa-partial.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -WarningAction SilentlyContinue

            $summary.MfaRecordCount | Should -Be 1
            $summary.StagesDegraded | Should -Be 1
            (Read-Json -Path $outPath).StageStatus.MfaRegistrationActivity.Error | Should -Match 'page 2'
        }

        It 'degrades the adoption stage without failing the tenant when userRegistrationDetails is forbidden' {
            $mockState.Graph.details = { throw 'Response status code does not indicate success: Forbidden (403).' }
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'adoption-403.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -WarningAction SilentlyContinue

            $summary.StagesDegraded | Should -Be 1
            $summary.MfaAdoptionUserCount | Should -Be 0
            $full = Read-Json -Path $outPath
            $full.MfaAdoptionSummary | Should -BeNullOrEmpty
            $full.StageStatus.MfaAdoption.Status | Should -Be 'Degraded'
        }

        It 'processes every piped tenant, runs the end block and fails at the end when one tenant fails' {
            $mockState.scoreCalls = 0
            $mockState.Graph.scores = {
                $mockState.scoreCalls++
                if ($mockState.scoreCalls -eq 1) { throw 'Simulated first tenant failure' }
                return @{ value = @(@{ createdDateTime = '2026-03-02T00:00:00Z'; currentScore = 50; maxScore = 100; controlScores = @() }) }
            }.GetNewClosure()
            Mock Start-Transcript {}
            Mock Stop-Transcript {}
            $baseOutPath = Join-Path -Path $script:tempDir -ChildPath 'multi.json'
            $transcript = Join-Path -Path $script:tempDir -ChildPath 'multi.log'

            $results = [System.Collections.Generic.List[object]]::new()
            $caught = $null
            try {
                'contoso.onmicrosoft.com', 'contoso.com' |
                    & $script:scriptPath -DataFile $baseOutPath -TranscriptPath $transcript -WarningAction SilentlyContinue |
                    ForEach-Object { $results.Add($_) }
            }
            catch {
                $caught = $_
            }

            $results.Count | Should -Be 1
            $results[0].Tenant | Should -Be 'contoso.com'
            Test-Path -LiteralPath $results[0].FullDataFile | Should -BeTrue
            $caught | Should -Not -BeNullOrEmpty
            $caught.Exception.Message | Should -Match 'failed for 1 of 2 tenant'
            $caught.Exception.Message | Should -Match 'contoso.onmicrosoft.com: .*Simulated first tenant failure'
            $LASTEXITCODE | Should -Be 1
            Should -Invoke Stop-Transcript -Times 1 -Exactly -Scope It
        }
    }

    Context 'MFA adoption and app-only sessions' {
        It 'summarises per-user MFA adoption as counts without storing user identities' {
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'adoption.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -Compact

            $summary.MfaAdoptionUserCount | Should -Be 4
            $summary.MfaRegisteredCount | Should -Be 2
            $summary.MfaCapableCount | Should -Be 1

            $full = Read-Json -Path $outPath
            $a = $full.MfaAdoptionSummary
            $a.TotalUsers | Should -Be 4
            $a.MfaRegisteredCount | Should -Be 2
            $a.MfaRegisteredPercent | Should -Be 50
            $a.MfaCapableCount | Should -Be 1
            $a.MfaCapablePercent | Should -Be 25
            $a.PasswordlessCapableCount | Should -Be 1
            $a.SsprRegisteredCount | Should -Be 2
            $a.AdminCount | Should -Be 2
            $a.AdminMfaRegisteredCount | Should -Be 1
            $a.AdminsWithoutMfaCount | Should -Be 1
            $a.MethodsRegisteredCounts.mobilePhone | Should -Be 2
            $a.MethodsRegisteredCounts.fido2 | Should -Be 1
            $a.UserTypeCounts.guest | Should -Be 1
            $full.MfaAdoptionSummaryDescription | Should -Match 'userRegistrationDetails'

            $rawFull = Get-Content -LiteralPath $outPath -Raw
            $rawFull | Should -Not -Match 'alice@contoso.com'
            (Read-Json -Path $summary.CompactDataFile).MfaAdoptionSummary.TotalUsers | Should -Be 4
        }

        It 'follows userRegistrationDetails paging' {
            $mockState.Graph.details = {
                param($Uri)
                if ($Uri -like '*page2*') {
                    return @{ value = @(@{ id = 'u2'; isAdmin = $false; isMfaRegistered = $true; isMfaCapable = $true; userType = 'member'; methodsRegistered = @('fido2') }) }
                }
                return @{
                    value             = @(@{ id = 'u1'; isAdmin = $false; isMfaRegistered = $false; isMfaCapable = $false; userType = 'member'; methodsRegistered = @() })
                    '@odata.nextLink' = 'https://graph.microsoft.com/beta/reports/authenticationMethods/userRegistrationDetails?page2=1'
                }
            }
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile (Join-Path -Path $script:tempDir -ChildPath 'adoption-paged.json')
            $summary.MfaAdoptionUserCount | Should -Be 2
            $summary.MfaRegisteredCount | Should -Be 1
        }

        It 'skips the delegated-only MFA activity endpoint for app-only sessions and still collects adoption' {
            $mockState.context = [pscustomobject]@{ Account = $null; AppName = 'Contoso Extractor'; ClientId = $mockState.appClientId; TenantId = $mockState.tenantGuid; AuthType = 'AppOnly'; Scopes = @() }
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'apponly-skip.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath

            $summary.StagesSkipped | Should -Be 1
            $summary.StagesDegraded | Should -Be 0
            $summary.StagesSucceeded | Should -Be 5
            $summary.MfaRecordCount | Should -Be 0
            $summary.MfaAdoptionUserCount | Should -Be 4
            Should -Invoke Invoke-MgGraphRequest -Times 0 -Exactly -Scope It -ParameterFilter { $Uri -like '*userRegistrationActivity*' }
            Should -Invoke Invoke-MgGraphRequest -Times 1 -Exactly -Scope It -ParameterFilter { $Uri -like '*userRegistrationDetails*' }

            $full = Read-Json -Path $outPath
            $full.StageStatus.MfaRegistrationActivity.Status | Should -Be 'Skipped'
            $full.StageStatus.MfaRegistrationActivity.Reason | Should -Match 'delegated permissions only'
        }

        It 'labels a reused app-only session when Account is empty' {
            $mockState.context = [pscustomobject]@{ Account = '   '; AppName = 'Contoso Extractor'; ClientId = $mockState.appClientId; TenantId = $mockState.tenantGuid; AuthType = 'AppOnly'; Scopes = @() }
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'apponly-reuse.json'
            $captured = @(& $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -InformationAction Continue 6>&1)
            $summary = Get-SummaryObject -Captured $captured
            $infoText = Get-InfoText -Captured $captured
            $expectedLabel = 'Contoso Extractor (aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee) [AppOnly]'

            $summary.CollectedBy | Should -Be $expectedLabel
            $infoText | Should -Match 'Reusing active Microsoft Graph session \(Contoso Extractor \(aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee\) \[AppOnly\], API health check'
            $infoText | Should -Not -Match '\(, API health check'
            Should -Invoke Connect-MgGraph -Times 0 -Exactly -Scope It
            (Read-Json -Path $outPath).CollectedBy | Should -Be $expectedLabel
        }

        It 'labels a fresh app-only sign-in when Account is empty' {
            $mockState.contextCalls = 0
            Mock Get-MgContext -MockWith ({
                $mockState.contextCalls++
                if ($mockState.contextCalls -eq 1) { return $null }
                [pscustomobject]@{ Account = $null; AppName = 'Contoso Extractor'; ClientId = $mockState.appClientId; TenantId = $mockState.tenantGuid; AuthType = 'AppOnly'; Scopes = @() }
            }.GetNewClosure())
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'apponly-connect.json'
            $captured = @(& $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -InformationAction Continue 6>&1)
            $summary = Get-SummaryObject -Captured $captured
            $infoText = Get-InfoText -Captured $captured

            $summary.CollectedBy | Should -Be 'Contoso Extractor (aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee) [AppOnly]'
            $infoText | Should -Match "Connected as 'Contoso Extractor \(aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee\) \[AppOnly\]'"
            Should -Invoke Connect-MgGraph -Times 1 -Exactly -Scope It
        }

        It 'labels a user-provided access-token session without an account as a signed-in session, not app-only' {
            $mockState.context = [pscustomobject]@{ Account = $null; TenantId = $mockState.tenantGuid; AuthType = 'UserProvidedAccessToken'; Scopes = $mockState.allScopes }
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile (Join-Path -Path $script:tempDir -ChildPath 'token.json')

            $summary.CollectedBy | Should -Be 'Signed-in session [UserProvidedAccessToken]'
            $summary.StagesSkipped | Should -Be 0
            $summary.StagesSucceeded | Should -Be 6
        }
    }

    Context 'authentication options' {
        It 'signs in with the device-code flow and the full scope list when -UseDeviceCode is set' {
            $mockState.contextCalls = 0
            Mock Get-MgContext -MockWith ({
                $mockState.contextCalls++
                if ($mockState.contextCalls -eq 1) { return $null }
                $mockState.context
            }.GetNewClosure())
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -UseDeviceCode -DataFile (Join-Path -Path $script:tempDir -ChildPath 'device.json')

            $summary.StagesSucceeded | Should -Be 6
            Should -Invoke Connect-MgGraph -Times 1 -Exactly -Scope It -ParameterFilter {
                $UseDeviceCode -eq $true -and $TenantId -eq 'contoso.com' -and ($Scopes -contains 'AuditLog.Read.All') -and ($Scopes -contains 'SecurityEvents.Read.All')
            }
        }

        It 'signs in app-only with a certificate thumbprint and no delegated scopes' {
            $mockState.contextCalls = 0
            Mock Get-MgContext -MockWith ({
                $mockState.contextCalls++
                if ($mockState.contextCalls -eq 1) { return $null }
                [pscustomobject]@{ Account = $null; AppName = 'Contoso Extractor'; ClientId = $mockState.appClientId; TenantId = $mockState.tenantGuid; AuthType = 'AppOnly'; Scopes = @() }
            }.GetNewClosure())
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -ClientId $mockState.appClientId -CertificateThumbprint $mockState.thumbprint -DataFile (Join-Path -Path $script:tempDir -ChildPath 'cert.json')

            $summary.StagesSkipped | Should -Be 1
            Should -Invoke Connect-MgGraph -Times 1 -Exactly -Scope It -ParameterFilter {
                $ClientId -eq $mockState.appClientId -and $CertificateThumbprint -eq $mockState.thumbprint -and $TenantId -eq 'contoso.com' -and -not $Scopes -and -not $UseDeviceCode
            }
        }

        It 'signs in app-only with a certificate name' {
            $mockState.contextCalls = 0
            Mock Get-MgContext -MockWith ({
                $mockState.contextCalls++
                if ($mockState.contextCalls -eq 1) { return $null }
                [pscustomobject]@{ Account = $null; AppName = 'Contoso Extractor'; ClientId = $mockState.appClientId; TenantId = $mockState.tenantGuid; AuthType = 'AppOnly'; Scopes = @() }
            }.GetNewClosure())
            $null = & $script:scriptPath -TenantDomain 'contoso.com' -ClientId $mockState.appClientId -CertificateName 'CN=Extractor' -DataFile (Join-Path -Path $script:tempDir -ChildPath 'certname.json')

            Should -Invoke Connect-MgGraph -Times 1 -Exactly -Scope It -ParameterFilter { $CertificateName -eq 'CN=Extractor' -and $ClientId -eq $mockState.appClientId }
        }

        It 'does not reuse a delegated session when certificate authentication was requested' {
            $mockState.contextCalls = 0
            Mock Get-MgContext -MockWith ({
                $mockState.contextCalls++
                if ($mockState.contextCalls -eq 1) { return $mockState.context }
                [pscustomobject]@{ Account = $null; AppName = 'Contoso Extractor'; ClientId = $mockState.appClientId; TenantId = $mockState.tenantGuid; AuthType = 'AppOnly'; Scopes = @() }
            }.GetNewClosure())
            $null = & $script:scriptPath -TenantDomain 'contoso.com' -ClientId $mockState.appClientId -CertificateThumbprint $mockState.thumbprint -DataFile (Join-Path -Path $script:tempDir -ChildPath 'cert-reconnect.json') -WarningAction SilentlyContinue

            Should -Invoke Disconnect-MgGraph -Times 1 -Exactly -Scope It
            Should -Invoke Connect-MgGraph -Times 1 -Exactly -Scope It -ParameterFilter { $CertificateThumbprint -eq $mockState.thumbprint }
        }

        It 'rejects invalid authentication option combinations before connecting' -ForEach @(
            @{ Name = 'device code with a certificate'; Params = @{ UseDeviceCode = $true; ClientId = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee'; CertificateThumbprint = 'A1B2C3D4E5F60718293A4B5C6D7E8F9012345678' }; Message = '*cannot be combined*' }
            @{ Name = 'a certificate without ClientId'; Params = @{ CertificateThumbprint = 'A1B2C3D4E5F60718293A4B5C6D7E8F9012345678' }; Message = '*requires -ClientId*' }
            @{ Name = 'both thumbprint and name'; Params = @{ ClientId = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee'; CertificateThumbprint = 'A1B2C3D4E5F60718293A4B5C6D7E8F9012345678'; CertificateName = 'CN=x' }; Message = '*either -CertificateThumbprint or -CertificateName*' }
            @{ Name = 'a malformed thumbprint'; Params = @{ ClientId = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee'; CertificateThumbprint = 'not-a-thumbprint' }; Message = '*Cannot validate argument on parameter*' }
            @{ Name = 'a non-GUID ClientId'; Params = @{ ClientId = 'nope' }; Message = '*must be a GUID*' }
        ) {
            $splat = $Params
            { & $script:scriptPath -TenantDomain 'contoso.com' -DataFile (Join-Path -Path $script:tempDir -ChildPath 'invalid.json') @splat } | Should -Throw -ExpectedMessage $Message
            Should -Invoke Connect-MgGraph -Times 0 -Exactly -Scope It
            Should -Invoke Invoke-MgGraphRequest -Times 0 -Exactly -Scope It
        }
    }

    Context 'output paths and compact file' {
        It 'expands ~ in DataFile to the home folder' {
            $fakeHome = Join-Path -Path $script:tempDir -ChildPath 'fake-home'
            New-Item -ItemType Directory -Path $fakeHome -Force | Out-Null
            $savedHome = $env:HOME
            $savedProfile = $env:USERPROFILE
            try {
                $env:HOME = $fakeHome
                $env:USERPROFILE = $fakeHome
                $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile '~/reports/tilde.json' -Compact
            }
            finally {
                $env:HOME = $savedHome
                $env:USERPROFILE = $savedProfile
            }

            $expected = Join-Path -Path (Join-Path -Path $fakeHome -ChildPath 'reports') -ChildPath 'tilde.json'
            $summary.FullDataFile | Should -Be $expected
            Test-Path -LiteralPath $expected | Should -BeTrue
            Test-Path -LiteralPath (Join-Path -Path (Join-Path -Path $fakeHome -ChildPath 'reports') -ChildPath 'tilde_compact.json') | Should -BeTrue
            Test-Path -LiteralPath (Join-Path -Path (Get-Location).Path -ChildPath '~') | Should -BeFalse
        }

        It 'expands ~ in TranscriptPath' {
            Mock Start-Transcript {}
            Mock Stop-Transcript {}
            $fakeHome = Join-Path -Path $script:tempDir -ChildPath 'fake-home2'
            New-Item -ItemType Directory -Path $fakeHome -Force | Out-Null
            $savedHome = $env:HOME
            $savedProfile = $env:USERPROFILE
            try {
                $env:HOME = $fakeHome
                $env:USERPROFILE = $fakeHome
                $null = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile (Join-Path -Path $script:tempDir -ChildPath 't.json') -TranscriptPath '~/logs/run.log'
            }
            finally {
                $env:HOME = $savedHome
                $env:USERPROFILE = $savedProfile
            }
            Should -Invoke Start-Transcript -Times 1 -Exactly -Scope It -ParameterFilter { $Path -eq (Join-Path -Path (Join-Path -Path $fakeHome -ChildPath 'logs') -ChildPath 'run.log') }
        }

        It 'resolves a relative DataFile against the PowerShell location' {
            Push-Location -LiteralPath $script:tempDir
            try {
                $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile 'relative-out.json'
            }
            finally {
                Pop-Location
            }
            $summary.FullDataFile | Should -Be (Join-Path -Path $script:tempDir -ChildPath 'relative-out.json')
            Test-Path -LiteralPath (Join-Path -Path $script:tempDir -ChildPath 'relative-out.json') | Should -BeTrue
        }

        It 'treats a DataFile that ends in a separator as a directory' {
            $dir = (Join-Path -Path $script:tempDir -ChildPath 'newdir') + [System.IO.Path]::DirectorySeparatorChar
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $dir
            Split-Path -Parent $summary.FullDataFile | Should -Be (Join-Path -Path $script:tempDir -ChildPath 'newdir')
            $summary.FullDataFile | Should -Match 'contoso-com_ss_\d{8}_\d{6}\.json$'
            Test-Path -LiteralPath $summary.FullDataFile | Should -BeTrue
        }

        It 'caps the compact Conditional Access list with explicit truncation metadata and keeps all policies in the full file' {
            $mockState.Graph.ca = @{
                value = @(1..60 | ForEach-Object { @{ id = "ca-$_"; displayName = "Policy $_"; state = 'enabled'; conditions = @{}; grantControls = @{} } })
            }
            $outPath = Join-Path -Path $script:tempDir -ChildPath 'ca-cap.json'
            $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile $outPath -Compact

            $summary.ConditionalAccessCount | Should -Be 60
            @((Read-Json -Path $outPath).ConditionalAccess).Count | Should -Be 60
            $compact = Read-Json -Path $summary.CompactDataFile
            @($compact.ConditionalAccess).Count | Should -Be 50
            $compact.ConditionalAccessTotalCount | Should -Be 60
            $compact.ConditionalAccessTruncated | Should -BeTrue
        }

        It 'reports no truncation when the policies fit and honours -CompactConditionalAccessLimit 0 as unlimited' {
            $mockState.Graph.ca = @{
                value = @(1..60 | ForEach-Object { @{ id = "ca-$_"; displayName = "Policy $_"; state = 'enabled'; conditions = @{}; grantControls = @{} } })
            }
            $unlimited = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile (Join-Path -Path $script:tempDir -ChildPath 'ca-all.json') -Compact -CompactConditionalAccessLimit 0
            $compactAll = Read-Json -Path $unlimited.CompactDataFile
            @($compactAll.ConditionalAccess).Count | Should -Be 60
            $compactAll.ConditionalAccessTruncated | Should -BeFalse

            $mockState.Graph.ca = (Get-DefaultGraph).ca
            $small = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile (Join-Path -Path $script:tempDir -ChildPath 'ca-small.json') -Compact
            $compactSmall = Read-Json -Path $small.CompactDataFile
            @($compactSmall.ConditionalAccess).Count | Should -Be 1
            $compactSmall.ConditionalAccessTotalCount | Should -Be 1
            $compactSmall.ConditionalAccessTruncated | Should -BeFalse
        }
    }

    Context 'debug handling' {
        It 'runs with -Debug without prompting and starts the automatic transcript' {
            Mock Start-Transcript {}
            Mock Stop-Transcript {}
            Push-Location -LiteralPath $script:tempDir
            try {
                $summary = & $script:scriptPath -TenantDomain 'contoso.com' -DataFile (Join-Path -Path $script:tempDir -ChildPath 'debug.json') -Debug 5>$null
            }
            finally {
                Pop-Location
            }
            $summary.StagesSucceeded | Should -Be 6
            Should -Invoke Start-Transcript -Times 1 -Exactly -Scope It -ParameterFilter { $Path -like '*o365-secure-score-extract_*.log' }
        }

        It 'downgrades an Inquire debug preference (Windows PowerShell 5.1 -Debug) to Continue' {
            $source = Get-Content -LiteralPath $script:scriptPath -Raw
            $source | Should -Match "(?s)ContainsKey\('Debug'\).{0,80}ActionPreference\]::Inquire.{0,200}DebugPreference = \[System\.Management\.Automation\.ActionPreference\]::Continue"
        }
    }
}
