#requires -Version 5.1
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline Pester 5 tests for asd-ca-get.ps1.
.DESCRIPTION
    Every Microsoft Graph call (Get-MgContext, Connect-MgGraph, Invoke-MgGraphRequest,
    Disconnect-MgGraph) is mocked with Graph-shaped fixtures, so the tests need no tenant,
    network or signed-in session. Stand-in commands are defined when the
    Microsoft.Graph.Authentication module is not installed.
.EXAMPLE
    Invoke-Pester -Path ./tests/asd-ca-get.Tests.ps1
#>

BeforeAll {
    # Shared test state lives in the AppDomain so mocks, helper functions and It blocks (which Pester
    # runs in different script scopes) all see the same object.
    [System.AppDomain]::CurrentDomain.SetData('AsdCaGetTests', @{ TenantGuid = '11111111-2222-3333-4444-555555555555'; ThrottleCount = 0; FakeGraph = $null; Page1 = $null; Page2 = $null; AuthStrengths = $null })
    function Get-TestState { return [System.AppDomain]::CurrentDomain.GetData('AsdCaGetTests') }
    $script:scriptPath = Join-Path -Path (Split-Path -Parent $PSScriptRoot) -ChildPath 'asd-ca-get.ps1'
    $script:wikiUrl = 'https://github.com/directorcia/Office365/wiki/ASD-Conditional-Access-Policy-Evaluation-Script'
    $script:phishingResistantId = '00000000-0000-0000-0000-000000000004'

    Import-Module Microsoft.Graph.Authentication -ErrorAction SilentlyContinue
    $stubs = @{
        'Get-MgContext'         = { [CmdletBinding()] param() }
        'Connect-MgGraph'       = { [CmdletBinding()] param([string[]]$Scopes, [string]$TenantId, [string]$ClientId, [string]$CertificateThumbprint, $Certificate, [switch]$UseDeviceAuthentication, [switch]$NoWelcome) $null = $Scopes, $TenantId, $ClientId, $CertificateThumbprint, $Certificate, $UseDeviceAuthentication, $NoWelcome }
        'Disconnect-MgGraph'    = { [CmdletBinding()] param() }
        'Invoke-MgGraphRequest' = { [CmdletBinding()] param([string]$Method, [string]$Uri, [string]$OutputType) $null = $Method, $Uri, $OutputType }
    }
    foreach ($name in $stubs.Keys) {
        if (-not (Get-Command -Name $name -ErrorAction SilentlyContinue)) {
            Set-Item -Path ('Function:\global:' + $name) -Value $stubs[$name]
        }
    }

    function ConvertTo-GraphPage {
        param([object[]]$Items, [string]$NextLink)
        $page = [ordered]@{ value = @($Items) }
        if ($NextLink) { $page['@odata.nextLink'] = $NextLink }
        return ([pscustomobject]$page | ConvertTo-Json -Depth 20 | ConvertFrom-Json)
    }

    function ConvertFrom-PolicyJson {
        param([string]$Json)
        return @($Json | ConvertFrom-Json)
    }

    (Get-TestState).Page1 = ConvertFrom-PolicyJson @'
[
 {"id":"p-legacy","displayName":"USR - B - Block legacy auth","state":"enabled",
  "conditions":{"users":{"includeUsers":["All"],"excludeUsers":["bg-1"],"excludeGroups":[],"excludeRoles":[]},
   "applications":{"includeApplications":["All"],"excludeApplications":[]},"clientAppTypes":["exchangeActiveSync","other"]},
  "grantControls":{"operator":"OR","builtInControls":["block"]},"sessionControls":null},
 {"id":"p-strong","displayName":"USR - G - Require strong auth","state":"enabled",
  "conditions":{"users":{"includeUsers":["All"],"excludeUsers":["bg-1"],"excludeGroups":[],"excludeRoles":[]},
   "applications":{"includeApplications":["All"],"excludeApplications":[]},"clientAppTypes":["all"]},
  "grantControls":{"operator":"OR","builtInControls":[],"authenticationStrength":{"id":"00000000-0000-0000-0000-000000000004"}},"sessionControls":null},
 {"id":"p-admin","displayName":"ADM - S - Limit admin sessions","state":"enabled",
  "conditions":{"users":{"includeUsers":[],"includeRoles":["62e90394-69f5-4237-9190-012177145e10"],"excludeUsers":[],"excludeGroups":[],"excludeRoles":[]},
   "applications":{"includeApplications":["All"],"excludeApplications":[]},"clientAppTypes":["all"]},
  "grantControls":null,"sessionControls":{"signInFrequency":{"value":4,"type":"hours","isEnabled":true}}},
 {"id":"p-risky","displayName":"USR - G - Risky sign-ins","state":"enabled",
  "conditions":{"users":{"includeUsers":["All"],"excludeUsers":[],"excludeGroups":[],"excludeRoles":[]},
   "applications":{"includeApplications":["All"],"excludeApplications":[]},"clientAppTypes":["all"],"signInRiskLevels":["medium","high"]},
  "grantControls":{"operator":"OR","builtInControls":["mfa"]},"sessionControls":null},
 {"id":"p-userrisk","displayName":"USR - B - Block high-risk users","state":"enabled",
  "conditions":{"users":{"includeUsers":["All"],"excludeUsers":[],"excludeGroups":[],"excludeRoles":[]},
   "applications":{"includeApplications":["All"],"excludeApplications":[]},"clientAppTypes":["all"],"userRiskLevels":["high"]},
  "grantControls":{"operator":"OR","builtInControls":["block"]},"sessionControls":null},
 {"id":"p-compliant","displayName":"DEV - G - Compliant devices","state":"enabled",
  "conditions":{"users":{"includeUsers":["All"],"excludeUsers":[],"excludeGroups":[],"excludeRoles":[]},
   "applications":{"includeApplications":["All"],"excludeApplications":[]},"clientAppTypes":["all"]},
  "grantControls":{"operator":"AND","builtInControls":["compliantDevice","mfa"]},"sessionControls":null},
 {"id":"p-intune","displayName":"DEV - G - Intune enrolment","state":"enabled",
  "conditions":{"users":{"includeUsers":["All"],"excludeUsers":[],"excludeGroups":[],"excludeRoles":[]},
   "applications":{"includeApplications":["d4ebce55-015a-49b5-a083-c84d1797ae8c"],"excludeApplications":[]},"clientAppTypes":["all"]},
  "grantControls":{"operator":"OR","builtInControls":[],"authenticationStrength":{"id":"custom-push"}},"sessionControls":null},
 {"id":"p-guest","displayName":"GST - B - Block guests <script>alert(1)<\/script> & Co","state":"enabled",
  "conditions":{"users":{"includeUsers":["GuestsOrExternalUsers"],"excludeUsers":[],"excludeGroups":[],"excludeRoles":[]},
   "applications":{"includeApplications":["All"],"excludeApplications":[]},"clientAppTypes":["all"]},
  "grantControls":{"operator":"OR","builtInControls":["block"]},"sessionControls":null},
 {"id":"p-insider","displayName":"USR - B - Block elevated insider risk","state":"enabled",
  "conditions":{"users":{"includeUsers":["All"],"excludeUsers":[],"excludeGroups":[],"excludeRoles":[]},
   "applications":{"includeApplications":["All"],"excludeApplications":[]},"clientAppTypes":["all"],"insiderRiskLevels":"moderate,elevated"},
  "grantControls":{"operator":"OR","builtInControls":["block"]},"sessionControls":null}
]
'@
    (Get-TestState).Page2 = ConvertFrom-PolicyJson @'
[
 {"id":"p-location","displayName":"LOC - B - Block unapproved countries","state":"enabled",
  "conditions":{"users":{"includeUsers":["All"],"excludeUsers":["bg-1"],"excludeGroups":[],"excludeRoles":[]},
   "applications":{"includeApplications":["All"],"excludeApplications":[]},"clientAppTypes":["all"],
   "locations":{"includeLocations":["All"],"excludeLocations":["au-named-location"]}},
  "grantControls":{"operator":"OR","builtInControls":["block"]},"sessionControls":null}
]
'@
    (Get-TestState).AuthStrengths = ConvertFrom-PolicyJson @'
[
 {"id":"00000000-0000-0000-0000-000000000004","displayName":"Phishing-resistant MFA","description":"built in","policyType":"builtIn",
  "allowedCombinations":["windowsHelloForBusiness","fido2","x509CertificateMultiFactor"]},
 {"id":"custom-push","displayName":"Passwordless push","description":"custom","policyType":"custom",
  "allowedCombinations":["fido2","deviceBasedPush"]}
]
'@

    function Initialize-FakeGraph {
        (Get-TestState).FakeGraph = [ordered]@{
            Organization  = { ConvertTo-GraphPage -Items @([pscustomobject]@{ id = (Get-TestState).TenantGuid; displayName = 'Contoso Lab'; verifiedDomains = @([pscustomobject]@{ name = 'contoso.onmicrosoft.com'; isDefault = $false }, [pscustomobject]@{ name = 'contoso.com'; isDefault = $true }) }) }
            PoliciesPage2 = { ConvertTo-GraphPage -Items (Get-TestState).Page2 }
            Policies      = { ConvertTo-GraphPage -Items (Get-TestState).Page1 -NextLink 'https://graph.microsoft.com/v1.0/identity/conditionalAccess/policies?$skiptoken=page2' }
            AuthContexts  = { ConvertTo-GraphPage -Items @() }
            AuthStrengths = { ConvertTo-GraphPage -Items (Get-TestState).AuthStrengths }
            TermsOfUse    = { throw 'Response status code does not indicate success: Forbidden (Forbidden).' }
        }
    }

    function Invoke-FakeGraph {
        param([string]$Uri)
        $key = switch -Regex ($Uri) {
            '/organization' { 'Organization'; break }
            'conditionalAccess/policies\?\$skiptoken=page2' { 'PoliciesPage2'; break }
            'conditionalAccess/policies' { 'Policies'; break }
            'authenticationContextClassReferences' { 'AuthContexts'; break }
            'authenticationStrength' { 'AuthStrengths'; break }
            'termsOfUse/agreements' { 'TermsOfUse'; break }
            default { throw "Unexpected Graph URI in test: $Uri" }
        }
        return (& (Get-TestState).FakeGraph[$key])
    }

    function Get-FakeContext {
        param([string[]]$Scopes = @('Policy.Read.All', 'Directory.Read.All', 'Agreement.Read.All'))
        return [pscustomobject]@{ Account = 'admin@contoso.com'; ClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e'; TenantId = (Get-TestState).TenantGuid; Scopes = $Scopes; AuthType = 'Delegated' }
    }

    function Invoke-AsdScript {
        param([hashtable]$Parameters = @{})
        $global:LASTEXITCODE = 0
        $script:runError = $null
        try {
            $script:runOutput = (& $script:scriptPath @Parameters *>&1 | Out-String)
        }
        catch {
            $script:runError = $_
            $script:runOutput = "$_"
            $global:LASTEXITCODE = -1
        }
        return $global:LASTEXITCODE
    }

    function Get-ReportHtml {
        param([string]$Folder)
        $file = @(Get-ChildItem -LiteralPath $Folder -Filter '*.html' -Recurse -ErrorAction SilentlyContinue) | Select-Object -First 1
        if (-not $file) { return $null }
        return [System.IO.File]::ReadAllText($file.FullName)
    }

    function Get-RecommendationCard {
        param([string]$Html, [string]$Name)
        $start = $Html.IndexOf('<div class="recommendation-title">' + $Name)
        if ($start -lt 0) { return '' }
        $end = $Html.IndexOf('<div class="recommendation-card">', $start + 10)
        if ($end -lt 0) { $end = $Html.Length }
        return $Html.Substring($start, $end - $start)
    }

    function Get-StatNumber {
        param([string]$Html, [string]$CardClass)
        $m = [regex]::Match($Html, '<div class="' + [regex]::Escape($CardClass) + '">\s*<div class="[a-z-]+">([^<]*)</div>\s*<div class="[a-z-]+">([^<]*)</div>')
        if ($m.Success) { return @($m.Groups[1].Value.Trim(), $m.Groups[2].Value.Trim()) }
        return @()
    }

    function Register-CommonMock {
        Mock Get-Module { [pscustomobject]@{ Name = 'Microsoft.Graph.Authentication'; Version = [version]'2.25.0' } } -ParameterFilter { $ListAvailable }
        Mock Start-Process { }
        Mock Start-Sleep { }
        Mock Connect-MgGraph { }
        Mock Disconnect-MgGraph { }
        Mock Invoke-MgGraphRequest { Invoke-FakeGraph -Uri $Uri }
    }
}

AfterAll {
    [System.AppDomain]::CurrentDomain.SetData('AsdCaGetTests', $null)
}

Describe 'asd-ca-get.ps1 file and help' {
    It 'parses without errors' {
        $tokens = $null; $errors = $null
        [void][System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$tokens, [ref]$errors)
        @($errors).Count | Should -Be 0
    }

    It 'is saved as UTF-8 with BOM because it contains non-ASCII symbols (Windows PowerShell 5.1)' {
        $bytes = [System.IO.File]::ReadAllBytes($script:scriptPath)
        ($bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) | Should -BeTrue
    }

    It 'links to the wiki page in comment-based help' {
        $help = Get-Help -Name $script:scriptPath -Full
        ($help.relatedLinks.navigationLink | ForEach-Object { $_.uri + ' ' + $_.linkText }) -join ' ' | Should -Match ([regex]::Escape($script:wikiUrl))
    }

    It 'documents every parameter, at least three examples and the exit codes' {
        $help = Get-Help -Name $script:scriptPath -Full
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$null, [ref]$null)
        $paramNames = @($ast.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath })
        foreach ($name in $paramNames) {
            $entry = @($help.parameters.parameter | Where-Object { $_.name -eq $name })
            $entry.Count | Should -Be 1 -Because "parameter $name must be documented"
            ($entry[0].description | Out-String).Trim() | Should -Not -BeNullOrEmpty -Because "parameter $name needs a description"
        }
        @($help.examples.example).Count | Should -BeGreaterOrEqual 3
        ($help | Out-String) | Should -Match 'Exit codes'
    }

    It 'only sends Graph GET requests and calls no tenant-changing cmdlets' {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$null, [ref]$null)
        $commands = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)
        $names = @($commands | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ })
        @($names | Where-Object { $_ -match '^(New|Set|Update|Remove|Add|Invoke)-Mg' -and $_ -ne 'Invoke-MgGraphRequest' }).Count | Should -Be 0
        foreach ($call in @($commands | Where-Object { $_.GetCommandName() -eq 'Invoke-MgGraphRequest' })) {
            $call.Extent.Text | Should -Match '-Method\s+GET'
        }
    }
}

Describe 'Evaluation against a mocked tenant (existing session, two pages of policies)' {
    BeforeAll {
        Initialize-FakeGraph
        Register-CommonMock
        Mock Get-MgContext { Get-FakeContext }
        $script:outDir = Join-Path $TestDrive 'standard'
        $null = New-Item -ItemType Directory -Path $script:outDir -Force
        $script:exitCode = Invoke-AsdScript -Parameters @{ OutputPath = (Join-Path $script:outDir 'report.html'); NoBrowser = $true }
        $script:html = Get-ReportHtml -Folder $script:outDir
    }

    It 'writes the report and exits 0' {
        $script:exitCode | Should -Be 0
        $script:html | Should -Not -BeNullOrEmpty
    }

    It 'reuses the existing Graph session and leaves it connected' {
        Should -Invoke Connect-MgGraph -Times 0 -Exactly -Scope Describe
        Should -Invoke Disconnect-MgGraph -Times 0 -Exactly -Scope Describe
        Should -Invoke Get-MgContext -Scope Describe
    }

    It 'follows @odata.nextLink so policies on the second page are evaluated' {
        Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Uri -match 'skiptoken=page2' } -Times 1 -Exactly -Scope Describe
        $script:html | Should -Match 'LOC - B - Block unapproved countries</span>'
    }

    It 'reads authentication strengths from the v1.0 endpoint' {
        Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Uri -eq 'https://graph.microsoft.com/v1.0/policies/authenticationStrengthPolicies' } -Times 1 -Exactly -Scope Describe
    }

    It 'shows priority counts as recommendation counts (not hashtable key counts)' {
        # Only "USR - G - Agreement to terms of use" has Low priority.
        $low = [regex]::Match($script:html, '<div class="priority-number">(\d+)</div>\s*<div class="priority-label">LOW Issues')
        $low.Groups[1].Value | Should -Be '1'
    }

    It 'shows summary card counts that match the status badges' {
        foreach ($status in 'compliant', 'partial') {
            $badges = ([regex]::Matches($script:html, '<span class="status-badge ' + $status + '">')).Count
            $card = [regex]::Match($script:html, '<div class="stat-card ' + $status + '">\s*<div class="stat-label">[^<]*</div>\s*<div class="stat-number">(\d+)</div>')
            [int]$card.Groups[1].Value | Should -Be $badges -Because "the $status card must count $status recommendations"
        }
    }

    It 'treats medium+high sign-in risk as matching the "Medium, High" recommendation' {
        $card = Get-RecommendationCard -Html $script:html -Name 'USR - G - Risky sign-ins with strong auth'
        $card | Should -Match 'Configured for medium/high sign-in risk'
        $card | Should -Not -Match 'too broad|May trigger on lower-risk'
    }

    It 'scores a session-only admin policy (no grant controls) as granting access' {
        $card = Get-RecommendationCard -Html $script:html -Name 'ADM - S - Limit admin sessions'
        $card | Should -Match 'Grants access as recommended'
        $card | Should -Match '<span class="status-badge compliant">'
    }

    It 'reads the grant controls operator (AND) correctly' {
        $card = Get-RecommendationCard -Html $script:html -Name 'DEV - G - Compliant devices'
        $card | Should -Not -Match 'Uses OR operator'
        $card | Should -Match 'Requires compliant device'
    }

    It 'recognises guests targeted through includeUsers = GuestsOrExternalUsers' {
        $card = Get-RecommendationCard -Html $script:html -Name 'GST - B - Block guests'
        $card | Should -Match 'Applies to guest/external users'
    }

    It 'does not treat deviceBasedPush as phishing-resistant' {
        $card = Get-RecommendationCard -Html $script:html -Name 'DEV - G - Intune enrolment with strong auth'
        $card | Should -Match 'NOT phishing-resistant'
        $card | Should -Match 'deviceBasedPush'
    }

    It 'matches comma-separated insiderRiskLevels values ("moderate,elevated")' {
        $card = Get-RecommendationCard -Html $script:html -Name 'USR - B - Block users with elevated insider risk'
        $card | Should -Match 'Block elevated insider risk'
        $card | Should -Not -Match '<span class="status-badge missing">'
    }

    It 'does not flag a single break-glass exclusion as a significant exclusion' {
        $card = Get-RecommendationCard -Html $script:html -Name 'USR - G - Require strong auth'
        $card | Should -Not -Match 'significant exclusions'
        $card | Should -Match 'Requires phishing-resistant authentication strength'
    }

    It 'HTML-encodes policy names' {
        $script:html | Should -Not -Match '<script>alert\(1\)<\/script>'
        $script:html | Should -Match '&lt;script&gt;alert\(1\)&lt;/script&gt; &amp; Co'
    }

    It 'reports a Terms of Use permission failure as unreadable data, not as "Not configured"' {
        $script:html | Should -Match 'Incomplete data'
        $script:html | Should -Match 'Agreement\.Read\.All'
    }
}

Describe 'Exit codes, degraded data and JSON export' {
    BeforeEach {
        Initialize-FakeGraph
        Register-CommonMock
        Mock Get-MgContext { Get-FakeContext }
    }

    It 'exits 2 with -FailOnDegraded when a supporting source could not be read' {
        $dir = Join-Path $TestDrive 'degraded'
        Invoke-AsdScript -Parameters @{ OutputPath = (Join-Path $dir 'r.html'); NoBrowser = $true; FailOnDegraded = $true } | Should -Be 2
        Get-ReportHtml -Folder $dir | Should -Not -BeNullOrEmpty
    }

    It 'writes JSON results with -ExportJson' {
        $dir = Join-Path $TestDrive 'json'
        Invoke-AsdScript -Parameters @{ OutputPath = (Join-Path $dir 'r.html'); NoBrowser = $true; ExportJson = $true } | Should -Be 0
        $json = Get-Content -LiteralPath (Join-Path $dir 'r.json') -Raw | ConvertFrom-Json
        $json.Tenant.Id | Should -Be (Get-TestState).TenantGuid
        $json.DataComplete | Should -BeFalse
        @($json.Results).Count | Should -Be 17
        $json.Summary.TotalPolicies | Should -Be 10
        $json.Summary.LowIssues | Should -Be 1
        (@($json.Results | Where-Object { $_.Status -eq 'Compliant' }).Count) | Should -Be $json.Summary.Compliant
        ($json.DataSources | Where-Object { $_.Name -eq 'Terms of Use' }).Status | Should -Be 'Failed'
    }

    It 'exits 0 with -FailOnDegraded when every source was read' {
        (Get-TestState).FakeGraph['TermsOfUse'] = { ConvertTo-GraphPage -Items @() }
        $dir = Join-Path $TestDrive 'complete'
        Invoke-AsdScript -Parameters @{ OutputPath = (Join-Path $dir 'r.html'); NoBrowser = $true; FailOnDegraded = $true } | Should -Be 0
    }

    It 'exits 1 and writes no report when CA policies cannot be read' {
        (Get-TestState).FakeGraph['Policies'] = { throw 'Response status code does not indicate success: Forbidden (Forbidden).' }
        $dir = Join-Path $TestDrive 'nopolicies'
        Invoke-AsdScript -Parameters @{ OutputPath = (Join-Path $dir 'r.html'); NoBrowser = $true } | Should -Be 1
        Get-ReportHtml -Folder $dir | Should -BeNullOrEmpty
        $script:runOutput | Should -Match 'Policy\.Read\.All'
    }

    It 'retries a throttled (429) Graph request and then succeeds' {
        (Get-TestState).ThrottleCount = 0
        (Get-TestState).FakeGraph['Policies'] = {
            (Get-TestState).ThrottleCount++
            if ((Get-TestState).ThrottleCount -eq 1) { throw 'Response status code does not indicate success: TooManyRequests (Too Many Requests).' }
            ConvertTo-GraphPage -Items (Get-TestState).Page1
        }
        $dir = Join-Path $TestDrive 'throttle'
        Invoke-AsdScript -Parameters @{ OutputPath = (Join-Path $dir 'r.html'); NoBrowser = $true } | Should -Be 0
        Should -Invoke Start-Sleep -Times 1 -Exactly
        (Get-TestState).ThrottleCount | Should -Be 2
    }

    It 'writes the report into a folder when -OutputPath is an existing folder' {
        $dir = Join-Path $TestDrive 'folder-output'
        $null = New-Item -ItemType Directory -Path $dir -Force
        Invoke-AsdScript -Parameters @{ OutputPath = $dir; NoBrowser = $true } | Should -Be 0
        @(Get-ChildItem -LiteralPath $dir -Filter 'ASD-CA-Evaluation-Report-*.html').Count | Should -Be 1
    }

    It 'expands ~ in -OutputPath' {
        $name = '.asd-ca-get-pester-' + [guid]::NewGuid().ToString('N')
        $target = Join-Path $HOME $name
        try {
            Invoke-AsdScript -Parameters @{ OutputPath = "~/$name/r.html"; NoBrowser = $true } | Should -Be 0
            Test-Path -LiteralPath (Join-Path $target 'r.html') | Should -BeTrue
        }
        finally {
            Remove-Item -LiteralPath $target -Recurse -Force -ErrorAction SilentlyContinue
            # A script that does not expand ~ creates a literal '~' folder in the current location; remove it.
            $literalTilde = [System.IO.Path]::Combine((Get-Location).ProviderPath, '~')
            Remove-Item -LiteralPath ([System.IO.Path]::Combine($literalTilde, $name)) -Recurse -Force -ErrorAction SilentlyContinue
            if ((Test-Path -LiteralPath $literalTilde) -and -not (Get-ChildItem -LiteralPath $literalTilde -Force)) { Remove-Item -LiteralPath $literalTilde -Force }
        }
    }
}

Describe 'Tenant verification' {
    BeforeEach {
        Initialize-FakeGraph
        Register-CommonMock
        Mock Get-MgContext { Get-FakeContext }
    }

    It 'stops with exit 1 and writes nothing when -TenantId is a different tenant' {
        $dir = Join-Path $TestDrive 'mismatch'
        Invoke-AsdScript -Parameters @{ OutputPath = (Join-Path $dir 'r.html'); NoBrowser = $true; TenantId = 'fabrikam.onmicrosoft.com' } | Should -Be 1
        Test-Path -LiteralPath $dir | Should -BeFalse
        $script:runOutput | Should -Match 'Tenant mismatch'
    }

    It 'accepts any verified domain of the signed-in tenant' {
        $dir = Join-Path $TestDrive 'match-domain'
        Invoke-AsdScript -Parameters @{ OutputPath = (Join-Path $dir 'r.html'); NoBrowser = $true; TenantId = 'CONTOSO.onmicrosoft.com' } | Should -Be 0
    }

    It 'accepts the tenant ID GUID' {
        $dir = Join-Path $TestDrive 'match-guid'
        Invoke-AsdScript -Parameters @{ OutputPath = (Join-Path $dir 'r.html'); NoBrowser = $true; TenantId = (Get-TestState).TenantGuid } | Should -Be 0
    }

    It 'stops with exit 1 when the tenant cannot be read and -TenantId was given' {
        (Get-TestState).FakeGraph['Organization'] = { throw 'Response status code does not indicate success: Forbidden (Forbidden).' }
        Mock Get-MgContext { [pscustomobject]@{ Account = 'a@b.c'; TenantId = $null; Scopes = @('Policy.Read.All'); AuthType = 'Delegated' } }
        $dir = Join-Path $TestDrive 'unverifiable'
        Invoke-AsdScript -Parameters @{ OutputPath = (Join-Path $dir 'r.html'); NoBrowser = $true; TenantId = 'contoso.com' } | Should -Be 1
        Test-Path -LiteralPath $dir | Should -BeFalse
    }

    It 'cannot verify a domain -TenantId when tenant details are unreadable, even with a session tenant ID' {
        (Get-TestState).FakeGraph['Organization'] = { throw 'Response status code does not indicate success: Forbidden (Forbidden).' }
        $dir = Join-Path $TestDrive 'unverifiable-domain'
        Invoke-AsdScript -Parameters @{ OutputPath = (Join-Path $dir 'r.html'); NoBrowser = $true; TenantId = 'contoso.com' } | Should -Be 1
        $script:runOutput | Should -Match 'Cannot verify'
        Test-Path -LiteralPath $dir | Should -BeFalse
    }

    It 'verifies a GUID -TenantId against the session when tenant details are unreadable' {
        (Get-TestState).FakeGraph['Organization'] = { throw 'Response status code does not indicate success: Forbidden (Forbidden).' }
        $dir = Join-Path $TestDrive 'guid-from-context'
        Invoke-AsdScript -Parameters @{ OutputPath = (Join-Path $dir 'r.html'); NoBrowser = $true; TenantId = (Get-TestState).TenantGuid; FailOnDegraded = $true } | Should -Be 2
        Get-ReportHtml -Folder $dir | Should -Match 'Tenant details'
    }
}

Describe 'Sign-in options' {
    BeforeEach {
        Initialize-FakeGraph
        Register-CommonMock
        # No session until Connect-MgGraph runs; the mocked connection lives in a process environment variable.
        $env:ASD_CA_TEST_CONNECTED = $null
        Mock Connect-MgGraph { $env:ASD_CA_TEST_CONNECTED = '1' }
        Mock Disconnect-MgGraph { $env:ASD_CA_TEST_CONNECTED = $null }
        Mock Get-MgContext { if ($env:ASD_CA_TEST_CONNECTED -eq '1') { Get-FakeContext } }
    }

    AfterEach {
        $env:ASD_CA_TEST_CONNECTED = $null
    }

    It 'signs in interactively with least-privilege read scopes (including Agreement.Read.All) and disconnects afterwards' {
        $dir = Join-Path $TestDrive 'interactive'
        Invoke-AsdScript -Parameters @{ OutputPath = (Join-Path $dir 'r.html'); NoBrowser = $true } | Should -Be 0
        Should -Invoke Connect-MgGraph -Times 1 -Exactly -ParameterFilter { ($Scopes -contains 'Policy.Read.All') -and ($Scopes -contains 'Agreement.Read.All') -and -not $UseDeviceAuthentication }
        Should -Invoke Disconnect-MgGraph -Times 1 -Exactly
    }

    It 'uses device code sign-in with -UseDeviceCode' {
        $dir = Join-Path $TestDrive 'device'
        Invoke-AsdScript -Parameters @{ OutputPath = (Join-Path $dir 'r.html'); NoBrowser = $true; UseDeviceCode = $true; TenantId = 'contoso.com' } | Should -Be 0
        Should -Invoke Connect-MgGraph -Times 1 -Exactly -ParameterFilter { $UseDeviceAuthentication -and $TenantId -eq 'contoso.com' }
    }

    It 'uses app-only certificate sign-in with -ClientId and -CertificateThumbprint' {
        $dir = Join-Path $TestDrive 'cert'
        $params = @{ OutputPath = (Join-Path $dir 'r.html'); NoBrowser = $true; ClientId = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee'; CertificateThumbprint = 'ABCDEF'; TenantId = (Get-TestState).TenantGuid }
        Invoke-AsdScript -Parameters $params | Should -Be 0
        Should -Invoke Connect-MgGraph -Times 1 -Exactly -ParameterFilter { $ClientId -eq 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee' -and $CertificateThumbprint -eq 'ABCDEF' -and $TenantId -eq (Get-TestState).TenantGuid }
        Should -Invoke Disconnect-MgGraph -Times 1 -Exactly
    }

    It 'exits 1 without signing in when -SkipConnection is used and there is no session' {
        Mock Get-MgContext { $null }
        $dir = Join-Path $TestDrive 'skip-none'
        Invoke-AsdScript -Parameters @{ OutputPath = (Join-Path $dir 'r.html'); NoBrowser = $true; SkipConnection = $true } | Should -Be 1
        Should -Invoke Connect-MgGraph -Times 0 -Exactly
    }

    It 'disconnects a session it opened when a later step fails' {
        (Get-TestState).FakeGraph['Policies'] = { throw 'Response status code does not indicate success: Forbidden (Forbidden).' }
        $dir = Join-Path $TestDrive 'fail-after-connect'
        Invoke-AsdScript -Parameters @{ OutputPath = (Join-Path $dir 'r.html'); NoBrowser = $true } | Should -Be 1
        Should -Invoke Disconnect-MgGraph -Times 1 -Exactly
    }
}
