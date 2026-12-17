#requires -Version 5.1
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline Pester 5 tests for m365-inactiveusers-get.ps1.
.DESCRIPTION
    Every Microsoft Graph call (Get-MgContext, Connect-MgGraph, Invoke-MgGraphRequest,
    Disconnect-MgGraph), Get-Module, Start-Process and Start-Sleep is mocked with Graph-shaped
    fixtures, so the tests need no tenant, network or signed-in session. Stand-in commands are
    defined when the Microsoft.Graph.Authentication module is not installed.
.EXAMPLE
    Invoke-Pester -Path ./tests/m365-inactiveusers-get.Tests.ps1
#>

BeforeAll {
    # Shared test state lives in the AppDomain so mocks, helpers and It blocks (which Pester runs in
    # different script scopes) all see the same object.
    [System.AppDomain]::CurrentDomain.SetData('M365InactiveUsersTests', @{ TenantGuid = '11111111-2222-3333-4444-555555555555'; FakeGraph = $null; Connected = $false; ThrottleCount = 0 })
    function Get-TestState { return [System.AppDomain]::CurrentDomain.GetData('M365InactiveUsersTests') }
    $script:scriptPath = Join-Path -Path (Split-Path -Parent $PSScriptRoot) -ChildPath 'm365-inactiveusers-get.ps1'
    $script:wikiUrl = 'https://github.com/directorcia/Office365/wiki/Microsoft-365-Inactive-Users-Check-Script'
    $script:e3Sku = '05e9a617-0261-4cee-bb44-138d3ef5d965'
    $script:emsSku = 'efccb6f7-5641-4e0e-bd10-b4976e1bf68e'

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

    function Get-IsoTime {
        param([double]$DaysAgo)
        return (Get-Date).ToUniversalTime().AddDays(-$DaysAgo).ToString('yyyy-MM-ddTHH:mm:ssZ')
    }

    function Get-FixtureUser {
        param(
            [string]$Upn,
            [string]$DisplayName = $Upn,
            [string]$UserType = 'Member',
            [bool]$Enabled = $true,
            [object]$Interactive,
            [object]$NonInteractive,
            [object]$Successful,
            [switch]$NoSignInActivity,
            [string[]]$Skus = @(),
            [object[]]$States = @()
        )
        $signIn = $null
        if (-not $NoSignInActivity) {
            $signIn = [ordered]@{
                lastSignInDateTime               = if ($null -ne $Interactive) { Get-IsoTime $Interactive } else { $null }
                lastNonInteractiveSignInDateTime = if ($null -ne $NonInteractive) { Get-IsoTime $NonInteractive } else { $null }
                lastSuccessfulSignInDateTime     = if ($null -ne $Successful) { Get-IsoTime $Successful } else { $null }
            }
        }
        return [ordered]@{
            id                      = [guid]::NewGuid().ToString()
            userPrincipalName       = $Upn
            displayName             = $DisplayName
            userType                = $UserType
            accountEnabled          = $Enabled
            createdDateTime         = '2023-01-15T00:00:00Z'
            signInActivity          = $signIn
            assignedLicenses        = @($Skus | ForEach-Object { [ordered]@{ skuId = $_; disabledPlans = @() } })
            licenseAssignmentStates = @($States)
        }
    }

    function Get-FixtureUserSet {
        $e3 = '05e9a617-0261-4cee-bb44-138d3ef5d965'
        $ems = 'efccb6f7-5641-4e0e-bd10-b4976e1bf68e'
        $page1 = @(
            (Get-FixtureUser -Upn 'active@contoso.com' -Interactive 5 -NonInteractive 4 -Successful 4 -Skus $e3),
            (Get-FixtureUser -Upn 'noninteractive@contoso.com' -Interactive 200 -NonInteractive 3 -Skus $e3),
            (Get-FixtureUser -Upn 'successonly@contoso.com' -Successful 10),
            (Get-FixtureUser -Upn 'inactive@contoso.com' -Interactive 120 -NonInteractive 100 -Successful 100 -Skus $e3),
            (Get-FixtureUser -Upn 'never@contoso.com' -Skus $e3),
            (Get-FixtureUser -Upn 'nevernull@contoso.com' -NoSignInActivity)
        )
        $page2 = @(
            (Get-FixtureUser -Upn 'disabled@contoso.com' -Enabled $false -Interactive 300 -Skus $e3),
            (Get-FixtureUser -Upn 'today@contoso.com' -Interactive 0.04),
            (Get-FixtureUser -Upn 'guest_fabrikam.com#EXT#@contoso.onmicrosoft.com' -UserType 'Guest' -Interactive 400),
            (Get-FixtureUser -Upn "o'brien&co@contoso.com" -DisplayName '<script>alert(1)</script>' -Interactive 1),
            (Get-FixtureUser -Upn 'licerror@contoso.com' -Interactive 2 -Skus @($ems) -States @([ordered]@{ skuId = $ems; assignedByGroup = 'aaaaaaaa-0000-0000-0000-000000000001'; state = 'Error'; error = 'CountViolation' }))
        )
        return @{ Page1 = $page1; Page2 = $page2 }
    }

    function Initialize-FakeGraph {
        $set = Get-FixtureUserSet
        $state = Get-TestState
        $state.Connected = $false
        $state.ThrottleCount = 0
        $state.Page1 = $set.Page1
        $state.Page2 = $set.Page2
        $state.FakeGraph = @{
            Organization    = { ConvertTo-GraphPage -Items @([ordered]@{ id = (Get-TestState).TenantGuid; displayName = 'Contoso <Lab>'; verifiedDomains = @([ordered]@{ name = 'contoso.onmicrosoft.com'; isDefault = $false }, [ordered]@{ name = 'contoso.com'; isDefault = $true }) }) }
            Skus            = { ConvertTo-GraphPage -Items @([ordered]@{ skuId = '05e9a617-0261-4cee-bb44-138d3ef5d965'; skuPartNumber = 'SPE_E3' }, [ordered]@{ skuId = 'efccb6f7-5641-4e0e-bd10-b4976e1bf68e'; skuPartNumber = 'EMSPREMIUM' }) }
            UsersWithSignIn = { ConvertTo-GraphPage -Items (Get-TestState).Page1 -NextLink 'https://graph.microsoft.com/v1.0/users?$skiptoken=page2' }
            UsersPage2      = { ConvertTo-GraphPage -Items (Get-TestState).Page2 }
            UsersNoSignIn   = { ConvertTo-GraphPage -Items (@((Get-TestState).Page1) + @((Get-TestState).Page2) | ForEach-Object { $u = [ordered]@{}; foreach ($k in $_.Keys) { if ($k -ne 'signInActivity') { $u[$k] = $_[$k] } }; $u }) }
        }
    }

    function Invoke-FakeGraph {
        param([string]$Uri, [string]$Method)
        if ($Method -ne 'GET') { throw "Unexpected Graph method in test: $Method" }
        $key = switch -Regex ($Uri) {
            '/v1\.0/organization' { 'Organization'; break }
            '/v1\.0/subscribedSkus' { 'Skus'; break }
            'skiptoken=page2' { 'UsersPage2'; break }
            '/v1\.0/users\?.*signInActivity' { 'UsersWithSignIn'; break }
            '/v1\.0/users\?' { 'UsersNoSignIn'; break }
            default { throw "Unexpected Graph URI in test: $Uri" }
        }
        return (& (Get-TestState).FakeGraph[$key])
    }

    function Get-FakeContext {
        param([string[]]$Scopes = @('User.Read.All', 'Directory.Read.All', 'AuditLog.Read.All'))
        return [pscustomobject]@{ Account = 'admin@contoso.com'; ClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e'; TenantId = (Get-TestState).TenantGuid; Scopes = $Scopes; AuthType = 'Delegated' }
    }

    function Invoke-InactiveScript {
        param([hashtable]$Parameters = @{})
        $global:LASTEXITCODE = 0
        $script:runError = $null
        $script:runResult = $null
        try {
            $script:runResult = @(& $script:scriptPath @Parameters 6>&1 | Where-Object { $_ -isnot [System.Management.Automation.InformationRecord] })
            $script:runOutput = ''
        }
        catch {
            $script:runError = $_
            $global:LASTEXITCODE = -1
        }
        return $global:LASTEXITCODE
    }

    function Invoke-InactiveScriptText {
        param([hashtable]$Parameters = @{})
        $global:LASTEXITCODE = 0
        try {
            $script:runOutput = (& $script:scriptPath @Parameters *>&1 | Out-String)
        }
        catch {
            $script:runOutput = "$_"
            $global:LASTEXITCODE = -1
        }
        return $global:LASTEXITCODE
    }

    function Get-OutputFile {
        param([string]$Folder, [string]$Filter)
        return @(Get-ChildItem -LiteralPath $Folder -Filter $Filter -ErrorAction SilentlyContinue)
    }

    function Get-CsvRow {
        param([string]$Folder)
        $file = Get-OutputFile -Folder $Folder -Filter '*.csv' | Select-Object -First 1
        if (-not $file) { return @() }
        return @(Import-Csv -LiteralPath $file.FullName)
    }

    function Get-HtmlText {
        param([string]$Folder)
        $file = Get-OutputFile -Folder $Folder -Filter '*.html' | Select-Object -First 1
        if (-not $file) { return $null }
        return [System.IO.File]::ReadAllText($file.FullName)
    }

    function Register-CommonMock {
        Mock Get-Module { [pscustomobject]@{ Name = 'Microsoft.Graph.Authentication'; Version = [version]'2.25.0' } } -ParameterFilter { $ListAvailable }
        Mock Start-Process { }
        Mock Start-Sleep { }
        Mock Connect-MgGraph { (Get-TestState).Connected = $true }
        Mock Disconnect-MgGraph { }
        Mock Invoke-MgGraphRequest { Invoke-FakeGraph -Uri $Uri -Method $Method }
    }
}

AfterAll {
    [System.AppDomain]::CurrentDomain.SetData('M365InactiveUsersTests', $null)
}

Describe 'm365-inactiveusers-get.ps1 file and help' {
    It 'parses without errors' {
        $tokens = $null; $errors = $null
        [void][System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$tokens, [ref]$errors)
        @($errors).Count | Should -Be 0
    }

    It 'is saved as UTF-8 with BOM because it contains non-ASCII symbols (Windows PowerShell 5.1)' {
        $bytes = [System.IO.File]::ReadAllBytes($script:scriptPath)
        ($bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) | Should -BeTrue
    }

    It 'has the wiki page as the first .LINK in comment-based help' {
        $help = Get-Help -Name $script:scriptPath -Full
        $links = @($help.relatedLinks.navigationLink | ForEach-Object { ($_.uri + ' ' + $_.linkText).Trim() })
        $links[0] | Should -Be $script:wikiUrl
    }

    It 'documents every parameter, at least three examples, outputs and the exit codes' {
        $help = Get-Help -Name $script:scriptPath -Full
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$null, [ref]$null)
        $paramNames = @($ast.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath })
        $paramNames.Count | Should -BeGreaterOrEqual 19
        foreach ($name in $paramNames) {
            $entry = @($help.parameters.parameter | Where-Object { $_.name -eq $name })
            $entry.Count | Should -Be 1 -Because "parameter $name must be documented"
            ($entry[0].description | Out-String).Trim() | Should -Not -BeNullOrEmpty -Because "parameter $name needs a description"
        }
        @($help.examples.example).Count | Should -BeGreaterOrEqual 3
        $text = $help | Out-String
        $text | Should -Match 'Exit codes'
        $text | Should -Match 'AuditLog\.Read\.All'
        ($help.returnValues | Out-String) | Should -Match 'PassThru'
    }

    It 'keeps the original parameters and their aliases' {
        $command = Get-Command -Name $script:scriptPath
        foreach ($name in @('DebugMode', 'InactiveDays', 'IncludeGuests', 'GenerateHtmlReport', 'OpenReportInBrowser', 'NoBrowser', 'OutputPath', 'ExportCsv', 'ExportJson', 'TenantId', 'UseDeviceCode', 'ClientId', 'CertificateThumbprint', 'CertificateFilePath', 'CertificatePassword', 'SkipConnection', 'FailOnDegraded')) {
            $command.Parameters.Keys | Should -Contain $name
        }
        $command.Parameters['InactiveDays'].Aliases | Should -Contain 'DaysInactive'
        $command.Parameters['UseDeviceCode'].Aliases | Should -Contain 'Device'
        $command.Parameters['ClientId'].Aliases | Should -Contain 'AppId'
        $command.Parameters['CertificatePassword'].ParameterType | Should -Be ([securestring])
    }

    It 'only sends Graph GET requests and calls no tenant-changing cmdlets' {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$null, [ref]$null)
        $commands = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)
        $names = @($commands | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ })
        @($names | Where-Object { $_ -match '^(New|Set|Update|Remove|Add|Invoke)-Mg' -and $_ -ne 'Invoke-MgGraphRequest' }).Count | Should -Be 0
        $graphCalls = @($commands | Where-Object { $_.GetCommandName() -eq 'Invoke-MgGraphRequest' })
        $graphCalls.Count | Should -BeGreaterThan 0
        foreach ($call in $graphCalls) { $call.Extent.Text | Should -Match '-Method\s+GET' }
    }

    It 'calls Write-Host only inside the Write-Status helper' {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$null, [ref]$null)
        $calls = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Write-Host' }, $true))
        $calls.Count | Should -Be 1
        $parent = $calls[0].Parent
        while ($parent -and $parent -isnot [System.Management.Automation.Language.FunctionDefinitionAst]) { $parent = $parent.Parent }
        $parent.Name | Should -Be 'Write-Status'
    }
}

Describe 'Analysis against a mocked tenant (existing session, two pages of users)' {
    BeforeAll {
        Initialize-FakeGraph
        Register-CommonMock
        Mock Get-MgContext { Get-FakeContext }
        $script:outDir = Join-Path $TestDrive 'standard'
        $script:exitCode = Invoke-InactiveScript -Parameters @{ OutputPath = $script:outDir; NoBrowser = $true }
        $script:rows = Get-CsvRow -Folder $script:outDir
        $script:html = Get-HtmlText -Folder $script:outDir
        $script:byUpn = @{}
        foreach ($row in $script:rows) { $script:byUpn[$row.UserPrincipalName] = $row }
    }

    It 'exits 0 and writes the CSV, HTML report and log (no JSON unless asked)' {
        $script:exitCode | Should -Be 0
        (Get-OutputFile -Folder $script:outDir -Filter 'inactive-users-2*.csv').Count | Should -Be 1
        (Get-OutputFile -Folder $script:outDir -Filter 'inactive-users-report-*.html').Count | Should -Be 1
        (Get-OutputFile -Folder $script:outDir -Filter 'check-inactive-users-*.txt').Count | Should -Be 1
        (Get-OutputFile -Folder $script:outDir -Filter '*.json').Count | Should -Be 0
    }

    It 'reuses the existing Graph session and leaves it connected' {
        Should -Invoke Connect-MgGraph -Times 0 -Exactly -Scope Describe
        Should -Invoke Disconnect-MgGraph -Times 0 -Exactly -Scope Describe
    }

    It 'requests signInActivity with GET and follows @odata.nextLink' {
        Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Method -eq 'GET' -and $Uri -match '/v1\.0/users\?\$select=.*signInActivity' -and $Uri -match '\$top=999' } -Times 1 -Exactly -Scope Describe
        Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Uri -match 'skiptoken=page2' } -Times 1 -Exactly -Scope Describe
        $script:rows.Count | Should -Be 11
        $script:byUpn.ContainsKey('licerror@contoso.com') | Should -BeTrue
    }

    It 'keeps the original CSV columns first and in order' {
        $columns = @($script:rows[0].PSObject.Properties.Name)
        $columns[0..9] -join ',' | Should -Be 'DisplayName,UserPrincipalName,UserType,AccountEnabled,ActivityStatus,LastSignIn,DaysSinceLastSignIn,IsUnlicensed,Licenses,CreatedDate'
        $columns | Should -Contain 'LastInteractiveSignIn'
        $columns | Should -Contain 'LastNonInteractiveSignIn'
        $columns | Should -Contain 'ReviewCategory'
    }

    It 'treats a recent non-interactive sign-in as active and keeps both timestamps' {
        $row = $script:byUpn['noninteractive@contoso.com']
        $row.ActivityStatus | Should -Be 'Active'
        [int]$row.DaysSinceLastSignIn | Should -Be 3
        $row.LastInteractiveSignIn | Should -Not -BeNullOrEmpty
        $row.LastNonInteractiveSignIn | Should -Be $row.LastSignIn
    }

    It 'uses lastSuccessfulSignInDateTime when it is the only timestamp' {
        $script:byUpn['successonly@contoso.com'].ActivityStatus | Should -Be 'Active'
        [int]$script:byUpn['successonly@contoso.com'].DaysSinceLastSignIn | Should -Be 10
    }

    It 'flags users whose most recent sign-in is older than the threshold as inactive' {
        $row = $script:byUpn['inactive@contoso.com']
        $row.ActivityStatus | Should -Be 'Inactive'
        $row.ReviewCategory | Should -Be 'Inactive'
        [int]$row.DaysSinceLastSignIn | Should -Be 100
    }

    It 'reports Never Logged On only when sign-in data is readable and every timestamp is empty' {
        foreach ($upn in @('never@contoso.com', 'nevernull@contoso.com')) {
            $script:byUpn[$upn].ActivityStatus | Should -Be 'Never Logged On'
            $script:byUpn[$upn].LastSignIn | Should -Be 'Never'
            $script:byUpn[$upn].DaysSinceLastSignIn | Should -BeNullOrEmpty
        }
    }

    It 'shows 0 days (not N/A) for a sign-in earlier today' {
        $script:byUpn['today@contoso.com'].DaysSinceLastSignIn | Should -Be '0'
        $script:html | Should -Match '<td>today@contoso\.com</td>\s*<td class="status-active">Active</td>\s*<td>[^<]+</td>\s*<td>0</td>'
    }

    It 'separates disabled accounts from the inactive, never and active totals' {
        $row = $script:byUpn['disabled@contoso.com']
        $row.AccountEnabled | Should -Be 'False'
        $row.AccountState | Should -Be 'Disabled'
        $row.ReviewCategory | Should -Be 'Disabled'
        @($script:rows | Where-Object { $_.ReviewCategory -eq 'Inactive' }).UserPrincipalName | Should -Not -Contain 'disabled@contoso.com'
        $script:html | Should -Match 'Disabled Accounts \(1\)'
        $script:html | Should -Match '<h3>2</h3><p>Inactive Users \(enabled\)</p>'
        $script:html | Should -Match '<h3>1</h3><p>Disabled Accounts</p>'
    }

    It 'resolves licence SKU names, group-based assignments and assignment errors' {
        $script:byUpn['inactive@contoso.com'].Licenses | Should -Be 'Licensed (1): SPE_E3'
        $script:byUpn['inactive@contoso.com'].IsUnlicensed | Should -Be 'False'
        $script:byUpn['successonly@contoso.com'].Licenses | Should -Be 'No licenses assigned'
        $row = $script:byUpn['licerror@contoso.com']
        $row.LicenseSkus | Should -Be 'EMSPREMIUM'
        $row.GroupAssignedLicenseCount | Should -Be '1'
        $row.LicenseAssignmentErrors | Should -Be 'EMSPREMIUM (CountViolation)'
        $script:html | Should -Match '<h3>2</h3><p>Licensed &amp; Inactive/Never</p>'
    }

    It 'shows the tenant name and the signed-in account separately and HTML-encodes Graph values' {
        $script:html | Should -Match 'Tenant: Contoso &lt;Lab&gt; \(contoso\.com, 11111111-2222-3333-4444-555555555555\)'
        $script:html | Should -Match 'Connected as: admin@contoso\.com'
        $script:html | Should -Not -Match '<script>alert'
        $script:html | Should -Match '</script>\s*</body>'
        $script:html | Should -Match '&lt;script&gt;alert\(1\)&lt;/script&gt;'
        $script:html | Should -Match 'o&#39;brien&amp;co@contoso\.com'
    }

    It 'includes the guest by default and does not open a browser with -NoBrowser' {
        $script:byUpn.ContainsKey('guest_fabrikam.com#EXT#@contoso.onmicrosoft.com') | Should -BeTrue
        Should -Invoke Start-Process -Times 0 -Exactly -Scope Describe
    }
}

Describe 'Sign-in activity cannot be read (no Entra ID P1 or missing AuditLog.Read.All)' {
    BeforeAll {
        Initialize-FakeGraph
        (Get-TestState).FakeGraph['UsersWithSignIn'] = { throw 'Response status code does not indicate success: Forbidden (Forbidden). Authentication_RequestFromNonPremiumTenantOrB2CTenant' }
        Register-CommonMock
        Mock Get-MgContext { Get-FakeContext }
        $script:outDir = Join-Path $TestDrive 'degraded'
        $script:exitCode = Invoke-InactiveScript -Parameters @{ OutputPath = $script:outDir; NoBrowser = $true; ExportJson = $true }
        $script:rows = Get-CsvRow -Folder $script:outDir
        $script:html = Get-HtmlText -Folder $script:outDir
        $script:json = Get-Content -Raw -LiteralPath (Get-OutputFile -Folder $script:outDir -Filter '*.json')[0].FullName | ConvertFrom-Json
    }

    It 'still writes the reports and exits 0 without -FailOnDegraded' {
        $script:exitCode | Should -Be 0
        $script:rows.Count | Should -Be 11
    }

    It 'falls back to reading users without signInActivity' {
        Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Uri -match '/v1\.0/users\?' -and $Uri -notmatch 'signInActivity' } -Times 1 -Exactly -Scope Describe
    }

    It 'reports activity as Unknown instead of Never Logged On' {
        @($script:rows | Where-Object { $_.ActivityStatus -eq 'Never Logged On' }).Count | Should -Be 0
        @($script:rows | Where-Object { $_.AccountEnabled -eq 'True' -and $_.ActivityStatus -eq 'Unknown' }).Count | Should -Be 10
        @($script:rows | Where-Object { $_.AccountEnabled -eq 'True' } | ForEach-Object { $_.ReviewCategory } | Sort-Object -Unique) | Should -Be 'Sign-in data unavailable'
        $script:rows[0].LastSignIn | Should -Be 'Unknown'
    }

    It 'marks the data as incomplete in the HTML and JSON' {
        $script:html | Should -Match 'Incomplete data \(degraded\)'
        $script:html | Should -Match 'Microsoft Entra ID P1/P2'
        $script:json.DataQuality.Complete | Should -BeFalse
        $script:json.Metadata.SignInDataAvailable | Should -BeFalse
        $script:json.Summary.UnknownActivity | Should -Be 10
    }

    It 'exits 2 with -FailOnDegraded' {
        $code = Invoke-InactiveScript -Parameters @{ OutputPath = (Join-Path $TestDrive 'degraded-fail'); NoBrowser = $true; FailOnDegraded = $true }
        $code | Should -Be 2
        (Get-OutputFile -Folder (Join-Path $TestDrive 'degraded-fail') -Filter '*.csv').Count | Should -Be 1
    }
}

Describe 'Graph returns no signInActivity for any user' {
    It 'reports Unknown and degraded data instead of Never Logged On' {
        Initialize-FakeGraph
        $state = Get-TestState
        foreach ($u in @($state.Page1) + @($state.Page2)) { $u['signInActivity'] = $null }
        Register-CommonMock
        Mock Get-MgContext { Get-FakeContext }
        $out = Join-Path $TestDrive 'nosignin'
        Invoke-InactiveScript -Parameters @{ OutputPath = $out; NoBrowser = $true; FailOnDegraded = $true } | Should -Be 2
        $rows = Get-CsvRow -Folder $out
        @($rows | Where-Object { $_.ActivityStatus -eq 'Never Logged On' }).Count | Should -Be 0
    }
}

Describe 'Graph throttling and transient errors' {
    It 'retries a 429 response and completes' {
        Initialize-FakeGraph
        (Get-TestState).FakeGraph['UsersWithSignIn'] = {
            $state = Get-TestState
            if ($state.ThrottleCount -lt 1) { $state.ThrottleCount++; throw 'Response status code does not indicate success: TooManyRequests (Too Many Requests).' }
            ConvertTo-GraphPage -Items $state.Page1 -NextLink 'https://graph.microsoft.com/v1.0/users?$skiptoken=page2'
        }
        Register-CommonMock
        Mock Get-MgContext { Get-FakeContext }
        $out = Join-Path $TestDrive 'throttle'
        Invoke-InactiveScript -Parameters @{ OutputPath = $out; NoBrowser = $true; FailOnDegraded = $true } | Should -Be 0
        Should -Invoke Start-Sleep -Times 1 -Exactly
        (Get-CsvRow -Folder $out).Count | Should -Be 11
    }

    It 'fails with exit 1 and writes nothing when users cannot be read at all' {
        Initialize-FakeGraph
        (Get-TestState).FakeGraph['UsersWithSignIn'] = { throw 'Response status code does not indicate success: Forbidden (Forbidden).' }
        (Get-TestState).FakeGraph['UsersNoSignIn'] = { throw 'Response status code does not indicate success: Forbidden (Forbidden).' }
        Register-CommonMock
        Mock Get-MgContext { if ((Get-TestState).Connected) { Get-FakeContext } }
        $out = Join-Path $TestDrive 'users-denied'
        Invoke-InactiveScript -Parameters @{ OutputPath = $out; NoBrowser = $true } | Should -Be 1
        Test-Path -LiteralPath $out | Should -BeFalse
        Should -Invoke Disconnect-MgGraph -Times 1 -Exactly
    }
}

Describe 'Tenant verification' {
    BeforeEach {
        Initialize-FakeGraph
        Register-CommonMock
        Mock Get-MgContext { Get-FakeContext }
    }

    It 'stops with exit 1 and writes no file when -TenantId does not match' {
        $out = Join-Path $TestDrive 'mismatch'
        Invoke-InactiveScript -Parameters @{ OutputPath = $out; NoBrowser = $true; TenantId = '99999999-9999-9999-9999-999999999999' } | Should -Be 1
        Test-Path -LiteralPath $out | Should -BeFalse
        Should -Invoke Invoke-MgGraphRequest -ParameterFilter { $Uri -match '/v1\.0/users' } -Times 0 -Exactly
    }

    It 'accepts a verified domain as -TenantId' {
        $out = Join-Path $TestDrive 'domain'
        Invoke-InactiveScript -Parameters @{ OutputPath = $out; NoBrowser = $true; TenantId = 'CONTOSO.onmicrosoft.com' } | Should -Be 0
        (Get-OutputFile -Folder $out -Filter '*.csv').Count | Should -Be 1
    }

    It 'stops with exit 1 when -TenantId is given but the organization cannot be read' {
        (Get-TestState).FakeGraph['Organization'] = { throw 'Response status code does not indicate success: Forbidden (Forbidden).' }
        $out = Join-Path $TestDrive 'org-denied'
        Invoke-InactiveScript -Parameters @{ OutputPath = $out; NoBrowser = $true; TenantId = (Get-TestState).TenantGuid } | Should -Be 1
        Test-Path -LiteralPath $out | Should -BeFalse
    }

    It 'continues as degraded when the organization cannot be read and no -TenantId is given' {
        (Get-TestState).FakeGraph['Organization'] = { throw 'Response status code does not indicate success: Forbidden (Forbidden).' }
        $out = Join-Path $TestDrive 'org-degraded'
        Invoke-InactiveScript -Parameters @{ OutputPath = $out; NoBrowser = $true } | Should -Be 0
        Invoke-InactiveScript -Parameters @{ OutputPath = (Join-Path $TestDrive 'org-degraded-2'); NoBrowser = $true; FailOnDegraded = $true } | Should -Be 2
        (Get-HtmlText -Folder $out) | Should -Match 'Tenant details could not be read'
    }
}

Describe 'Sign-in and session handling' {
    BeforeEach {
        Initialize-FakeGraph
        Register-CommonMock
    }

    It 'signs in with the required scopes when there is no session and disconnects afterwards' {
        Mock Get-MgContext { if ((Get-TestState).Connected) { Get-FakeContext } }
        Invoke-InactiveScript -Parameters @{ OutputPath = (Join-Path $TestDrive 'signin'); NoBrowser = $true } | Should -Be 0
        Should -Invoke Connect-MgGraph -Times 1 -Exactly -ParameterFilter { $Scopes -contains 'AuditLog.Read.All' -and $Scopes -contains 'User.Read.All' -and -not $UseDeviceAuthentication }
        Should -Invoke Disconnect-MgGraph -Times 1 -Exactly
    }

    It 'does not reuse a session that lacks AuditLog.Read.All' {
        Mock Get-MgContext { if ((Get-TestState).Connected) { Get-FakeContext } else { Get-FakeContext -Scopes @('User.Read.All') } }
        Invoke-InactiveScript -Parameters @{ OutputPath = (Join-Path $TestDrive 'rescope'); NoBrowser = $true } | Should -Be 0
        Should -Invoke Connect-MgGraph -Times 1 -Exactly
        Should -Invoke Disconnect-MgGraph -Times 1 -Exactly
    }

    It 'uses device code sign-in with -UseDeviceCode' {
        Mock Get-MgContext { if ((Get-TestState).Connected) { Get-FakeContext } }
        Invoke-InactiveScript -Parameters @{ OutputPath = (Join-Path $TestDrive 'device'); NoBrowser = $true; Device = $true } | Should -Be 0
        Should -Invoke Connect-MgGraph -Times 1 -Exactly -ParameterFilter { $UseDeviceAuthentication }
    }

    It '-SkipConnection exits 1 without signing in when there is no session' {
        Mock Get-MgContext { }
        $out = Join-Path $TestDrive 'skip-none'
        Invoke-InactiveScript -Parameters @{ OutputPath = $out; NoBrowser = $true; SkipConnection = $true } | Should -Be 1
        Should -Invoke Connect-MgGraph -Times 0 -Exactly
        Test-Path -LiteralPath $out | Should -BeFalse
    }

    It '-SkipConnection reuses a session even without the listed scopes and never disconnects it' {
        Mock Get-MgContext { Get-FakeContext -Scopes @() }
        Invoke-InactiveScript -Parameters @{ OutputPath = (Join-Path $TestDrive 'skip-reuse'); NoBrowser = $true; SkipConnection = $true } | Should -Be 0
        Should -Invoke Connect-MgGraph -Times 0 -Exactly
        Should -Invoke Disconnect-MgGraph -Times 0 -Exactly
    }

    It 'uses app-only certificate sign-in and disconnects even when it stops early on a tenant mismatch' {
        Mock Get-MgContext { if ((Get-TestState).Connected) { [pscustomobject]@{ Account = $null; ClientId = 'app-123'; TenantId = (Get-TestState).TenantGuid; Scopes = @('User.Read.All', 'AuditLog.Read.All'); AuthType = 'AppOnly' } } }
        $out = Join-Path $TestDrive 'cert-mismatch'
        Invoke-InactiveScript -Parameters @{ OutputPath = $out; NoBrowser = $true; AppId = 'app-123'; CertificateThumbprint = 'ABCDEF'; TenantId = 'fabrikam.com' } | Should -Be 1
        Should -Invoke Connect-MgGraph -Times 1 -Exactly -ParameterFilter { $ClientId -eq 'app-123' -and $CertificateThumbprint -eq 'ABCDEF' -and $TenantId -eq 'fabrikam.com' }
        Should -Invoke Disconnect-MgGraph -Times 1 -Exactly
        Test-Path -LiteralPath $out | Should -BeFalse
    }

    It 'shows an app-only session as the connected identity' {
        Mock Get-MgContext { if ((Get-TestState).Connected) { [pscustomobject]@{ Account = $null; ClientId = 'app-123'; TenantId = (Get-TestState).TenantGuid; Scopes = @('User.Read.All', 'AuditLog.Read.All'); AuthType = 'AppOnly' } } }
        $out = Join-Path $TestDrive 'cert-ok'
        Invoke-InactiveScript -Parameters @{ OutputPath = $out; NoBrowser = $true; ClientId = 'app-123'; CertificateThumbprint = 'ABCDEF'; TenantId = (Get-TestState).TenantGuid } | Should -Be 0
        (Get-HtmlText -Folder $out) | Should -Match 'Connected as: app app-123 \(app-only\)'
    }

    It 'exits 1 when the certificate file does not exist' {
        Mock Get-MgContext { }
        Invoke-InactiveScript -Parameters @{ OutputPath = (Join-Path $TestDrive 'cert-file'); NoBrowser = $true; ClientId = 'app-123'; CertificateFilePath = (Join-Path $TestDrive 'missing.pfx'); TenantId = 'contoso.com' } | Should -Be 1
        Should -Invoke Connect-MgGraph -Times 0 -Exactly
    }

    It 'exits 1 and does not disconnect when sign-in fails' {
        Mock Get-MgContext { }
        Mock Connect-MgGraph { throw 'User canceled authentication.' }
        Invoke-InactiveScript -Parameters @{ OutputPath = (Join-Path $TestDrive 'signin-fail'); NoBrowser = $true } | Should -Be 1
        Should -Invoke Disconnect-MgGraph -Times 0 -Exactly
    }

    It 'exits 1 when Microsoft.Graph.Authentication is missing and -SkipModuleInstall is used' {
        Mock Get-MgContext { Get-FakeContext }
        Mock Get-Module { } -ParameterFilter { $ListAvailable }
        Invoke-InactiveScript -Parameters @{ OutputPath = (Join-Path $TestDrive 'nomodule'); NoBrowser = $true; SkipModuleInstall = $true } | Should -Be 1
        Should -Invoke Invoke-MgGraphRequest -Times 0 -Exactly
    }
}

Describe 'Output options' {
    BeforeEach {
        Initialize-FakeGraph
        Register-CommonMock
        Mock Get-MgContext { Get-FakeContext }
    }

    It 'uses a file -OutputPath for the HTML report and derives the other file names' {
        $folder = Join-Path $TestDrive 'named'
        Invoke-InactiveScript -Parameters @{ OutputPath = (Join-Path $folder 'contoso.html'); NoBrowser = $true; ExportJson = $true } | Should -Be 0
        @(Get-ChildItem -LiteralPath $folder | ForEach-Object { $_.Name } | Sort-Object) -join ',' | Should -Be 'contoso-log.txt,contoso.csv,contoso.html,contoso.json'
    }

    It 'expands ~ in -OutputPath' {
        $name = 'm365iu-pester-' + [guid]::NewGuid().ToString('N')
        try {
            Invoke-InactiveScript -Parameters @{ OutputPath = "~/$name/"; NoBrowser = $true } | Should -Be 0
            (Get-OutputFile -Folder (Join-Path $HOME $name) -Filter '*.csv').Count | Should -Be 1
        }
        finally {
            Remove-Item -LiteralPath (Join-Path $HOME $name) -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    It 'writes valid JSON with metadata, summary and users' {
        $out = Join-Path $TestDrive 'json'
        Invoke-InactiveScript -Parameters @{ OutputPath = $out; NoBrowser = $true; ExportJson = $true } | Should -Be 0
        $json = Get-Content -Raw -LiteralPath (Get-OutputFile -Folder $out -Filter '*.json')[0].FullName | ConvertFrom-Json
        $json.Metadata.TenantId | Should -Be (Get-TestState).TenantGuid
        $json.Metadata.ConnectedAs | Should -Be 'admin@contoso.com'
        $json.DataQuality.Complete | Should -BeTrue
        @($json.Users).Count | Should -Be 11
        $s = $json.Summary
        ($s.ActiveUsers + $s.InactiveUsers + $s.NeverLoggedOn + $s.UnknownActivity + $s.DisabledUsers) | Should -Be $s.TotalUsers
        $s.DisabledUsers | Should -Be 1
        $s.InactiveUsers | Should -Be 2
        $s.NeverLoggedOn | Should -Be 2
    }

    It 'skips the HTML and CSV when they are turned off' {
        $out = Join-Path $TestDrive 'none'
        Invoke-InactiveScript -Parameters @{ OutputPath = $out; GenerateHtmlReport = $false; ExportCsv = $false; ExportJson = $true } | Should -Be 0
        (Get-OutputFile -Folder $out -Filter '*.html').Count | Should -Be 0
        (Get-OutputFile -Folder $out -Filter '*.csv').Count | Should -Be 0
        (Get-OutputFile -Folder $out -Filter '*.json').Count | Should -Be 1
        Should -Invoke Start-Process -Times 0 -Exactly
    }

    It 'excludes guests with -IncludeGuests:$false' {
        $out = Join-Path $TestDrive 'noguests'
        Invoke-InactiveScript -Parameters @{ OutputPath = $out; NoBrowser = $true; IncludeGuests = $false } | Should -Be 0
        $rows = Get-CsvRow -Folder $out
        $rows.Count | Should -Be 10
        @($rows | Where-Object { $_.UserType -eq 'Guest' }).Count | Should -Be 0
    }

    It 'honours -DaysInactive as an alias of -InactiveDays' {
        $out = Join-Path $TestDrive 'threshold'
        Invoke-InactiveScript -Parameters @{ OutputPath = $out; NoBrowser = $true; DaysInactive = 365 } | Should -Be 0
        $row = Get-CsvRow -Folder $out | Where-Object { $_.UserPrincipalName -eq 'inactive@contoso.com' }
        $row.ActivityStatus | Should -Be 'Active'
    }

    It 'returns the user objects with -PassThru' {
        Invoke-InactiveScript -Parameters @{ OutputPath = (Join-Path $TestDrive 'passthru'); NoBrowser = $true; PassThru = $true } | Should -Be 0
        $script:runResult.Count | Should -Be 11
        @($script:runResult | Where-Object { $_.UserPrincipalName -eq 'never@contoso.com' })[0].ActivityStatus | Should -Be 'Never Logged On'
    }

    It 'writes per-user details with -DebugMode' {
        $code = Invoke-InactiveScriptText -Parameters @{ OutputPath = (Join-Path $TestDrive 'debug'); NoBrowser = $true; DebugMode = $true }
        $code | Should -Be 0
        $script:runOutput | Should -Match 'DEBUG: noninteractive@contoso\.com'
        $script:runOutput | Should -Match 'Non-interactive:'
    }
}

Describe 'Opening the report in a browser' -Skip:(-not $IsLinux) {
    BeforeEach {
        Initialize-FakeGraph
        Register-CommonMock
        Mock Get-MgContext { Get-FakeContext }
        $script:savedDisplay = $env:DISPLAY
        $script:savedWayland = $env:WAYLAND_DISPLAY
    }
    AfterEach {
        $env:DISPLAY = $script:savedDisplay
        $env:WAYLAND_DISPLAY = $script:savedWayland
    }

    It 'skips Start-Process on Linux without a display (default -OpenReportInBrowser)' {
        $env:DISPLAY = $null
        $env:WAYLAND_DISPLAY = $null
        Invoke-InactiveScript -Parameters @{ OutputPath = (Join-Path $TestDrive 'headless') } | Should -Be 0
        Should -Invoke Start-Process -Times 0 -Exactly
    }

    It 'opens the report when a display is available' {
        $env:DISPLAY = ':0'
        Invoke-InactiveScript -Parameters @{ OutputPath = (Join-Path $TestDrive 'desktop') } | Should -Be 0
        Should -Invoke Start-Process -Times 1 -Exactly -ParameterFilter { $FilePath -like '*.html' }
    }
}
