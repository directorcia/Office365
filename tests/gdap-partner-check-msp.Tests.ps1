#requires -Version 5.1
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline Pester tests for gdap-partner-check-msp.ps1 (v1.0.0).
.DESCRIPTION
    Microsoft Graph calls are mocked. The tests need no tenant, network or
    signed-in session, and they never call a live customer tenant.
.EXAMPLE
    Invoke-Pester -Path ./tests/gdap-partner-check-msp.Tests.ps1
#>

BeforeAll {
    [System.AppDomain]::CurrentDomain.SetData('GdapMspTests', @{})
    function Get-TestState { return [System.AppDomain]::CurrentDomain.GetData('GdapMspTests') }

    $script:scriptPath = Join-Path -Path (Split-Path -Parent $PSScriptRoot) -ChildPath 'gdap-partner-check-msp.ps1'
    $script:wikiUrl = 'https://github.com/directorcia/Office365/wiki/GDAP-Partner-Check-MSP'
    $script:partnerTenantId = '11111111-2222-4333-8444-555555555555'
    $script:clientId = '99999999-8888-4777-8666-555555555555'
    $script:thumbprint = 'ABCDEF0123456789ABCDEF0123456789ABCDEF01'
    $script:customerA = 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa'
    $script:customerB = 'bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb'
    $script:customerC = 'cccccccc-cccc-4ccc-8ccc-cccccccccccc'
    $script:otherPartner = 'dddddddd-dddd-4ddd-8ddd-dddddddddddd'
    $script:stubNames = @('Get-MgContext', 'Connect-MgGraph', 'Disconnect-MgGraph', 'Invoke-MgGraphRequest')
    $script:createdStubs = New-Object 'System.Collections.Generic.List[string]'

    Import-Module Microsoft.Graph.Authentication -ErrorAction SilentlyContinue

    $stubs = @{
        'Get-MgContext'         = { [CmdletBinding()] param() }
        'Connect-MgGraph'       = { [CmdletBinding()] param([string]$TenantId, [string]$ClientId, [string]$CertificateThumbprint, [object]$Certificate, [string[]]$Scopes, [switch]$NoWelcome, [switch]$UseDeviceCode) $null = $TenantId, $ClientId, $CertificateThumbprint, $Certificate, $Scopes, $NoWelcome, $UseDeviceCode }
        'Disconnect-MgGraph'    = { [CmdletBinding()] param() }
        'Invoke-MgGraphRequest' = { [CmdletBinding()] param([string]$Method, [string]$Uri, [string]$OutputType) $null = $Method, $Uri, $OutputType }
    }
    foreach ($name in $script:stubNames) {
        if (-not (Get-Command -Name $name -ErrorAction SilentlyContinue)) {
            Set-Item -Path ('Function:\global:' + $name) -Value $stubs[$name]
            $script:createdStubs.Add($name)
        }
    }

    function Get-GraphErrorFixture {
        param([int]$Status, [string]$Message, [string]$RetryAfter)
        $exception = New-Object System.Net.Http.HttpRequestException($Message)
        $exception | Add-Member -NotePropertyName StatusCode -NotePropertyValue $Status -Force
        if ($RetryAfter) {
            $headers = New-Object 'System.Collections.Generic.Dictionary[string,System.Collections.Generic.IEnumerable[string]]'
            $headers['Retry-After'] = [string[]]@($RetryAfter)
            $response = [pscustomobject]@{ StatusCode = $Status; Headers = $headers }
            $exception | Add-Member -NotePropertyName Response -NotePropertyValue $response -Force
        }
        return $exception
    }

    function Initialize-FakePartner {
        $state = Get-TestState
        $state.Clear()
        $state.CurrentTenant = $null
        $state.Connects = New-Object 'System.Collections.Generic.List[string]'
        $state.Disconnects = 0
        $state.Calls = New-Object 'System.Collections.Generic.List[object]'
        $state.Sleeps = New-Object 'System.Collections.Generic.List[int]'
        $state.CustomerPageSize = 0
        $state.ThrottleRemaining = @{}
        $state.CustomerErrors = @{}
        $state.Customers = @(
            @{ id = $script:customerA; tenantId = $script:customerA; displayName = 'Contoso' }
            @{ id = $script:customerB; tenantId = $script:customerB; displayName = 'Fabrikam' }
        )
        $state.Relationships = @(
            @{ id = 'rel-a'; status = 'active'; displayName = 'Contoso GDAP'; customer = @{ tenantId = $script:customerA; displayName = 'Contoso' } }
            @{ id = 'rel-b'; status = 'expired'; displayName = 'Fabrikam GDAP'; customer = @{ tenantId = $script:customerB; displayName = 'Fabrikam' } }
        )
        $state.Partners = @{
            $script:customerA = @(
                @{ tenantId = $script:partnerTenantId; isServiceProvider = $true }
                @{ tenantId = $script:otherPartner; isServiceProvider = $true }
            )
            $script:customerB = @(
                @{ tenantId = $script:partnerTenantId; isServiceProvider = $true }
            )
        }
        $state.Names = @{
            $script:partnerTenantId = 'CIAOPS Partner'
            $script:otherPartner    = 'Unexpected CSP'
        }
        $state.Audits = @{
            $script:customerA = @(
                @{ activityDateTime = '2026-12-20T01:02:03Z'; activityDisplayName = 'Add partner to company' }
            )
            $script:customerB = @()
        }
        $state.SignIns = @{
            $script:customerA = @(
                @{ createdDateTime = '2026-12-21T04:05:06Z'; homeTenantId = $script:otherPartner; crossTenantAccessType = 'serviceProvider'; userPrincipalName = 'tech@unexpected.example' }
            )
            $script:customerB = @()
        }
        $state.SignInErrors = @{}
    }

    function Get-PagedFixture {
        param([object[]]$Items, [string]$Uri, [int]$PageSize)
        $size = $PageSize
        if ($size -le 0) { return @{ value = [object[]]@($Items) } }
        $skip = 0
        if ($Uri -match 'skiptoken=(\d+)') { $skip = [int]$Matches[1] }
        $page = @($Items | Select-Object -Skip $skip -First $size)
        $result = @{ value = [object[]]$page }
        if ($skip + $size -lt @($Items).Count) {
            $base = $Uri -replace '&?\$skiptoken=\d+', ''
            $sep = if ($base -match '\?') { '&' } else { '?' }
            $result['@odata.nextLink'] = 'https://graph.microsoft.com/' + $base.TrimStart('/') + $sep + '$skiptoken=' + ($skip + $size)
        }
        return $result
    }

    function Invoke-FakeGraph {
        param([string]$Method, [string]$Uri)
        $state = Get-TestState
        $state.Calls.Add([pscustomobject]@{ Method = $Method; Uri = $Uri; TenantId = $state.CurrentTenant })
        if ($Method -ne 'GET') { throw "The MSP script must only send GET requests. Received $Method $Uri" }

        $path = $Uri -replace '^https://graph\.microsoft\.com/', ''
        $path = $path.TrimStart('/')

        if ($path -match '^v1\.0/tenantRelationships/delegatedAdminCustomers') {
            return Get-PagedFixture -Items @($state.Customers) -Uri $path -PageSize ([int]$state.CustomerPageSize)
        }
        if ($path -match '^v1\.0/tenantRelationships/delegatedAdminRelationships') {
            return @{ value = [object[]]@($state.Relationships) }
        }
        if ($path -match '^v1\.0/policies/crossTenantAccessPolicy/partners') {
            $tenant = [string]$state.CurrentTenant
            if ($state.ThrottleRemaining.ContainsKey($tenant) -and [int]$state.ThrottleRemaining[$tenant] -gt 0) {
                $state.ThrottleRemaining[$tenant] = [int]$state.ThrottleRemaining[$tenant] - 1
                throw (Get-GraphErrorFixture -Status 429 -Message 'Microsoft Graph returned HTTP 429.' -RetryAfter '0')
            }
            if ($state.CustomerErrors.ContainsKey($tenant)) {
                throw $state.CustomerErrors[$tenant]
            }
            $partners = @()
            if ($state.Partners.ContainsKey($tenant)) { $partners = @($state.Partners[$tenant]) }
            return @{ value = [object[]]$partners }
        }
        if ($path -match "findTenantInformationByTenantId\(tenantId='([^']+)'\)") {
            $id = $Matches[1]
            $name = $id
            if ($state.Names.ContainsKey($id)) { $name = $state.Names[$id] }
            return @{ displayName = $name; tenantId = $id }
        }
        if ($path -match '^v1\.0/auditLogs/directoryAudits') {
            $tenant = [string]$state.CurrentTenant
            $audits = @()
            if ($state.Audits.ContainsKey($tenant)) { $audits = @($state.Audits[$tenant]) }
            return @{ value = [object[]]$audits }
        }
        if ($path -match '^v1\.0/auditLogs/signIns') {
            $tenant = [string]$state.CurrentTenant
            if ($state.SignInErrors.ContainsKey($tenant)) { throw $state.SignInErrors[$tenant] }
            $signIns = @()
            if ($state.SignIns.ContainsKey($tenant)) { $signIns = @($state.SignIns[$tenant]) }
            return @{ value = [object[]]$signIns }
        }
        throw "Unexpected GET in test: $Uri (tenant $($state.CurrentTenant))"
    }

    function Register-CommonMock {
        Mock Get-MgContext {
            $state = Get-TestState
            if ([string]::IsNullOrWhiteSpace([string]$state.CurrentTenant)) { return $null }
            [pscustomobject]@{ Account = ''; TenantId = $state.CurrentTenant; Scopes = @(); AuthType = 'AppOnly' }
        }
        Mock Connect-MgGraph {
            $state = Get-TestState
            $tenant = $TenantId
            if ([string]::IsNullOrWhiteSpace($tenant)) { $tenant = $script:partnerTenantId }
            $state.CurrentTenant = $tenant
            $state.Connects.Add($tenant)
        }
        Mock Disconnect-MgGraph {
            $state = Get-TestState
            $state.Disconnects++
            $state.CurrentTenant = $null
        }
        Mock Invoke-MgGraphRequest { Invoke-FakeGraph -Method $Method -Uri $Uri }
        Mock Start-Sleep {
            param([int]$Seconds)
            (Get-TestState).Sleeps.Add($Seconds)
        }
    }

    function Invoke-MspScript {
        param([hashtable]$Parameters = @{})
        $defaults = @{
            Headless               = $true
            PartnerTenantId        = $script:partnerTenantId
            ClientId               = $script:clientId
            CertificateThumbprint  = $script:thumbprint
            SkipNameLookup         = $true
            InformationAction      = 'SilentlyContinue'
            WarningAction          = 'SilentlyContinue'
        }
        foreach ($key in $Parameters.Keys) { $defaults[$key] = $Parameters[$key] }
        $script:runError = $null
        $script:runRows = @()
        try {
            $script:runRows = @(& $script:scriptPath @defaults)
        }
        catch {
            $script:runError = $_
        }
        return $script:runRows
    }
}

AfterAll {
    foreach ($name in $script:createdStubs) {
        Remove-Item -Path ('Function:\global:' + $name) -ErrorAction SilentlyContinue
    }
}

Describe 'Script metadata and safety' {
    BeforeAll {
        $script:text = Get-Content -LiteralPath $script:scriptPath -Raw
        $script:ast = [System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$null, [ref]$null)
    }

    It 'parses with no errors' {
        $tokens = $null
        $errors = $null
        [void][System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$tokens, [ref]$errors)
        @($errors).Count | Should -Be 0
    }

    It 'documents every parameter in Get-Help and links the wiki' {
        $help = Get-Help $script:scriptPath -Full
        $help.Synopsis | Should -Match 'customer tenants'
        $names = @($help.parameters.parameter | ForEach-Object { $_.name })
        $command = Get-Command $script:scriptPath
        $common = [System.Management.Automation.PSCmdlet]::CommonParameters + [System.Management.Automation.PSCmdlet]::OptionalCommonParameters
        foreach ($parameter in $command.Parameters.Keys) {
            if ($common -contains $parameter) { continue }
            $names | Should -Contain $parameter
        }
        $help.relatedLinks.navigationLink.uri | Should -Contain $script:wikiUrl
        $script:text | Should -Match 'Version: 1.0.0'
        $script:text | Should -Match 'Other partner relationships'
        $script:text | Should -Match 'AuditLog.Read.All'
        $script:text | Should -Match 'Entra ID P1'
    }

    It 'is read-only and contains no tenant write cmdlets' {
        $commands = @($script:ast.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() })
        foreach ($bad in 'Clear-Host', 'Start-Transcript', 'Set-MgPolicyCrossTenantAccessPolicyPartner', 'New-MgPolicyCrossTenantAccessPolicyPartner') {
            $commands | Should -Not -Contain $bad
        }
        $script:text | Should -Not -Match 'Invoke-MgGraphRequest[^\r\n]*-Method\s+(POST|PATCH|PUT|DELETE)'
        $methods = @($script:ast.FindAll({
                    $args[0] -is [System.Management.Automation.Language.CommandAst] -and
                    $args[0].GetCommandName() -eq 'Invoke-MgGraphRequest'
                }, $true))
        foreach ($call in $methods) {
            $call.Extent.Text | Should -Match '-Method GET'
        }
    }

    It 'produces no PSScriptAnalyzer findings' {
        $findings = @(Invoke-ScriptAnalyzer -Path $script:scriptPath)
        ($findings | ForEach-Object { "$($_.RuleName) line $($_.Line)" }) -join '; ' | Should -BeNullOrEmpty
    }
}

Describe 'Customer list, partner policy and output' {
    BeforeEach {
        Initialize-FakePartner
        Register-CommonMock
    }

    It 'pages delegatedAdminCustomers and writes one row per partner with outliers first' {
        (Get-TestState).CustomerPageSize = 1
        $rows = Invoke-MspScript
        $script:runError | Should -BeNullOrEmpty
        $rows.Count | Should -Be 3
        $rows[0].Flag | Should -Be 'OUTLIER'
        $rows[0].CustomerName | Should -Be 'Contoso'
        $rows[0].PartnerTenantId | Should -Be $script:otherPartner
        $rows[0].IsServiceProvider | Should -Be $true
        $rows[0].IsMyPartnerTenant | Should -Be $false
        @($rows | Where-Object { $_.PartnerTenantId -eq $script:partnerTenantId -and $_.Flag -eq '' }).Count | Should -Be 2
        $customerCalls = @((Get-TestState).Calls | Where-Object { $_.Uri -match 'delegatedAdminCustomers' })
        $customerCalls.Count | Should -Be 2
        @((Get-TestState).Calls | Where-Object { $_.Method -ne 'GET' }).Count | Should -Be 0
        (Get-TestState).Connects | Should -Contain $script:partnerTenantId
        (Get-TestState).Connects | Should -Contain $script:customerA
        (Get-TestState).Connects | Should -Contain $script:customerB
    }

    It 'keeps the existing OUTLIER rules for unreadable partner values' {
        (Get-TestState).Partners[$script:customerB] = @(
            @{ tenantId = 'not-a-guid'; isServiceProvider = $true }
            @{ tenantId = $script:partnerTenantId; isServiceProvider = 'yes' }
        )
        $rows = Invoke-MspScript -Parameters @{ TenantIds = @($script:customerB); SkipNameLookup = $true }
        @($rows | Where-Object Flag -eq 'OUTLIER').Count | Should -Be 2
        ($rows | Where-Object { $_.PartnerTenantId -eq 'not-a-guid' }).IsMyPartnerTenant | Should -Be 'Unknown'
        ($rows | Where-Object { $_.PartnerTenantId -eq $script:partnerTenantId }).IsServiceProvider | Should -Be 'Unknown'
    }

    It 'restricts scope with -TenantIds and records a requested tenant that is not a customer' {
        $csv = Join-Path $TestDrive 'partners.csv'
        $rows = Invoke-MspScript -Parameters @{
            TenantIds = @($script:customerA, $script:customerC)
            CsvPath   = $csv
        }
        $rows.Count | Should -Be 2
        @($rows | Select-Object -ExpandProperty CustomerTenantId -Unique) | Should -Be @($script:customerA)
        $failed = @(Import-Csv -LiteralPath (Join-Path $TestDrive 'partners-failed.csv'))
        $failed.Count | Should -Be 1
        $failed[0].CustomerTenantId | Should -Be $script:customerC
        $failed[0].Reason | Should -Match 'not in delegated admin customer list'
        $report = @(Import-Csv -LiteralPath $csv)
        @($report[0].PSObject.Properties.Name) | Should -Be @(
            'CustomerName', 'CustomerTenantId', 'PartnerName', 'PartnerTenantId', 'IsServiceProvider', 'IsMyPartnerTenant', 'Flag'
        )
        $report[0].Flag | Should -Be 'OUTLIER'
    }

    It 'limits the list to customers with an active GDAP relationship' {
        $rows = Invoke-MspScript -Parameters @{ ActiveGdapOnly = $true }
        @($rows | Select-Object -ExpandProperty CustomerTenantId -Unique) | Should -Be @($script:customerA)
        (Get-TestState).Connects | Should -Not -Contain $script:customerB
    }

    It 'reads TenantCsvPath and resolves partner names unless SkipNameLookup is set' {
        $tenantCsv = Join-Path $TestDrive 'tenants.csv'
        @"
TenantId,CustomerName
$($script:customerB),Fabrikam
"@ | Set-Content -LiteralPath $tenantCsv
        $rows = Invoke-MspScript -Parameters @{ TenantCsvPath = $tenantCsv; SkipNameLookup = $false }
        $rows.Count | Should -Be 1
        $rows[0].CustomerTenantId | Should -Be $script:customerB
        $rows[0].PartnerName | Should -Be 'CIAOPS Partner'
        @((Get-TestState).Calls | Where-Object { $_.Uri -match 'findTenantInformationByTenantId' }).Count | Should -Be 1
    }
}

Describe 'Throttling, failed tenants and optional evidence' {
    BeforeEach {
        Initialize-FakePartner
        Register-CommonMock
    }

    It 'retries HTTP 429 using Retry-After and then succeeds' {
        (Get-TestState).ThrottleRemaining[$script:customerA] = 1
        $rows = Invoke-MspScript -Parameters @{ TenantIds = @($script:customerA); MaxRetries = 3 }
        $script:runError | Should -BeNullOrEmpty
        $rows.Count | Should -Be 2
        (Get-TestState).Sleeps.Count | Should -BeGreaterThan 0
        @((Get-TestState).Calls | Where-Object { $_.Uri -match 'crossTenantAccessPolicy/partners' -and $_.TenantId -eq $script:customerA }).Count | Should -Be 2
    }

    It 'records a failed tenant instead of dropping it when Graph returns 403' {
        $csv = Join-Path $TestDrive 'sweep.csv'
        (Get-TestState).CustomerErrors[$script:customerB] = Get-GraphErrorFixture -Status 403 -Message 'Insufficient privileges to complete the operation.'
        $rows = Invoke-MspScript -Parameters @{ CsvPath = $csv }
        @($rows | Select-Object -ExpandProperty CustomerTenantId -Unique) | Should -Be @($script:customerA)
        $failed = @(Import-Csv -LiteralPath (Join-Path $TestDrive 'sweep-failed.csv'))
        $failed.Count | Should -Be 1
        $failed[0].CustomerTenantId | Should -Be $script:customerB
        $failed[0].Reason | Should -Match 'consent missing'
        $failed[0].Stage | Should -Be 'PartnerPolicy'
    }

    It 'records throttling that outlasts MaxRetries as a failed tenant' {
        $csv = Join-Path $TestDrive 'throttle.csv'
        (Get-TestState).ThrottleRemaining[$script:customerA] = 5
        $null = Invoke-MspScript -Parameters @{ TenantIds = @($script:customerA); MaxRetries = 1; CsvPath = $csv }
        $failed = @(Import-Csv -LiteralPath (Join-Path $TestDrive 'throttle-failed.csv'))
        $failed.Count | Should -Be 1
        $failed[0].Reason | Should -Be 'throttled'
    }

    It 'adds audit and sign-in evidence columns when requested' {
        $rows = Invoke-MspScript -Parameters @{
            TenantIds       = @($script:customerA)
            IncludeAuditLog = $true
            IncludeSignIns  = $true
            Days            = 30
        }
        $outlier = @($rows | Where-Object Flag -eq 'OUTLIER')[0]
        $outlier.AddPartnerAuditCount | Should -Be 1
        $outlier.AddPartnerAuditStatus | Should -Be 'ok'
        $outlier.ServiceProviderSignInCount | Should -Be 1
        $outlier.ServiceProviderHomeTenantIds | Should -Be $script:otherPartner
        $outlier.ServiceProviderSignInStatus | Should -Be 'ok'
    }

    It 'keeps partner rows when sign-in logs are unavailable for licensing reasons' {
        (Get-TestState).SignInErrors[$script:customerA] = Get-GraphErrorFixture -Status 403 -Message 'Tenant is not a B2C tenant and doesn''t have premium license'
        $rows = Invoke-MspScript -Parameters @{ TenantIds = @($script:customerA); IncludeSignIns = $true }
        $rows.Count | Should -Be 2
        $rows[0].ServiceProviderSignInStatus | Should -Match 'P1'
    }
}
