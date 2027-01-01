#requires -Version 5.1
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline Pester 5 tests for graph-connect.ps1 (v2.0.1).
.DESCRIPTION
    Microsoft Graph calls are mocked. The tests need no tenant, network or
    signed-in session. Stand-in commands are defined when the
    Microsoft.Graph.Authentication module is not loaded.
.EXAMPLE
    Invoke-Pester -Path ./tests/graph-connect.Tests.ps1
#>

BeforeAll {
    [System.AppDomain]::CurrentDomain.SetData('GraphConnectTests', @{})
    function Get-TestState { return [System.AppDomain]::CurrentDomain.GetData('GraphConnectTests') }

    $repoScript = Join-Path -Path (Split-Path -Parent $PSScriptRoot) -ChildPath 'graph-connect.ps1'
    $localScript = Join-Path -Path $PSScriptRoot -ChildPath 'graph-connect.ps1'
    $script:scriptPath = if (Test-Path -LiteralPath $repoScript) { $repoScript } else { $localScript }
    $script:stubNames = @('Get-MgContext', 'Connect-MgGraph', 'Invoke-MgGraphRequest')
    $script:createdStubs = New-Object 'System.Collections.Generic.List[string]'

    Import-Module Microsoft.Graph.Authentication -ErrorAction SilentlyContinue

    $stubs = @{
        'Get-MgContext'         = { [CmdletBinding()] param() }
        'Connect-MgGraph'       = {
            [CmdletBinding()]
            param(
                [string[]]$Scopes,
                [string]$TenantId,
                [string]$ClientId,
                [string]$CertificateThumbprint,
                [object]$Certificate,
                [object]$ClientSecretCredential,
                [switch]$UseDeviceCode,
                [switch]$NoWelcome
            )
            $null = $Scopes, $TenantId, $ClientId, $CertificateThumbprint, $Certificate, $ClientSecretCredential, $UseDeviceCode, $NoWelcome
        }
        'Invoke-MgGraphRequest' = {
            [CmdletBinding()]
            param([string]$Method, [string]$Uri, [string]$OutputType)
            $null = $Method, $Uri, $OutputType
        }
    }
    foreach ($name in $script:stubNames) {
        if (-not (Get-Command -Name $name -ErrorAction SilentlyContinue)) {
            Set-Item -Path ('Function:\global:' + $name) -Value $stubs[$name]
            $script:createdStubs.Add($name)
        }
    }

    function Initialize-GraphConnectTestState {
        $state = Get-TestState
        $state.Clear()
        $state.Connects = New-Object 'System.Collections.Generic.List[object]'
        $state.Requests = New-Object 'System.Collections.Generic.List[object]'
        $state.Context = $null
        $state.Pages = @{}
    }

    function Register-GraphConnectMocks {
        Mock Get-MgContext { (Get-TestState).Context }
        Mock Connect-MgGraph {
            $state = Get-TestState
            $state.Connects.Add([pscustomobject]@{
                    Scopes                   = $Scopes
                    TenantId                 = $TenantId
                    ClientId                 = $ClientId
                    CertificateThumbprint    = $CertificateThumbprint
                    Certificate              = $Certificate
                    ClientSecretCredential   = $ClientSecretCredential
                    UseDeviceCode            = [bool]$UseDeviceCode
                })
            $authType = if ($CertificateThumbprint -or $Certificate -or $ClientSecretCredential) { 'AppOnly' } else { 'Delegated' }
            $state.Context = [pscustomobject]@{
                Account  = 'analyst@contoso.com'
                TenantId = 'contoso.onmicrosoft.com'
                AuthType = $authType
                Scopes   = @($Scopes)
            }
        }
        Mock Invoke-MgGraphRequest {
            $state = Get-TestState
            $state.Requests.Add([pscustomobject]@{ Method = $Method; Uri = $Uri })
            if ($state.Pages.ContainsKey($Uri)) {
                return $state.Pages[$Uri]
            }
            return [pscustomobject]@{ value = @() }
        }
    }

    function Invoke-GraphConnectScript {
        param([hashtable]$Parameters = @{})
        $script:runError = $null
        $output = @()
        try {
            $output = @(& $script:scriptPath @Parameters)
        }
        catch {
            $script:runError = $_
        }
        $script:runOutput = @($output | Where-Object { $_ -is [pscustomobject] -and $_.PSObject.Properties['Title'] })
        return $script:runOutput
    }
}

AfterAll {
    foreach ($fn in $script:createdStubs) {
        Remove-Item -Path ('Function:\' + $fn) -ErrorAction SilentlyContinue
        Remove-Item -Path ('Function:\global:' + $fn) -ErrorAction SilentlyContinue
    }
    [System.AppDomain]::CurrentDomain.SetData('GraphConnectTests', $null)
}

Describe 'graph-connect.ps1 file contents' {
    BeforeAll {
        $script:fileText = Get-Content -LiteralPath $script:scriptPath -Raw
        $script:tokens = $null
        $script:parseErrors = $null
        $null = [System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$script:tokens, [ref]$script:parseErrors)
    }

    It 'parses with no errors' {
        $script:parseErrors.Count | Should -Be 0
    }

    It 'contains no GUID literals' {
        $script:fileText | Should -Not -Match '[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}'
    }

    It 'contains no hard-coded client secret assignment' {
        $script:fileText | Should -Not -Match '(?im)^\s*\$clientSecret\s*='
        $script:fileText | Should -Not -Match '(?i)\$clientSecret\s*=\s*[''"]'
        $script:fileText | Should -Not -Match 'Invoke-WebRequest'
    }

    It 'documents version 2.0.1 and SecurityAlert.Read.All' {
        $script:fileText | Should -Match '2\.0\.1'
        $script:fileText | Should -Match 'SecurityAlert\.Read\.All'
        $script:fileText | Should -Match '/v1\.0/security/alerts_v2'
        $script:fileText | Should -Not -Match '/v1\.0/security/alerts(?!_v2)'
        $script:fileText | Should -Match 'https://github.com/directorcia/Office365/wiki/Graph-Connect'
    }

    It 'exposes the expected parameters through Get-Help' {
        $help = Get-Help -Name $script:scriptPath -Full
        $parameterNames = @($help.parameters.parameter | ForEach-Object { $_.name })
        foreach ($name in @(
                'TenantId', 'ClientId', 'CertificateThumbprint', 'CertificatePath',
                'CertificatePassword', 'CertificatePasswordEnvironmentVariable',
                'ClientSecret', 'ClientSecretEnvironmentVariable', 'Scopes'
            )) {
            $parameterNames | Should -Contain $name
        }
        $help.Synopsis | Should -Match 'Microsoft Graph'
        ($help.Description | Out-String) | Should -Match 'never stored'
        ($help.Description | Out-String) | Should -Match 'https://github.com/directorcia/Office365/wiki/Graph-Connect'
        $relatedLinks = @($help.relatedLinks.navigationLink | ForEach-Object { $_.uri })
        $relatedLinks | Should -Contain 'https://github.com/directorcia/Office365/blob/master/graph-connect.ps1'
        $relatedLinks | Should -Contain 'https://github.com/directorcia/Office365/wiki/Graph-Connect'
    }
}

Describe 'graph-connect.ps1 parameter validation' {
    BeforeEach {
        Initialize-GraphConnectTestState
        Register-GraphConnectMocks
    }

    It 'rejects certificate sign-in without TenantId and ClientId' {
        { & $script:scriptPath -CertificateThumbprint 'ABC123' } | Should -Throw -ExpectedMessage '*require both -TenantId and -ClientId*'
    }

    It 'rejects a missing PFX file' {
        {
            & $script:scriptPath -TenantId 'contoso.onmicrosoft.com' -ClientId 'app-id' -CertificatePath (Join-Path $TestDrive 'missing.pfx')
        } | Should -Throw -ExpectedMessage '*was not found*'
    }

    It 'rejects a missing client-secret environment variable' {
        $missingName = 'GRAPH_CONNECT_TEST_SECRET_MISSING'
        Remove-Item -Path ("Env:$missingName") -ErrorAction SilentlyContinue
        {
            & $script:scriptPath -TenantId 'contoso.onmicrosoft.com' -ClientId 'app-id' -ClientSecretEnvironmentVariable $missingName
        } | Should -Throw -ExpectedMessage "*$missingName*"
    }

    It 'rejects headless interactive sign-in without a device code or app credentials' {
        { & $script:scriptPath -noprompt } | Should -Throw -ExpectedMessage '*Headless mode requires*'
    }

    It 'rejects SkipConnect when no Graph session exists' {
        { & $script:scriptPath -SkipConnect } | Should -Throw -ExpectedMessage '*existing Microsoft Graph session*'
    }
}

Describe 'graph-connect.ps1 Graph calls' {
    BeforeEach {
        Initialize-GraphConnectTestState
        Register-GraphConnectMocks
        $state = Get-TestState
        $firstUri = 'https://graph.microsoft.com/v1.0/security/alerts_v2'
        $nextUri = 'https://graph.microsoft.com/v1.0/security/alerts_v2?$skiptoken=page2'
        $state.Pages[$firstUri] = [pscustomobject]@{
            value              = @(
                [pscustomobject]@{
                    id                 = 'alert-1'
                    title              = 'Suspicious sign-in'
                    severity           = 'high'
                    status             = 'new'
                    serviceSource      = 'microsoftDefenderForEndpoint'
                    createdDateTime    = '2026-12-01T00:00:00Z'
                    lastUpdateDateTime = '2026-12-01T01:00:00Z'
                    classification     = 'unknown'
                    determination      = 'unknown'
                    assignedTo         = $null
                    incidentId         = '42'
                    alertWebUrl        = 'https://security.microsoft.com/alerts/alert-1'
                    description        = 'First page alert'
                }
            )
            '@odata.nextLink'  = $nextUri
        }
        $state.Pages[$nextUri] = [pscustomobject]@{
            value = @(
                [pscustomobject]@{
                    id                 = 'alert-2'
                    title              = 'Malware detected'
                    severity           = 'medium'
                    status             = 'inProgress'
                    serviceSource      = 'microsoftDefenderForOffice365'
                    createdDateTime    = '2026-12-02T00:00:00Z'
                    lastUpdateDateTime = '2026-12-02T02:00:00Z'
                    classification     = 'truePositive'
                    determination      = 'malware'
                    assignedTo         = 'analyst@contoso.com'
                    incidentId         = '43'
                    alertWebUrl        = 'https://security.microsoft.com/alerts/alert-2'
                    description        = 'Second page alert'
                }
            )
        }
    }

    It 'uses interactive Connect-MgGraph scopes when no app details are supplied' {
        $records = @(Invoke-GraphConnectScript)
        $script:runError | Should -BeNullOrEmpty
        $state = Get-TestState
        $state.Connects.Count | Should -Be 1
        @($state.Connects[0].Scopes) | Should -Contain 'SecurityAlert.Read.All'
        $records.Count | Should -Be 2
        $records[0].Title | Should -Be 'Suspicious sign-in'
        $records[0].Severity | Should -Be 'high'
        $records[0].Status | Should -Be 'new'
        $records[0].ServiceSource | Should -Be 'microsoftDefenderForEndpoint'
        $records[1].Title | Should -Be 'Malware detected'
    }

    It 'calls the alerts_v2 endpoint and follows paging' {
        $null = Invoke-GraphConnectScript
        $script:runError | Should -BeNullOrEmpty
        $uris = @((Get-TestState).Requests | ForEach-Object { $_.Uri })
        $uris | Should -Contain 'https://graph.microsoft.com/v1.0/security/alerts_v2'
        $uris | Should -Contain 'https://graph.microsoft.com/v1.0/security/alerts_v2?$skiptoken=page2'
        foreach ($request in (Get-TestState).Requests) {
            $request.Method | Should -Be 'GET'
            $request.Uri | Should -Match '/security/alerts_v2'
            $request.Uri | Should -Not -Match '/security/alerts\?'
            $request.Uri | Should -Not -Match '/security/alerts$'
        }
    }

    It 'connects with a certificate thumbprint when app details are supplied' {
        $records = @(Invoke-GraphConnectScript -Parameters @{
                TenantId               = 'contoso.onmicrosoft.com'
                ClientId               = 'app-id'
                CertificateThumbprint  = 'AABBCCDDEEFF00112233445566778899AABBCCDD'
            })
        $script:runError | Should -BeNullOrEmpty
        $connect = (Get-TestState).Connects[0]
        $connect.CertificateThumbprint | Should -Be 'AABBCCDDEEFF00112233445566778899AABBCCDD'
        $connect.TenantId | Should -Be 'contoso.onmicrosoft.com'
        $connect.ClientId | Should -Be 'app-id'
        $records.Count | Should -Be 2
    }

    It 'reads a client secret from the named environment variable' {
        $envName = 'GRAPH_CONNECT_TEST_SECRET'
        $previous = [Environment]::GetEnvironmentVariable($envName, 'Process')
        try {
            [Environment]::SetEnvironmentVariable($envName, 'unit-test-secret-value', 'Process')
            $null = Invoke-GraphConnectScript -Parameters @{
                TenantId                         = 'contoso.onmicrosoft.com'
                ClientId                         = 'app-id'
                ClientSecretEnvironmentVariable  = $envName
            }
            $script:runError | Should -BeNullOrEmpty
            $credential = (Get-TestState).Connects[0].ClientSecretCredential
            $credential | Should -Not -BeNullOrEmpty
            $credential.UserName | Should -Be 'app-id'
        }
        finally {
            [Environment]::SetEnvironmentVariable($envName, $previous, 'Process')
        }
    }

    It 'accepts -noupdate so c.ps1-style invocation still works' {
        $records = @(Invoke-GraphConnectScript -Parameters @{ noupdate = $true })
        $script:runError | Should -BeNullOrEmpty
        $records.Count | Should -Be 2
        (Get-TestState).Connects.Count | Should -Be 1
    }
}
