#requires -Version 5.1
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline Pester 5 tests for graph-adappperm-del.ps1 (v2.0).
.DESCRIPTION
    Microsoft Graph calls are mocked with an in-memory tenant, so the tests need no tenant,
    network or signed-in session. Stand-in commands are defined when the
    Microsoft.Graph.Authentication module is not loaded.
.EXAMPLE
    Invoke-Pester -Path ./tests/graph-adappperm-del.Tests.ps1
#>

BeforeAll {
    [System.AppDomain]::CurrentDomain.SetData('AdAppPermDelTests', @{})
    function Get-TestState { return [System.AppDomain]::CurrentDomain.GetData('AdAppPermDelTests') }

    $script:scriptPath = Join-Path -Path (Split-Path -Parent $PSScriptRoot) -ChildPath 'graph-adappperm-del.ps1'
    $script:wikiUrl = 'https://github.com/directorcia/Office365/wiki/Delete-Enterprise-Application-Delegated-Permissions'
    $script:stubNames = @('Get-MgContext', 'Connect-MgGraph', 'Disconnect-MgGraph', 'Invoke-MgGraphRequest')
    $script:createdStubs = New-Object 'System.Collections.Generic.List[string]'

    Import-Module Microsoft.Graph.Authentication -ErrorAction SilentlyContinue

    $stubs = @{
        'Get-MgContext'         = { [CmdletBinding()] param() }
        'Connect-MgGraph'       = { [CmdletBinding()] param([string[]]$Scopes, [switch]$NoWelcome) $null = $Scopes, $NoWelcome }
        'Disconnect-MgGraph'    = { [CmdletBinding()] param() }
        'Invoke-MgGraphRequest' = { [CmdletBinding()] param([string]$Method, [string]$Uri, [object]$Body, [string]$ContentType, [string]$OutputType) $null = $Method, $Uri, $Body, $ContentType, $OutputType }
    }
    foreach ($name in $script:stubNames) {
        if (-not (Get-Command -Name $name -ErrorAction SilentlyContinue)) {
            Set-Item -Path ('Function:\global:' + $name) -Value $stubs[$name]
            $script:createdStubs.Add($name)
        }
    }
    if (-not (Get-Command -Name 'Out-GridView' -ErrorAction SilentlyContinue)) {
        Set-Item -Path 'Function:\global:Out-GridView' -Value { [CmdletBinding()] param([Parameter(ValueFromPipeline)]$InputObject, [switch]$PassThru, [string]$Title) begin { $null = $PassThru, $Title; $items = @() } process { $items += @($InputObject) } end { $items } }
        $script:createdStubs.Add('Out-GridView')
    }

    function Get-GraphErrorFixture {
        param([int]$Status, [string]$Message)
        $exception = New-Object System.Net.Http.HttpRequestException($Message)
        $exception | Add-Member -NotePropertyName StatusCode -NotePropertyValue ([System.Net.HttpStatusCode]$Status) -Force
        return $exception
    }

    function Get-GrantFixture {
        param([string]$Id, [string]$ClientId, [string]$ConsentType, [AllowNull()][string]$PrincipalId, [string]$ResourceId = 'sp-graph', [string]$Scope)
        return [pscustomobject]@{ id = $Id; clientId = $ClientId; consentType = $ConsentType; principalId = $PrincipalId; resourceId = $ResourceId; scope = $Scope }
    }

    function Initialize-FakeTenant {
        # Two client apps. Contoso App: one admin grant (User.Read Mail.Read) and two user grants.
        # Fabrikam: one admin grant for a different resource.
        $state = Get-TestState
        $state.Clear()
        $state.GraphContext = [pscustomobject]@{ Account = 'admin@contoso.com'; TenantId = 'tenant'; Scopes = @('DelegatedPermissionGrant.ReadWrite.All'); AuthType = 'Delegated' }
        $state.ServicePrincipals = @(
            [pscustomobject]@{ id = 'sp-contoso'; appId = 'app-contoso'; displayName = 'Contoso App' },
            [pscustomobject]@{ id = 'sp-fabrikam'; appId = 'app-fabrikam'; displayName = 'Fabrikam App' },
            [pscustomobject]@{ id = 'sp-graph'; appId = 'app-graph'; displayName = 'Microsoft Graph' },
            [pscustomobject]@{ id = 'sp-spo'; appId = 'app-spo'; displayName = 'Office 365 SharePoint Online' }
        )
        $state.Users = @(
            [pscustomobject]@{ id = 'u-alice'; userPrincipalName = 'alice@contoso.com' },
            [pscustomobject]@{ id = 'u-bob'; userPrincipalName = 'bob@contoso.com' }
        )
        $state.Grants = New-Object 'System.Collections.Generic.List[object]'
        foreach ($g in @(
                (Get-GrantFixture -Id 'grant-admin' -ClientId 'sp-contoso' -ConsentType 'AllPrincipals' -PrincipalId $null -Scope 'User.Read Mail.Read'),
                (Get-GrantFixture -Id 'grant-alice' -ClientId 'sp-contoso' -ConsentType 'Principal' -PrincipalId 'u-alice' -Scope 'User.Read'),
                (Get-GrantFixture -Id 'grant-bob' -ClientId 'sp-contoso' -ConsentType 'Principal' -PrincipalId 'u-bob' -Scope 'openid profile'),
                (Get-GrantFixture -Id 'grant-fab' -ClientId 'sp-fabrikam' -ConsentType 'AllPrincipals' -PrincipalId $null -ResourceId 'sp-spo' -Scope 'AllSites.FullControl')
            )) { $state.Grants.Add($g) }
        $state.Calls = New-Object 'System.Collections.Generic.List[object]'
        $state.PageSize = 0
        $state.ListError = $null
        $state.WriteError = $null
        $state.IgnoreWrites = $false
        $state.UserReadDenied = $false
        $state.Connects = 0
        $state.Disconnects = 0
    }

    function Get-PagedFixture {
        param([object[]]$Items, [string]$Uri)
        $state = Get-TestState
        $size = [int]$state.PageSize
        if ($size -le 0) { return [pscustomobject]@{ value = @($Items) } }
        $skip = 0
        if ($Uri -match 'skiptoken=(\d+)') { $skip = [int]$Matches[1] }
        $page = @($Items | Select-Object -Skip $skip -First $size)
        $result = [ordered]@{ value = $page }
        if ($skip + $size -lt @($Items).Count) {
            $base = $Uri -replace '&?\$skiptoken=\d+', ''
            $sep = if ($base -match '\?') { '&' } else { '?' }
            $result['@odata.nextLink'] = $base + $sep + '$skiptoken=' + ($skip + $size)
        }
        return [pscustomobject]$result
    }

    function Invoke-FakeGraph {
        param([string]$Method, [string]$Uri, [object]$Body)
        $state = Get-TestState
        $state.Calls.Add([pscustomobject]@{ Method = $Method; Uri = $Uri; Body = $Body })
        $path = $Uri -replace '^https://graph\.microsoft\.com/v1\.0', ''

        if ($Method -eq 'GET') {
            if ($path -match '^/servicePrincipals\?') {
                if ($null -ne $state.ListError) { throw $state.ListError }
                return Get-PagedFixture -Items @($state.ServicePrincipals) -Uri $Uri
            }
            if ($path -match '^/servicePrincipals/([^/?]+)/oauth2PermissionGrants') {
                if ($null -ne $state.ListError) { throw $state.ListError }
                $cid = [uri]::UnescapeDataString($Matches[1])
                return Get-PagedFixture -Items @($state.Grants | Where-Object { $_.clientId -eq $cid }) -Uri $Uri
            }
            if ($path -match '^/servicePrincipals/([^/?]+)') {
                $sid = [uri]::UnescapeDataString($Matches[1])
                $sp = @($state.ServicePrincipals | Where-Object { $_.id -eq $sid })
                if ($sp.Count -eq 0) { throw (Get-GraphErrorFixture -Status 404 -Message "Resource '$sid' does not exist.") }
                return $sp[0]
            }
            if ($path -match '^/oauth2PermissionGrants\?') {
                if ($null -ne $state.ListError) { throw $state.ListError }
                return Get-PagedFixture -Items @($state.Grants.ToArray()) -Uri $Uri
            }
            if ($path -match '^/oauth2PermissionGrants/([^/?]+)') {
                $gid = [uri]::UnescapeDataString($Matches[1])
                $g = @($state.Grants | Where-Object { $_.id -eq $gid })
                if ($g.Count -eq 0) { throw (Get-GraphErrorFixture -Status 404 -Message "Resource '$gid' does not exist.") }
                return $g[0]
            }
            if ($path -match '^/users/([^/?]+)') {
                if ($state.UserReadDenied) { throw (Get-GraphErrorFixture -Status 403 -Message 'Insufficient privileges to complete the operation.') }
                $key = [uri]::UnescapeDataString($Matches[1])
                $u = @($state.Users | Where-Object { $_.id -eq $key -or $_.userPrincipalName -eq $key })
                if ($u.Count -eq 0) { throw (Get-GraphErrorFixture -Status 404 -Message "Resource '$key' does not exist.") }
                return $u[0]
            }
            throw "Unexpected GET in test: $Uri"
        }

        if ($Method -eq 'DELETE' -or $Method -eq 'PATCH') {
            if ($null -ne $state.WriteError) { throw $state.WriteError }
            if ($path -notmatch '^/oauth2PermissionGrants/([^/?]+)') { throw "Unexpected write URI in test: $Uri" }
            $gid = [uri]::UnescapeDataString($Matches[1])
            $g = @($state.Grants | Where-Object { $_.id -eq $gid })
            if ($g.Count -eq 0) { throw (Get-GraphErrorFixture -Status 404 -Message "Resource '$gid' does not exist.") }
            if ($state.IgnoreWrites) { return $null }
            if ($Method -eq 'DELETE') { $null = $state.Grants.Remove($g[0]) }
            else { $g[0].scope = [string](($Body | ConvertFrom-Json).scope) }
            return $null
        }
        throw "Unexpected method in test: $Method"
    }

    function Register-CommonMock {
        Mock Get-MgContext { (Get-TestState).GraphContext }
        Mock Connect-MgGraph {
            $state = Get-TestState
            $state.Connects++
            $state.GraphContext = [pscustomobject]@{ Account = 'admin@contoso.com'; TenantId = 'tenant'; Scopes = @($Scopes); AuthType = 'Delegated' }
        }
        Mock Disconnect-MgGraph { (Get-TestState).Disconnects++ }
        Mock Invoke-MgGraphRequest { Invoke-FakeGraph -Method $Method -Uri $Uri -Body $Body }
    }

    function Invoke-DelScript {
        param([hashtable]$Parameters = @{})
        $global:LASTEXITCODE = 0
        $script:runError = $null
        $all = @()
        try {
            $all = @(& $script:scriptPath @Parameters *>&1)
        }
        catch {
            $script:runError = $_
            $global:LASTEXITCODE = -1
        }
        $script:runRows = @($all | Where-Object { $_ -is [pscustomobject] -and $_.PSObject.Properties['Status'] -and $_.PSObject.Properties['GrantId'] })
        $script:runWarnings = @($all | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { [string]$_ })
        $script:runInfo = @($all | Where-Object { $_ -is [System.Management.Automation.InformationRecord] } | ForEach-Object { [string]$_ })
        $script:runErrors = @($all | Where-Object { $_ -is [System.Management.Automation.ErrorRecord] } | ForEach-Object { [string]$_ })
        return $global:LASTEXITCODE
    }

    function Get-GraphCall {
        param([string]$Method)
        return @((Get-TestState).Calls | Where-Object { $_.Method -eq $Method })
    }

    function Get-WriteCallCount {
        return @((Get-TestState).Calls | Where-Object { $_.Method -eq 'DELETE' -or $_.Method -eq 'PATCH' }).Count
    }
}

AfterAll {
    foreach ($fn in $script:createdStubs) {
        Remove-Item "Function:\$fn" -ErrorAction SilentlyContinue
    }
    [System.AppDomain]::CurrentDomain.SetData('AdAppPermDelTests', $null)
}

Describe 'graph-adappperm-del.ps1 file and help' {
    BeforeAll {
        $script:tokens = $null
        $script:parseErrors = $null
        $script:ast = [System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$script:tokens, [ref]$script:parseErrors)
        $script:text = [System.IO.File]::ReadAllText($script:scriptPath)
    }

    It 'parses without errors' {
        @($script:parseErrors).Count | Should -Be 0
    }

    It 'is saved as UTF-8 with BOM and LF-only line endings' {
        $bytes = [System.IO.File]::ReadAllBytes($script:scriptPath)
        $bytes[0] | Should -Be 0xEF
        $bytes[1] | Should -Be 0xBB
        $bytes[2] | Should -Be 0xBF
        $script:text | Should -Not -Match "`r"
    }

    It 'requires PowerShell 5.1 below the comment-based help block' {
        $requires = [regex]::Match($script:text, '(?m)^#Requires -Version 5\.1\s*$')
        $requires.Success | Should -BeTrue
        $helpEnd = $script:text.IndexOf('#>')
        $requires.Index | Should -BeGreaterThan $helpEnd
    }

    It 'has the wiki page as the first .LINK in comment-based help' {
        $links = @([regex]::Matches($script:text, '(?m)^\.LINK\s*\r?\n\s*(\S+)') | ForEach-Object { $_.Groups[1].Value })
        $links.Count | Should -BeGreaterThan 0
        $links[0] | Should -Be $script:wikiUrl
        (Get-Help $script:scriptPath -Full | Out-String) | Should -Match 'Delete-Enterprise-Application-Delegated-Permissions'
    }

    It 'documents every parameter and the status values in Get-Help' {
        $helpText = Get-Help $script:scriptPath -Full | Out-String -Width 250
        foreach ($p in 'DisplayName', 'AppId', 'ServicePrincipalId', 'GrantId', 'Scope', 'ConsentType', 'UserPrincipalName', 'PrincipalId', 'ResourceId', 'Remove', 'All', 'UseGridView', 'CsvPath', 'NoConnect', 'KeepConnected', 'WhatIf', 'Confirm') {
            $helpText | Should -Match ('-' + $p)
        }
        foreach ($s in 'Present', 'Selected', 'WouldRemove', 'WouldUpdate', 'Removed', 'Updated', 'Declined', 'AlreadyRemoved', 'VerificationFailed', 'Failed') {
            $helpText | Should -Match $s
        }
    }

    It 'supports ShouldProcess with ConfirmImpact High' {
        $cb = $script:ast.ParamBlock.Attributes | Where-Object { $_.TypeName.Name -eq 'CmdletBinding' }
        $sp = $cb.NamedArguments | Where-Object { $_.ArgumentName -eq 'SupportsShouldProcess' }
        $sp | Should -Not -BeNullOrEmpty
        $impact = $cb.NamedArguments | Where-Object { $_.ArgumentName -eq 'ConfirmImpact' }
        $impact.Argument.Value | Should -Be 'High'
    }

    It 'uses Set-StrictMode and does not use the retired AzureAD module, Clear-Host or Write-Host' {
        $script:text | Should -Match 'Set-StrictMode -Version Latest'
        $commands = @($script:ast.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() })
        $commands | Should -Not -Contain 'Clear-Host'
        $commands | Should -Not -Contain 'Write-Host'
        $commands | Should -Not -Contain 'Pause'
        @($commands | Where-Object { $_ -like '*-AzureAD*' }) | Should -BeNullOrEmpty
        $commands | Should -Contain 'Invoke-MgGraphRequest'
    }

    It 'does not declare the v1.0 -debug parameter that collided with the common -Debug parameter' {
        @($script:ast.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath }) | Should -Not -Contain 'debug'
    }
}

Describe 'Report mode (default, read-only)' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'reports every delegated permission grant without any DELETE or PATCH' {
        Invoke-DelScript | Should -Be 0
        $script:runError | Should -BeNullOrEmpty
        $script:runRows.Count | Should -Be 4
        @($script:runRows | Where-Object Status -ne 'Present').Count | Should -Be 0
        Get-WriteCallCount | Should -Be 0
    }

    It 'resolves client, resource and user names' {
        Invoke-DelScript | Should -Be 0
        $admin = $script:runRows | Where-Object GrantId -eq 'grant-admin'
        $admin.ClientDisplayName | Should -Be 'Contoso App'
        $admin.ClientAppId | Should -Be 'app-contoso'
        $admin.ResourceDisplayName | Should -Be 'Microsoft Graph'
        $admin.ConsentType | Should -Be 'AllPrincipals'
        ($script:runRows | Where-Object GrantId -eq 'grant-alice').PrincipalUserPrincipalName | Should -Be 'alice@contoso.com'
    }

    It 'follows @odata.nextLink on the grant list' {
        (Get-TestState).PageSize = 1
        Invoke-DelScript | Should -Be 0
        $script:runRows.Count | Should -Be 4
        @((Get-GraphCall -Method GET) | Where-Object { $_.Uri -match '/oauth2PermissionGrants\?' -and $_.Uri -match 'skiptoken' }).Count | Should -Be 3
    }

    It 'follows @odata.nextLink on the service principal list used by -DisplayName' {
        (Get-TestState).PageSize = 1
        Invoke-DelScript -Parameters @{ DisplayName = 'Fabrikam App' } | Should -Be 0
        $script:runRows.Count | Should -Be 1
        $script:runRows[0].GrantId | Should -Be 'grant-fab'
    }

    It 'follows @odata.nextLink on the grants of a service principal' {
        (Get-TestState).PageSize = 2
        Invoke-DelScript -Parameters @{ ServicePrincipalId = 'sp-contoso' } | Should -Be 0
        $script:runRows.Count | Should -Be 3
    }

    It 'filters by -DisplayName with wildcards, case-insensitively' {
        Invoke-DelScript -Parameters @{ DisplayName = 'contoso*' } | Should -Be 0
        $script:runRows.Count | Should -Be 3
        @($script:runRows | Where-Object ClientId -ne 'sp-contoso').Count | Should -Be 0
        Should -Invoke Invoke-MgGraphRequest -Times 1 -Exactly -ParameterFilter { $Uri -match '/servicePrincipals/sp-contoso/oauth2PermissionGrants' }
    }

    It 'filters by -AppId' {
        Invoke-DelScript -Parameters @{ AppId = 'app-fabrikam' } | Should -Be 0
        $script:runRows.Count | Should -Be 1
        $script:runRows[0].ClientDisplayName | Should -Be 'Fabrikam App'
    }

    It 'filters by -ServicePrincipalId' {
        Invoke-DelScript -Parameters @{ ServicePrincipalId = 'sp-fabrikam' } | Should -Be 0
        $script:runRows.Count | Should -Be 1
    }

    It 'filters by -GrantId' {
        Invoke-DelScript -Parameters @{ GrantId = 'grant-bob' } | Should -Be 0
        $script:runRows.Count | Should -Be 1
        $script:runRows[0].GrantId | Should -Be 'grant-bob'
    }

    It 'filters by -ConsentType Admin and User' {
        Invoke-DelScript -Parameters @{ ConsentType = 'Admin' } | Should -Be 0
        $script:runRows.Count | Should -Be 2
        @($script:runRows | Where-Object ConsentType -ne 'AllPrincipals').Count | Should -Be 0
        Invoke-DelScript -Parameters @{ ConsentType = 'User' } | Should -Be 0
        $script:runRows.Count | Should -Be 2
        @($script:runRows | Where-Object ConsentType -ne 'Principal').Count | Should -Be 0
    }

    It 'filters by -Scope and plans to keep the other scopes' {
        Invoke-DelScript -Parameters @{ Scope = 'mail.read' } | Should -Be 0
        $script:runRows.Count | Should -Be 1
        $script:runRows[0].GrantId | Should -Be 'grant-admin'
        $script:runRows[0].ScopesToRemove | Should -Be 'Mail.Read'
        $script:runRows[0].RemainingScope | Should -Be 'User.Read'
    }

    It 'filters user consent grants by -UserPrincipalName' {
        Invoke-DelScript -Parameters @{ UserPrincipalName = 'bob@contoso.com' } | Should -Be 0
        $script:runRows.Count | Should -Be 1
        $script:runRows[0].GrantId | Should -Be 'grant-bob'
    }

    It 'filters user consent grants by -PrincipalId' {
        Invoke-DelScript -Parameters @{ PrincipalId = 'u-alice' } | Should -Be 0
        $script:runRows.Count | Should -Be 1
        $script:runRows[0].GrantId | Should -Be 'grant-alice'
    }

    It 'filters by -ResourceId' {
        Invoke-DelScript -Parameters @{ ResourceId = 'sp-spo' } | Should -Be 0
        $script:runRows.Count | Should -Be 1
        $script:runRows[0].GrantId | Should -Be 'grant-fab'
    }

    It 'combines filters with AND' {
        Invoke-DelScript -Parameters @{ DisplayName = 'Contoso App'; ConsentType = 'User'; Scope = 'User.Read' } | Should -Be 0
        $script:runRows.Count | Should -Be 1
        $script:runRows[0].GrantId | Should -Be 'grant-alice'
    }

    It 'handles a tenant with no grants' {
        (Get-TestState).Grants.Clear()
        Invoke-DelScript | Should -Be 0
        $script:runError | Should -BeNullOrEmpty
        $script:runRows.Count | Should -Be 0
    }

    It 'handles an application with no grants' {
        $state = Get-TestState
        $state.ServicePrincipals += [pscustomobject]@{ id = 'sp-empty'; appId = 'app-empty'; displayName = 'Empty App' }
        Invoke-DelScript -Parameters @{ DisplayName = 'Empty App' } | Should -Be 0
        $script:runError | Should -BeNullOrEmpty
        $script:runRows.Count | Should -Be 0
    }

    It 'warns and exits 1 when -DisplayName matches no application' {
        Invoke-DelScript -Parameters @{ DisplayName = 'No Such App' } | Should -Be 1
        ($script:runWarnings -join ' ') | Should -Match 'No enterprise application matched -DisplayName'
        $script:runRows.Count | Should -Be 0
    }

    It 'warns and exits 1 when -ServicePrincipalId is not found' {
        Invoke-DelScript -Parameters @{ ServicePrincipalId = 'sp-missing' } | Should -Be 1
        ($script:runWarnings -join ' ') | Should -Match 'No enterprise application found'
    }

    It 'reports AlreadyRemoved for a -GrantId that does not exist' {
        Invoke-DelScript -Parameters @{ GrantId = 'grant-gone' } | Should -Be 0
        $script:runRows.Count | Should -Be 1
        $script:runRows[0].Status | Should -Be 'AlreadyRemoved'
        $script:runRows[0].GrantId | Should -Be 'grant-gone'
    }

    It 'still reports grants when user names cannot be resolved (HTTP 403 on users)' {
        (Get-TestState).UserReadDenied = $true
        Invoke-DelScript | Should -Be 0
        $script:runRows.Count | Should -Be 4
        ($script:runRows | Where-Object GrantId -eq 'grant-alice').PrincipalUserPrincipalName | Should -Be ''
        ($script:runRows | Where-Object GrantId -eq 'grant-alice').PrincipalId | Should -Be 'u-alice'
    }

    It 'writes a CSV report with -CsvPath' {
        $csv = Join-Path $TestDrive 'grants.csv'
        Invoke-DelScript -Parameters @{ CsvPath = $csv } | Should -Be 0
        $rows = @(Import-Csv -LiteralPath $csv)
        $rows.Count | Should -Be 4
        $rows[0].PSObject.Properties.Name | Should -Contain 'Status'
    }

    It 'writes a header-only CSV report when nothing matches' {
        (Get-TestState).Grants.Clear()
        $csv = Join-Path $TestDrive 'empty.csv'
        Invoke-DelScript -Parameters @{ CsvPath = $csv } | Should -Be 0
        (Get-Content -LiteralPath $csv).Count | Should -Be 1
    }

    It 'does not write the CSV report with -CsvPath -WhatIf' {
        $csv = Join-Path $TestDrive 'whatif.csv'
        Invoke-DelScript -Parameters @{ CsvPath = $csv; WhatIf = $true } | Should -Be 0
        Test-Path -LiteralPath $csv | Should -BeFalse
    }

    It 'fails clearly when the folder for -CsvPath does not exist' {
        Invoke-DelScript -Parameters @{ CsvPath = (Join-Path $TestDrive 'no-such-folder/grants.csv') } | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'does not exist'
    }
}

Describe 'Error handling' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'exits 1 with a clear message on HTTP 403 when listing grants' {
        (Get-TestState).ListError = Get-GraphErrorFixture -Status 403 -Message 'Insufficient privileges to complete the operation.'
        Invoke-DelScript | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'Could not read delegated permission grants'
        ($script:runErrors -join ' ') | Should -Match '403'
        Get-WriteCallCount | Should -Be 0
    }

    It 'exits 1 with a clear message on HTTP 403 when listing service principals' {
        (Get-TestState).ListError = Get-GraphErrorFixture -Status 403 -Message 'Insufficient privileges to complete the operation.'
        Invoke-DelScript -Parameters @{ DisplayName = 'Contoso App' } | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'Could not list service principals'
    }

    It 'exits 1 on a network error' {
        (Get-TestState).ListError = New-Object System.Net.Http.HttpRequestException('No such host is known.')
        Invoke-DelScript | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'No such host'
    }

    It 'reports Failed per grant and exits 1 when the DELETE fails with HTTP 403' {
        (Get-TestState).WriteError = Get-GraphErrorFixture -Status 403 -Message 'Insufficient privileges to complete the operation.'
        Invoke-DelScript -Parameters @{ GrantId = 'grant-bob'; Remove = $true; Confirm = $false } | Should -Be 1
        $script:runRows[0].Status | Should -Be 'Failed'
        $script:runRows[0].Detail | Should -Match '403'
    }

    It 'reports AlreadyRemoved when the grant disappears between read and DELETE (HTTP 404)' {
        Mock Invoke-MgGraphRequest {
            if ($Method -eq 'DELETE') { throw (Get-GraphErrorFixture -Status 404 -Message 'Resource does not exist.') }
            Invoke-FakeGraph -Method $Method -Uri $Uri -Body $Body
        }
        Invoke-DelScript -Parameters @{ GrantId = 'grant-bob'; Remove = $true; Confirm = $false } | Should -Be 0
        $script:runRows[0].Status | Should -Be 'AlreadyRemoved'
    }
}

Describe 'Remove mode and ShouldProcess' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'refuses -Remove without an explicit target and changes nothing' {
        Invoke-DelScript -Parameters @{ Remove = $true; Confirm = $false } | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match '-Remove needs an explicit target'
        (Get-TestState).Calls.Count | Should -Be 0
    }

    It 'refuses -Remove with only a consent type or scope filter' {
        Invoke-DelScript -Parameters @{ Remove = $true; Confirm = $false; ConsentType = 'User'; Scope = 'User.Read' } | Should -Be 1
        Get-WriteCallCount | Should -Be 0
    }

    It 'deletes the grants of one application with -Remove -Confirm:$false and verifies each delete' {
        Invoke-DelScript -Parameters @{ DisplayName = 'Contoso App'; Remove = $true; Confirm = $false } | Should -Be 0
        $script:runRows.Count | Should -Be 3
        @($script:runRows | Where-Object Status -ne 'Removed').Count | Should -Be 0
        (Get-GraphCall -Method DELETE).Count | Should -Be 3
        @((Get-TestState).Grants | ForEach-Object { $_.id }) | Should -Be @('grant-fab')
    }

    It 'is idempotent: a second -Remove of the same grant reports AlreadyRemoved and sends no DELETE' {
        Invoke-DelScript -Parameters @{ GrantId = 'grant-bob'; Remove = $true; Confirm = $false } | Should -Be 0
        $script:runRows[0].Status | Should -Be 'Removed'
        (Get-TestState).Calls.Clear()
        Invoke-DelScript -Parameters @{ GrantId = 'grant-bob'; Remove = $true; Confirm = $false } | Should -Be 0
        $script:runRows[0].Status | Should -Be 'AlreadyRemoved'
        Get-WriteCallCount | Should -Be 0
    }

    It 'removes only the named scopes with -Scope -Remove (PATCH) and keeps the rest' {
        Invoke-DelScript -Parameters @{ GrantId = 'grant-admin'; Scope = 'Mail.Read'; Remove = $true; Confirm = $false } | Should -Be 0
        $script:runRows[0].Status | Should -Be 'Updated'
        $script:runRows[0].Action | Should -Be 'RemoveScope'
        (Get-GraphCall -Method DELETE).Count | Should -Be 0
        $patch = Get-GraphCall -Method PATCH
        $patch.Count | Should -Be 1
        ($patch[0].Body | ConvertFrom-Json).scope | Should -Be 'User.Read'
    }

    It 'deletes the grant when -Scope -Remove leaves no scopes' {
        Invoke-DelScript -Parameters @{ GrantId = 'grant-alice'; Scope = 'User.Read'; Remove = $true; Confirm = $false } | Should -Be 0
        $script:runRows[0].Status | Should -Be 'Removed'
        (Get-GraphCall -Method PATCH).Count | Should -Be 0
    }

    It 'sends no DELETE or PATCH with -Remove -WhatIf and reports WouldRemove and WouldUpdate' {
        Invoke-DelScript -Parameters @{ DisplayName = 'Contoso App'; Remove = $true; WhatIf = $true } | Should -Be 0
        @($script:runRows | Where-Object Status -ne 'WouldRemove').Count | Should -Be 0
        Invoke-DelScript -Parameters @{ GrantId = 'grant-admin'; Scope = 'Mail.Read'; Remove = $true; WhatIf = $true } | Should -Be 0
        $script:runRows[0].Status | Should -Be 'WouldUpdate'
        Get-WriteCallCount | Should -Be 0
        (Get-TestState).Grants.Count | Should -Be 4
    }

    It 'sends no DELETE without -Remove even with -Confirm:$false' {
        Invoke-DelScript -Parameters @{ DisplayName = 'Contoso App'; Confirm = $false } | Should -Be 0
        Get-WriteCallCount | Should -Be 0
    }

    It 'reports Declined and sends no DELETE when confirmation is declined or not possible' {
        # With ConfirmImpact High, -Confirm asks the host; a host that cannot prompt does not approve the change.
        Invoke-DelScript -Parameters @{ DisplayName = 'Contoso App'; Remove = $true; Confirm = $true } | Should -BeIn @(0, 1)
        Get-WriteCallCount | Should -Be 0
        @($script:runRows | Where-Object Status -eq 'Removed').Count | Should -Be 0
        @($script:runRows | Where-Object Status -eq 'Declined').Count | Should -Be 3
    }

    It 'removes every matching grant with -Remove -All -Confirm:$false' {
        Invoke-DelScript -Parameters @{ Remove = $true; All = $true; Confirm = $false } | Should -Be 0
        (Get-GraphCall -Method DELETE).Count | Should -Be 4
        (Get-TestState).Grants.Count | Should -Be 0
    }

    It 'limits -Remove -All with -ConsentType' {
        Invoke-DelScript -Parameters @{ Remove = $true; All = $true; ConsentType = 'User'; Confirm = $false } | Should -Be 0
        (Get-GraphCall -Method DELETE).Count | Should -Be 2
        (Get-TestState).Grants.Count | Should -Be 2
    }

    It 'reports VerificationFailed and exits 1 when the grant still exists after DELETE' {
        (Get-TestState).IgnoreWrites = $true
        Invoke-DelScript -Parameters @{ GrantId = 'grant-bob'; Remove = $true; Confirm = $false } | Should -Be 1
        $script:runRows[0].Status | Should -Be 'VerificationFailed'
    }

    It 'reports VerificationFailed and exits 1 when the scopes remain after PATCH' {
        (Get-TestState).IgnoreWrites = $true
        Invoke-DelScript -Parameters @{ GrantId = 'grant-admin'; Scope = 'Mail.Read'; Remove = $true; Confirm = $false } | Should -Be 1
        $script:runRows[0].Status | Should -Be 'VerificationFailed'
    }
}

Describe 'Grid view selection' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'reports only the grants selected in Out-GridView' {
        Mock Out-GridView { @($InputObject | Where-Object GrantId -eq 'grant-fab') }
        Invoke-DelScript -Parameters @{ UseGridView = $true } | Should -Be 0
        $script:runRows.Count | Should -Be 1
        $script:runRows[0].GrantId | Should -Be 'grant-fab'
        $script:runRows[0].Status | Should -Be 'Selected'
    }

    It 'removes only the grants selected in Out-GridView' {
        Mock Out-GridView { @($InputObject | Where-Object GrantId -eq 'grant-alice') }
        Invoke-DelScript -Parameters @{ UseGridView = $true; Remove = $true; Confirm = $false } | Should -Be 0
        (Get-GraphCall -Method DELETE).Count | Should -Be 1
        (Get-GraphCall -Method DELETE)[0].Uri | Should -Match 'grant-alice$'
    }

    It 'changes nothing when the grid is cancelled' {
        Mock Out-GridView { }
        Invoke-DelScript -Parameters @{ UseGridView = $true; Remove = $true; Confirm = $false } | Should -Be 0
        Get-WriteCallCount | Should -Be 0
        ($script:runWarnings -join ' ') | Should -Match 'No grant was selected'
    }

    It 'does not call Out-GridView unless -UseGridView is given' {
        Mock Out-GridView { throw 'Out-GridView should not be called' }
        Invoke-DelScript | Should -Be 0
        Should -Invoke Out-GridView -Times 0 -Exactly
    }
}

Describe 'Session handling' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'reuses an existing Graph session and leaves it connected' {
        Invoke-DelScript | Should -Be 0
        (Get-TestState).Connects | Should -Be 0
        (Get-TestState).Disconnects | Should -Be 0
    }

    It 'reuses an existing app-only Graph session' {
        (Get-TestState).GraphContext = [pscustomobject]@{ Account = $null; AppName = 'Lab'; Scopes = @(); AuthType = 'AppOnly' }
        Invoke-DelScript | Should -Be 0
        (Get-TestState).Connects | Should -Be 0
        (Get-TestState).Disconnects | Should -Be 0
    }

    It 'connects with the read permission in report mode and disconnects the session it opened' {
        (Get-TestState).GraphContext = $null
        Invoke-DelScript | Should -Be 0
        (Get-TestState).Connects | Should -Be 1
        (Get-TestState).Disconnects | Should -Be 1
        Should -Invoke Connect-MgGraph -Times 1 -Exactly -ParameterFilter { $Scopes -contains 'DelegatedPermissionGrant.Read.All' }
    }

    It 'connects with the write permission for -Remove' {
        (Get-TestState).GraphContext = $null
        Invoke-DelScript -Parameters @{ GrantId = 'grant-bob'; Remove = $true; WhatIf = $true } | Should -Be 0
        Should -Invoke Connect-MgGraph -Times 1 -Exactly -ParameterFilter { $Scopes -contains 'DelegatedPermissionGrant.ReadWrite.All' }
    }

    It 'leaves a script-opened session connected with -KeepConnected' {
        (Get-TestState).GraphContext = $null
        Invoke-DelScript -Parameters @{ KeepConnected = $true } | Should -Be 0
        (Get-TestState).Connects | Should -Be 1
        (Get-TestState).Disconnects | Should -Be 0
    }

    It 'disconnects a script-opened session even when the run fails' {
        (Get-TestState).GraphContext = $null
        (Get-TestState).ListError = New-Object System.Exception('boom')
        Invoke-DelScript | Should -Be 1
        (Get-TestState).Disconnects | Should -Be 1
    }

    It 'stops with exit 1 and does not sign in when -NoConnect is used without a session' {
        (Get-TestState).GraphContext = $null
        Invoke-DelScript -Parameters @{ NoConnect = $true } | Should -Be 1
        (Get-TestState).Connects | Should -Be 0
        ($script:runErrors -join ' ') | Should -Match 'NoConnect'
    }

    It 'uses the existing session with -NoConnect' {
        Invoke-DelScript -Parameters @{ NoConnect = $true } | Should -Be 0
        $script:runRows.Count | Should -Be 4
    }

    It 'reports exit 1 and a clear message when Graph sign-in creates no session' {
        (Get-TestState).GraphContext = $null
        Mock Connect-MgGraph { (Get-TestState).Connects++ }
        Invoke-DelScript | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'did not create a session'
    }
}

Describe 'StrictMode safety' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'handles grants with missing optional properties' {
        $state = Get-TestState
        $state.Grants.Clear()
        $state.Grants.Add([pscustomobject]@{ id = 'grant-min'; clientId = 'sp-contoso' })
        Invoke-DelScript | Should -Be 0
        $script:runError | Should -BeNullOrEmpty
        $script:runRows.Count | Should -Be 1
        $script:runRows[0].Scope | Should -Be ''
    }

    It 'handles a client service principal that no longer exists' {
        $state = Get-TestState
        $state.Grants.Add((Get-GrantFixture -Id 'grant-orphan' -ClientId 'sp-deleted' -ConsentType 'AllPrincipals' -PrincipalId $null -Scope 'User.Read'))
        Invoke-DelScript | Should -Be 0
        $script:runError | Should -BeNullOrEmpty
        $orphan = $script:runRows | Where-Object GrantId -eq 'grant-orphan'
        $orphan.ClientDisplayName | Should -Be ''
        $orphan.ClientId | Should -Be 'sp-deleted'
    }

    It 'handles a response without a value property' {
        Mock Invoke-MgGraphRequest {
            if ($Uri -match '/oauth2PermissionGrants\?') { return [pscustomobject]@{ '@odata.context' = 'x' } }
            Invoke-FakeGraph -Method $Method -Uri $Uri -Body $Body
        }
        Invoke-DelScript | Should -Be 0
        $script:runError | Should -BeNullOrEmpty
        $script:runRows.Count | Should -Be 0
    }
}

Describe 'Fallback when /oauth2PermissionGrants is forbidden' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
        Mock Invoke-MgGraphRequest {
            $state = Get-TestState
            if ($Method -eq 'GET' -and $Uri -match '/v1\.0/oauth2PermissionGrants(\?|/)') {
                $state.Calls.Add([pscustomobject]@{ Method = $Method; Uri = $Uri; Body = $Body })
                if ($Uri -match '/oauth2PermissionGrants/does-not-exist$') { throw (Get-GraphErrorFixture -Status 400 -Message 'Filter is invalid. id') }
                throw (Get-GraphErrorFixture -Status 403 -Message 'Insufficient privileges to complete the operation.')
            }
            Invoke-FakeGraph -Method $Method -Uri $Uri -Body $Body
        }
    }

    It 'reports every grant by reading the grants of each service principal' {
        Invoke-DelScript | Should -Be 0
        $script:runError | Should -BeNullOrEmpty
        $script:runRows.Count | Should -Be 4
        @($script:runRows | Where-Object Status -ne 'Present').Count | Should -Be 0
        Get-WriteCallCount | Should -Be 0
    }

    It 'follows pagination while falling back' {
        (Get-TestState).PageSize = 2
        Invoke-DelScript | Should -Be 0
        $script:runRows.Count | Should -Be 4
    }

    It 'finds a grant by -GrantId through the fallback' {
        Invoke-DelScript -Parameters @{ GrantId = 'grant-bob' } | Should -Be 0
        $script:runRows.Count | Should -Be 1
        $script:runRows[0].GrantId | Should -Be 'grant-bob'
        $script:runRows[0].Status | Should -Be 'Present'
    }

    It 'reports AlreadyRemoved for a -GrantId that the fallback cannot find' {
        Invoke-DelScript -Parameters @{ GrantId = 'grant-gone' } | Should -Be 0
        $script:runRows[0].Status | Should -Be 'AlreadyRemoved'
    }

    It 'reports AlreadyRemoved for an invalid grant ID (HTTP 400)' {
        Invoke-DelScript -Parameters @{ GrantId = 'does-not-exist' } | Should -Be 0
        $script:runError | Should -BeNullOrEmpty
        $script:runRows[0].Status | Should -Be 'AlreadyRemoved'
    }

    It 'removes grants with -Remove -WhatIf through the fallback without writing' {
        Invoke-DelScript -Parameters @{ Remove = $true; All = $true; WhatIf = $true } | Should -Be 0
        @($script:runRows | Where-Object Status -eq 'WouldRemove').Count | Should -Be 4
        Get-WriteCallCount | Should -Be 0
    }

    It 'verifies a delete through the client service principal grants' {
        Invoke-DelScript -Parameters @{ GrantId = 'grant-bob'; Remove = $true; Confirm = $false } | Should -Be 0
        $script:runRows[0].Status | Should -Be 'Removed'
        (Get-GraphCall -Method DELETE).Count | Should -Be 1
    }

    It 'verifies a scope update through the client service principal grants' {
        Invoke-DelScript -Parameters @{ GrantId = 'grant-admin'; Scope = 'Mail.Read'; Remove = $true; Confirm = $false } | Should -Be 0
        $script:runRows[0].Status | Should -Be 'Updated'
    }

    It 'exits 1 with a clear message when the fallback also fails' {
        (Get-TestState).ListError = Get-GraphErrorFixture -Status 403 -Message 'Insufficient privileges to complete the operation.'
        Invoke-DelScript | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'per service principal also failed'
    }
}
