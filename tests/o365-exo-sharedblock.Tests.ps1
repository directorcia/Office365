#requires -Version 5.1
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline Pester 5 tests for o365-exo-sharedblock.ps1 (v2.0).
.DESCRIPTION
    Exchange Online and Microsoft Graph calls are mocked, so the tests need no tenant, network or
    signed-in session. Stand-in commands are defined when the ExchangeOnlineManagement or
    Microsoft.Graph.Authentication modules are not loaded.
.EXAMPLE
    Invoke-Pester -Path ./tests/o365-exo-sharedblock.Tests.ps1
#>

BeforeAll {
    [System.AppDomain]::CurrentDomain.SetData('ExoSharedBlockTests', @{})
    function Get-TestState { return [System.AppDomain]::CurrentDomain.GetData('ExoSharedBlockTests') }

    $script:scriptPath = Join-Path -Path (Split-Path -Parent $PSScriptRoot) -ChildPath 'o365-exo-sharedblock.ps1'
    $script:wikiUrl = 'https://github.com/directorcia/Office365/wiki/Shared-Mailbox-Sign-In-Block'
    $script:stubNames = @(
        'Get-ConnectionInformation', 'Connect-ExchangeOnline', 'Disconnect-ExchangeOnline', 'Get-EXOMailbox', 'Get-Mailbox', 'Get-OrganizationConfig',
        'Get-MgContext', 'Connect-MgGraph', 'Disconnect-MgGraph', 'Invoke-MgGraphRequest'
    )
    $script:createdStubs = New-Object 'System.Collections.Generic.List[string]'

    Import-Module ExchangeOnlineManagement -ErrorAction SilentlyContinue
    Import-Module Microsoft.Graph.Authentication -ErrorAction SilentlyContinue

    $stubs = @{
        'Get-ConnectionInformation'  = { [CmdletBinding()] param() }
        'Connect-ExchangeOnline'     = { [CmdletBinding()] param([switch]$ShowBanner) $null = $ShowBanner }
        'Disconnect-ExchangeOnline'  = { [CmdletBinding()] param() }
        'Get-EXOMailbox'             = { [CmdletBinding()] param([string]$RecipientTypeDetails, [string]$ResultSize, [string[]]$Properties) $null = $RecipientTypeDetails, $ResultSize, $Properties }
        'Get-Mailbox'                = { [CmdletBinding()] param([string]$RecipientTypeDetails, [string]$ResultSize) $null = $RecipientTypeDetails, $ResultSize }
        'Get-OrganizationConfig'     = { [CmdletBinding()] param() }
        'Get-MgContext'              = { [CmdletBinding()] param() }
        'Connect-MgGraph'            = { [CmdletBinding()] param([string[]]$Scopes, [switch]$NoWelcome) $null = $Scopes, $NoWelcome }
        'Disconnect-MgGraph'         = { [CmdletBinding()] param() }
        'Invoke-MgGraphRequest'      = { [CmdletBinding()] param([string]$Method, [string]$Uri, [object]$Body, [string]$ContentType, [string]$OutputType) $null = $Method, $Uri, $Body, $ContentType, $OutputType }
    }
    foreach ($name in $script:stubNames) {
        if (-not (Get-Command -Name $name -ErrorAction SilentlyContinue)) {
            Set-Item -Path ('Function:\global:' + $name) -Value $stubs[$name]
            $script:createdStubs.Add($name)
        }
    }

    function Get-GraphErrorFixture {
        param([int]$Status, [string]$Message)
        $exception = New-Object System.Net.Http.HttpRequestException($Message)
        $exception | Add-Member -NotePropertyName StatusCode -NotePropertyValue ([System.Net.HttpStatusCode]$Status) -Force
        return $exception
    }

    function Get-TestMailboxFixture {
        param(
            [string]$DisplayName,
            [AllowEmptyString()][string]$UserPrincipalName = '',
            [AllowEmptyString()][string]$PrimarySmtpAddress = '',
            [AllowEmptyString()][string]$ExternalDirectoryObjectId = '',
            [string]$Alias = ''
        )
        if (-not $Alias) { $Alias = $DisplayName -replace '\s', '' }
        return [pscustomobject]@{
            DisplayName               = $DisplayName
            Alias                     = $Alias
            UserPrincipalName         = $UserPrincipalName
            PrimarySmtpAddress        = $PrimarySmtpAddress
            ExternalDirectoryObjectId = $ExternalDirectoryObjectId
            RecipientTypeDetails      = 'SharedMailbox'
        }
    }

    function Initialize-FakeTenant {
        # Three shared mailboxes: blocked, enabled, and one with a blank UPN.
        $state = Get-TestState
        $state.Clear()
        $state.ExoConnected = $true
        $state.GraphContext = [pscustomobject]@{ Account = 'admin@contoso.com'; TenantId = 'tenant'; Scopes = @('User.Read.All', 'User.ReadWrite.All'); AuthType = 'Delegated' }
        $state.Mailboxes = @(
            (Get-TestMailboxFixture -DisplayName 'Blocked Box' -UserPrincipalName 'blocked@contoso.com' -PrimarySmtpAddress 'blocked@contoso.com' -ExternalDirectoryObjectId 'aaaaaaaa-0000-0000-0000-000000000001'),
            (Get-TestMailboxFixture -DisplayName 'Open Box' -UserPrincipalName 'open@contoso.com' -PrimarySmtpAddress 'open@contoso.com' -ExternalDirectoryObjectId 'aaaaaaaa-0000-0000-0000-000000000002'),
            (Get-TestMailboxFixture -DisplayName 'Blank Upn' -UserPrincipalName '' -PrimarySmtpAddress 'blank@contoso.com' -ExternalDirectoryObjectId 'aaaaaaaa-0000-0000-0000-000000000003')
        )
        $state.Users = @{
            'aaaaaaaa-0000-0000-0000-000000000001' = @{ id = 'aaaaaaaa-0000-0000-0000-000000000001'; displayName = 'Blocked Box'; userPrincipalName = 'blocked@contoso.com'; accountEnabled = $false }
            'aaaaaaaa-0000-0000-0000-000000000002' = @{ id = 'aaaaaaaa-0000-0000-0000-000000000002'; displayName = 'Open Box'; userPrincipalName = 'open@contoso.com'; accountEnabled = $true }
            'aaaaaaaa-0000-0000-0000-000000000003' = @{ id = 'aaaaaaaa-0000-0000-0000-000000000003'; displayName = 'Blank Upn'; userPrincipalName = 'blank@contoso.com'; accountEnabled = $true }
            'open@contoso.com'                     = @{ id = 'aaaaaaaa-0000-0000-0000-000000000002'; displayName = 'Open Box'; userPrincipalName = 'open@contoso.com'; accountEnabled = $true }
            'blank@contoso.com'                    = @{ id = 'aaaaaaaa-0000-0000-0000-000000000003'; displayName = 'Blank Upn'; userPrincipalName = 'blank@contoso.com'; accountEnabled = $true }
        }
        $state.Calls = New-Object 'System.Collections.Generic.List[object]'
        $state.PatchFails = $false
        $state.VerifyStillEnabled = $false
        $state.LookupError = $null
        $state.Missing404 = @()
    }

    function Invoke-FakeGraph {
        param([string]$Method, [string]$Uri, [object]$Body)
        $state = Get-TestState
        $state.Calls.Add([pscustomobject]@{ Method = $Method; Uri = $Uri; Body = $Body })
        if ($Uri -notmatch '/v1\.0/users/([^?]+)') { throw "Unexpected Graph URI in test: $Uri" }
        $key = [uri]::UnescapeDataString($Matches[1])
        if ($Method -eq 'PATCH') {
            if ($state.PatchFails) { throw (Get-GraphErrorFixture -Status 403 -Message 'Insufficient privileges to complete the operation.') }
            if ($state.Users.ContainsKey($key) -and -not $state.VerifyStillEnabled) {
                $id = $state.Users[$key].id
                foreach ($k in @($state.Users.Keys)) { if ($state.Users[$k].id -eq $id) { $state.Users[$k].accountEnabled = $false } }
            }
            return $null
        }
        if ($Method -ne 'GET') { throw "Unexpected Graph method in test: $Method" }
        if ($null -ne $state.LookupError) { throw $state.LookupError }
        if ($state.Missing404 -contains $key -or -not $state.Users.ContainsKey($key)) {
            throw (Get-GraphErrorFixture -Status 404 -Message "Resource '$key' does not exist or one of its queried reference-property objects are not present.")
        }
        $u = $state.Users[$key]
        return [pscustomobject]@{ id = $u.id; displayName = $u.displayName; userPrincipalName = $u.userPrincipalName; accountEnabled = $u.accountEnabled }
    }

    function Register-CommonMock {
        Mock Get-ConnectionInformation {
            if ((Get-TestState).ExoConnected) { [pscustomobject]@{ State = 'Connected'; ConnectionUri = 'https://outlook.office365.com/powershell-liveid/' } }
        }
        Mock Connect-ExchangeOnline { (Get-TestState).ExoConnected = $true }
        Mock Disconnect-ExchangeOnline { }
        Mock Get-EXOMailbox { @((Get-TestState).Mailboxes) }
        Mock Get-Mailbox { @((Get-TestState).Mailboxes) }
        Mock Get-MgContext { (Get-TestState).GraphContext }
        Mock Connect-MgGraph {
            (Get-TestState).GraphContext = [pscustomobject]@{ Account = 'admin@contoso.com'; TenantId = 'tenant'; Scopes = @($Scopes); AuthType = 'Delegated' }
        }
        Mock Disconnect-MgGraph { }
        Mock Invoke-MgGraphRequest { Invoke-FakeGraph -Method $Method -Uri $Uri -Body $Body }
    }

    function Invoke-SharedBlockScript {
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
        $script:runRows = @($all | Where-Object { $_ -is [pscustomobject] -and $_.PSObject.Properties['Status'] })
        $script:runWarnings = @($all | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { [string]$_ })
        $script:runInfo = @($all | Where-Object { $_ -is [System.Management.Automation.InformationRecord] } | ForEach-Object { [string]$_ })
        $script:runErrors = @($all | Where-Object { $_ -is [System.Management.Automation.ErrorRecord] } | ForEach-Object { [string]$_ })
        return $global:LASTEXITCODE
    }

    function Get-GraphCall {
        param([string]$Method)
        return @((Get-TestState).Calls | Where-Object { $_.Method -eq $Method })
    }
}

AfterAll {
    foreach ($fn in $script:createdStubs) {
        Remove-Item "Function:\$fn" -ErrorAction SilentlyContinue
    }
    [System.AppDomain]::CurrentDomain.SetData('ExoSharedBlockTests', $null)
}

Describe 'o365-exo-sharedblock.ps1 file and help' {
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
        (Get-Help $script:scriptPath -Full | Out-String) | Should -Match 'Shared-Mailbox-Sign-In-Block'
    }

    It 'documents every parameter and the status values in Get-Help' {
        $helpText = Get-Help $script:scriptPath -Full | Out-String -Width 250
        foreach ($p in 'Block', 'Identity', 'CsvPath', 'NoConnect', 'KeepConnected', 'FailOnUnblocked', 'WhatIf', 'Confirm') {
            $helpText | Should -Match ('-' + $p)
        }
        foreach ($s in 'AlreadyBlocked', 'SignInEnabled', 'WouldBlock', 'Blocked', 'Declined', 'VerificationFailed', 'UserNotFound', 'Failed') {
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

    It 'uses Set-StrictMode and does not use the retired AzureAD module or Clear-Host' {
        $script:text | Should -Match 'Set-StrictMode -Version Latest'
        $commands = @($script:ast.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() })
        $commands | Should -Not -Contain 'Clear-Host'
        $commands | Should -Not -Contain 'Get-AzureADUser'
        $commands | Should -Not -Contain 'Set-AzureADUser'
        $commands | Should -Not -Contain 'Write-Host'
        $commands | Should -Contain 'Invoke-MgGraphRequest'
    }
}

Describe 'Report mode (default, read-only)' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'reports already blocked and enabled shared mailboxes without any PATCH' {
        Invoke-SharedBlockScript | Should -Be 0
        $script:runRows.Count | Should -Be 3
        ($script:runRows | Where-Object DisplayName -eq 'Blocked Box').Status | Should -Be 'AlreadyBlocked'
        ($script:runRows | Where-Object DisplayName -eq 'Open Box').Status | Should -Be 'SignInEnabled'
        ($script:runRows | Where-Object DisplayName -eq 'Blank Upn').Status | Should -Be 'SignInEnabled'
        (Get-GraphCall -Method PATCH).Count | Should -Be 0
    }

    It 'requests ExternalDirectoryObjectId from Get-EXOMailbox' {
        Invoke-SharedBlockScript | Should -Be 0
        Should -Invoke Get-EXOMailbox -Times 1 -Exactly -ParameterFilter {
            $RecipientTypeDetails -eq 'SharedMailbox' -and $Properties -contains 'ExternalDirectoryObjectId'
        }
    }

    It 'looks up users by ExternalDirectoryObjectId, including a shared mailbox with a blank UPN' {
        Invoke-SharedBlockScript | Should -Be 0
        $blank = $script:runRows | Where-Object DisplayName -eq 'Blank Upn'
        $blank.LookupMethod | Should -Be 'ExternalDirectoryObjectId'
        $blank.UserPrincipalName | Should -Be ''
        $blank.UserPrincipalNameInEntra | Should -Be 'blank@contoso.com'
        Should -Invoke Invoke-MgGraphRequest -Times 1 -Exactly -ParameterFilter { $Uri -match '/users/aaaaaaaa-0000-0000-0000-000000000003\?' }
    }

    It 'handles zero shared mailboxes' {
        (Get-TestState).Mailboxes = @()
        Invoke-SharedBlockScript | Should -Be 0
        $script:runError | Should -BeNullOrEmpty
        $script:runRows.Count | Should -Be 0
    }

    It 'handles a single shared mailbox' {
        (Get-TestState).Mailboxes = @((Get-TestState).Mailboxes[0])
        Invoke-SharedBlockScript | Should -Be 0
        $script:runRows.Count | Should -Be 1
        $script:runRows[0].Status | Should -Be 'AlreadyBlocked'
    }

    It 'limits the run with -Identity' {
        Invoke-SharedBlockScript -Parameters @{ Identity = 'open@contoso.com' } | Should -Be 0
        $script:runRows.Count | Should -Be 1
        $script:runRows[0].DisplayName | Should -Be 'Open Box'
    }

    It 'warns when -Identity matches no shared mailbox' {
        Invoke-SharedBlockScript -Parameters @{ Identity = 'nobody@contoso.com' } | Should -Be 0
        $script:runRows.Count | Should -Be 0
        ($script:runWarnings -join ' ') | Should -Match 'No shared mailbox matched'
    }

    It 'exits 2 with -FailOnUnblocked when a shared mailbox still allows sign-in' {
        Invoke-SharedBlockScript -Parameters @{ FailOnUnblocked = $true } | Should -Be 2
    }

    It 'exits 0 with -FailOnUnblocked when every shared mailbox is blocked' {
        foreach ($k in @((Get-TestState).Users.Keys)) { (Get-TestState).Users[$k].accountEnabled = $false }
        Invoke-SharedBlockScript -Parameters @{ FailOnUnblocked = $true } | Should -Be 0
    }

    It 'writes a CSV report with -CsvPath' {
        $csv = Join-Path $TestDrive 'shared.csv'
        Invoke-SharedBlockScript -Parameters @{ CsvPath = $csv } | Should -Be 0
        $rows = @(Import-Csv -LiteralPath $csv)
        $rows.Count | Should -Be 3
        $rows[0].PSObject.Properties.Name | Should -Contain 'Status'
    }

    It 'does not write the CSV report with -CsvPath -WhatIf' {
        $csv = Join-Path $TestDrive 'whatif.csv'
        Invoke-SharedBlockScript -Parameters @{ CsvPath = $csv; WhatIf = $true } | Should -Be 0
        Test-Path -LiteralPath $csv | Should -BeFalse
    }
}

Describe 'User lookup fallbacks and errors' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'falls back to UserPrincipalName when ExternalDirectoryObjectId is empty' {
        $state = Get-TestState
        $state.Mailboxes = @(Get-TestMailboxFixture -DisplayName 'Open Box' -UserPrincipalName 'open@contoso.com' -PrimarySmtpAddress 'open@contoso.com' -ExternalDirectoryObjectId '')
        Invoke-SharedBlockScript | Should -Be 0
        $script:runRows[0].LookupMethod | Should -Be 'UserPrincipalName'
        $script:runRows[0].Status | Should -Be 'SignInEnabled'
    }

    It 'falls back to UserPrincipalName when the object ID is not found in Entra ID' {
        (Get-TestState).Missing404 = @('aaaaaaaa-0000-0000-0000-000000000002')
        Invoke-SharedBlockScript -Parameters @{ Identity = 'open@contoso.com' } | Should -Be 0
        $script:runRows[0].LookupMethod | Should -Be 'UserPrincipalName'
        $script:runRows[0].Status | Should -Be 'SignInEnabled'
    }

    It 'URL-encodes a UPN with special characters' {
        $state = Get-TestState
        $state.Mailboxes = @(Get-TestMailboxFixture -DisplayName 'Odd' -UserPrincipalName "o'brien#1@contoso.com" -ExternalDirectoryObjectId '')
        $state.Users["o'brien#1@contoso.com"] = @{ id = 'aaaaaaaa-0000-0000-0000-000000000009'; displayName = 'Odd'; userPrincipalName = "o'brien#1@contoso.com"; accountEnabled = $false }
        Invoke-SharedBlockScript | Should -Be 0
        $script:runRows[0].Status | Should -Be 'AlreadyBlocked'
        (Get-GraphCall -Method GET)[0].Uri | Should -Match "o%27brien%231%40contoso.com"
    }

    It 'falls back to PrimarySmtpAddress when UPN and object ID are both empty' {
        $state = Get-TestState
        $state.Mailboxes = @(Get-TestMailboxFixture -DisplayName 'Blank Upn' -UserPrincipalName '' -PrimarySmtpAddress 'blank@contoso.com' -ExternalDirectoryObjectId '')
        Invoke-SharedBlockScript | Should -Be 0
        $script:runRows[0].LookupMethod | Should -Be 'PrimarySmtpAddress'
    }

    It 'reports UserNotFound and exits 1 when the Entra ID user does not exist' {
        $state = Get-TestState
        $state.Mailboxes = @(
            (Get-TestMailboxFixture -DisplayName 'Gone' -UserPrincipalName 'gone@contoso.com' -ExternalDirectoryObjectId 'aaaaaaaa-0000-0000-0000-00000000ffff'),
            $state.Mailboxes[0]
        )
        Invoke-SharedBlockScript | Should -Be 1
        $script:runError | Should -BeNullOrEmpty
        ($script:runRows | Where-Object DisplayName -eq 'Gone').Status | Should -Be 'UserNotFound'
        ($script:runRows | Where-Object DisplayName -eq 'Blocked Box').Status | Should -Be 'AlreadyBlocked'
    }

    It 'reports UserNotFound without calling Graph when the mailbox has no identifier' {
        (Get-TestState).Mailboxes = @(Get-TestMailboxFixture -DisplayName 'No Ids')
        Invoke-SharedBlockScript | Should -Be 1
        $script:runRows[0].Status | Should -Be 'UserNotFound'
        (Get-TestState).Calls.Count | Should -Be 0
    }

    It 'reports Failed and exits 1 on HTTP 403 without crashing' {
        (Get-TestState).LookupError = Get-GraphErrorFixture -Status 403 -Message 'Insufficient privileges to complete the operation.'
        Invoke-SharedBlockScript | Should -Be 1
        $script:runError | Should -BeNullOrEmpty
        @($script:runRows | Where-Object Status -eq 'Failed').Count | Should -Be 3
        $script:runRows[0].Detail | Should -Match '403'
        (Get-GraphCall -Method PATCH).Count | Should -Be 0
    }

    It 'reports Failed when accountEnabled is missing from the Graph response' {
        Mock Invoke-MgGraphRequest { [pscustomobject]@{ id = 'aaaaaaaa-0000-0000-0000-000000000002'; userPrincipalName = 'open@contoso.com' } }
        Invoke-SharedBlockScript -Parameters @{ Identity = 'open@contoso.com' } | Should -Be 1
        $script:runRows[0].Status | Should -Be 'Failed'
    }

    It 'exits 1 with a clear error when shared mailboxes cannot be read' {
        Mock Get-EXOMailbox { throw 'Access denied' }
        Invoke-SharedBlockScript | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'Could not read shared mailboxes'
    }
}

Describe 'Block mode' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'blocks only enabled accounts with -Block -Confirm:$false and verifies the read-back' {
        Invoke-SharedBlockScript -Parameters @{ Block = $true; Confirm = $false } | Should -Be 0
        ($script:runRows | Where-Object DisplayName -eq 'Blocked Box').Status | Should -Be 'AlreadyBlocked'
        ($script:runRows | Where-Object DisplayName -eq 'Open Box').Status | Should -Be 'Blocked'
        ($script:runRows | Where-Object DisplayName -eq 'Blank Upn').Status | Should -Be 'Blocked'
        $patches = Get-GraphCall -Method PATCH
        $patches.Count | Should -Be 2
        ($patches[0].Body | ConvertFrom-Json).accountEnabled | Should -BeFalse
        $patches.Uri | Should -Not -Contain 'https://graph.microsoft.com/v1.0/users/aaaaaaaa-0000-0000-0000-000000000001'
    }

    It 'is idempotent: a second -Block run sends no PATCH' {
        Invoke-SharedBlockScript -Parameters @{ Block = $true; Confirm = $false } | Should -Be 0
        (Get-TestState).Calls.Clear()
        Invoke-SharedBlockScript -Parameters @{ Block = $true; Confirm = $false } | Should -Be 0
        (Get-GraphCall -Method PATCH).Count | Should -Be 0
        @($script:runRows | Where-Object Status -eq 'AlreadyBlocked').Count | Should -Be 3
    }

    It 'sends no PATCH with -Block -WhatIf and reports WouldBlock' {
        Invoke-SharedBlockScript -Parameters @{ Block = $true; WhatIf = $true } | Should -Be 0
        (Get-GraphCall -Method PATCH).Count | Should -Be 0
        @($script:runRows | Where-Object Status -eq 'WouldBlock').Count | Should -Be 2
    }

    It 'sends no PATCH without -Block even with -Confirm:$false' {
        Invoke-SharedBlockScript -Parameters @{ Confirm = $false } | Should -Be 0
        (Get-GraphCall -Method PATCH).Count | Should -Be 0
    }

    It 'reports Declined and sends no PATCH when confirmation is declined or not possible' {
        # With ConfirmImpact High, -Confirm asks the host; a host that cannot prompt does not approve the change.
        Invoke-SharedBlockScript -Parameters @{ Block = $true; Confirm = $true } | Should -BeIn @(0, 1)
        (Get-GraphCall -Method PATCH).Count | Should -Be 0
        @($script:runRows | Where-Object Status -in @('Declined', 'Blocked')).Count | Should -Be 2
        @($script:runRows | Where-Object Status -eq 'Blocked').Count | Should -Be 0
    }

    It 'reports VerificationFailed and exits 1 when the read-back still shows sign-in enabled' {
        (Get-TestState).VerifyStillEnabled = $true
        Invoke-SharedBlockScript -Parameters @{ Block = $true; Confirm = $false; Identity = 'open@contoso.com' } | Should -Be 1
        $script:runRows[0].Status | Should -Be 'VerificationFailed'
    }

    It 'reports Failed and exits 1 when the PATCH fails' {
        (Get-TestState).PatchFails = $true
        Invoke-SharedBlockScript -Parameters @{ Block = $true; Confirm = $false; Identity = 'open@contoso.com' } | Should -Be 1
        $script:runRows[0].Status | Should -Be 'Failed'
        $script:runRows[0].Detail | Should -Match 'Could not block sign-in'
    }

    It 'skips already blocked accounts with -Block -WhatIf' {
        Invoke-SharedBlockScript -Parameters @{ Block = $true; WhatIf = $true; Identity = 'blocked@contoso.com' } | Should -Be 0
        $script:runRows[0].Status | Should -Be 'AlreadyBlocked'
    }
}

Describe 'Session handling' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'reuses existing sessions and leaves them connected' {
        Invoke-SharedBlockScript | Should -Be 0
        Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
        Should -Invoke Connect-MgGraph -Times 0 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 0 -Exactly
        Should -Invoke Disconnect-MgGraph -Times 0 -Exactly
    }

    It 'connects when no session exists and disconnects only the sessions it opened' {
        $state = Get-TestState
        $state.ExoConnected = $false
        $state.GraphContext = $null
        Invoke-SharedBlockScript | Should -Be 0
        Should -Invoke Connect-ExchangeOnline -Times 1 -Exactly
        Should -Invoke Connect-MgGraph -Times 1 -Exactly -ParameterFilter { $Scopes -contains 'User.Read.All' -and $Scopes -notcontains 'User.ReadWrite.All' }
        Should -Invoke Disconnect-ExchangeOnline -Times 1 -Exactly
        Should -Invoke Disconnect-MgGraph -Times 1 -Exactly
    }

    It 'requests User.ReadWrite.All when connecting for -Block' {
        (Get-TestState).GraphContext = $null
        Invoke-SharedBlockScript -Parameters @{ Block = $true; WhatIf = $true } | Should -Be 0
        Should -Invoke Connect-MgGraph -Times 1 -Exactly -ParameterFilter { $Scopes -contains 'User.ReadWrite.All' }
        Should -Invoke Disconnect-ExchangeOnline -Times 0 -Exactly
    }

    It 'keeps script-opened sessions with -KeepConnected' {
        $state = Get-TestState
        $state.ExoConnected = $false
        $state.GraphContext = $null
        Invoke-SharedBlockScript -Parameters @{ KeepConnected = $true } | Should -Be 0
        Should -Invoke Connect-ExchangeOnline -Times 1 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 0 -Exactly
        Should -Invoke Disconnect-MgGraph -Times 0 -Exactly
    }

    It 'disconnects a script-opened session even when the run fails' {
        (Get-TestState).ExoConnected = $false
        Mock Get-EXOMailbox { throw 'boom' }
        Invoke-SharedBlockScript | Should -Be 1
        Should -Invoke Disconnect-ExchangeOnline -Times 1 -Exactly
    }

    It 'stops with exit 1 and does not sign in when -NoConnect is used without sessions' {
        $state = Get-TestState
        $state.ExoConnected = $false
        $state.GraphContext = $null
        Invoke-SharedBlockScript -Parameters @{ NoConnect = $true } | Should -Be 1
        Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
        Should -Invoke Connect-MgGraph -Times 0 -Exactly
        ($script:runErrors -join ' ') | Should -Match 'NoConnect'
    }

    It 'reuses an existing Graph session that lacks the read scope without replacing or disconnecting it' {
        (Get-TestState).GraphContext = [pscustomobject]@{ Account = 'admin@contoso.com'; Scopes = @('Mail.Read'); AuthType = 'Delegated' }
        Invoke-SharedBlockScript | Should -Be 0
        Should -Invoke Connect-MgGraph -Times 0 -Exactly
        Should -Invoke Disconnect-MgGraph -Times 0 -Exactly
        ($script:runWarnings -join ' ') | Should -Match 'does not list User.Read.All'
    }

    It 'reports exit 1 and a clear message when Graph sign-in creates no session' {
        (Get-TestState).GraphContext = $null
        Mock Connect-MgGraph { }
        Invoke-SharedBlockScript | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'did not create a session'
        Should -Invoke Disconnect-ExchangeOnline -Times 0 -Exactly
    }

    It 'reuses an app-only Graph session that lists no delegated scopes' {
        (Get-TestState).GraphContext = [pscustomobject]@{ Account = $null; AppName = 'Lab'; Scopes = @(); AuthType = 'AppOnly' }
        Invoke-SharedBlockScript | Should -Be 0
        Should -Invoke Connect-MgGraph -Times 0 -Exactly
    }
}
