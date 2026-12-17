#requires -Version 5.1
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline Pester 5 tests for asd-owamail-get.ps1.
.DESCRIPTION
    Mocks all Exchange Online cmdlets (Get-ConnectionInformation, Connect-ExchangeOnline,
    Disconnect-ExchangeOnline, Get-OrganizationConfig, Get-AcceptedDomain, Get-OwaMailboxPolicy),
    Get-Module, Import-Module, Invoke-WebRequest, and Start-Process so the suite runs completely
    offline with no live tenant or network dependency.
.EXAMPLE
    Invoke-Pester -Path ./tests/asd-owamail-get.Tests.ps1
#>

BeforeAll {
    $script:repoRoot = Split-Path -Parent $PSScriptRoot
    $script:scriptPath = if ($env:ASD_OWAMAIL_TEST_TARGET) {
        $env:ASD_OWAMAIL_TEST_TARGET
    }
    else {
        Join-Path -Path $script:repoRoot -ChildPath 'asd-owamail-get.ps1'
    }
    $script:wikiUrl = 'https://github.com/directorcia/Office365/wiki/ASD-OWA-Mailbox-Configuration-Check'

    [System.AppDomain]::CurrentDomain.SetData('AsdOwaMailTests', @{
        Connected         = $true
        IsEopSession      = $false
        TenantGuid        = '3e4b724c-4b60-45e6-a45f-3ee6d15c485b'
        OrgDomain         = 'contoso.onmicrosoft.com'
        OrgDisplayName    = 'Contoso'
        AcceptedDomains   = @('contoso.onmicrosoft.com', 'contoso.com')
        Policies          = @()
        ThrowOnPolicy     = $null
        ThrowOnConnect    = $null
        ThrowOnOrgConfig  = $null
        ModuleLoaded      = $true
        ModuleAvailable   = $true
        WebBaselineJson   = $null
        ThrowOnWebRequest = $null
        ConnectCalls      = 0
        DisconnectCalls   = 0
        StartProcessCalls = 0
        LastConnectParams = @{}
    })
    function Get-TestState { return [System.AppDomain]::CurrentDomain.GetData('AsdOwaMailTests') }

    $stubs = @{
        'Get-ConnectionInformation' = { [CmdletBinding()] param() }
        'Connect-ExchangeOnline'    = {
            [CmdletBinding()]
            param(
                [switch]$ShowBanner,
                [switch]$Device,
                [string]$Organization,
                [string]$AppId,
                [string]$CertificateThumbprint,
                [string]$CertificateFilePath,
                [securestring]$CertificatePassword
            )
            $null = $ShowBanner, $Device, $Organization, $AppId, $CertificateThumbprint, $CertificateFilePath, $CertificatePassword
        }
        'Disconnect-ExchangeOnline' = { [CmdletBinding()] param([switch]$Confirm) $null = $Confirm }
        'Get-OrganizationConfig'    = { [CmdletBinding()] param() }
        'Get-AcceptedDomain'        = { [CmdletBinding()] param() }
        'Get-OwaMailboxPolicy'      = { [CmdletBinding()] param([string]$Identity) $null = $Identity }
    }
    foreach ($name in $stubs.Keys) {
        if (-not (Get-Command -Name $name -ErrorAction SilentlyContinue)) {
            Set-Item -Path ('Function:\global:' + $name) -Value $stubs[$name]
        }
    }

    function Get-CompliantPolicyFixture {
        param(
            [string]$Name = 'OwaMailboxPolicy-Default'
        )
        return [pscustomobject]@{
            Name                                      = $Name
            Identity                                  = $Name
            IsDefault                                 = ($Name -eq 'OwaMailboxPolicy-Default')
            InstantMessagingEnabled                   = $true
            TextMessagingEnabled                      = $true
            ActiveSyncIntegrationEnabled              = $false
            ContactsEnabled                           = $true
            LinkedInEnabled                           = $false
            AllAddressListsEnabled                    = $true
            JournalEnabled                            = $false
            NotesEnabled                              = $true
            RulesEnabled                              = $true
            RecoverDeletedItemsEnabled                = $true
            ChangePasswordEnabled                     = $true
            ThemeSelectionEnabled                     = $true
            PremiumClientEnabled                      = $true
            SignaturesEnabled                         = $true
            WeatherEnabled                            = $true
            PlacesEnabled                             = $false
            LocalEventsEnabled                        = $false
            InterestingCalendarsEnabled               = $false
            CalendarEnabled                           = $true
            TasksEnabled                              = $true
            RemindersAndNotificationsEnabled          = $true
            DirectFileAccessOnPublicComputersEnabled  = $false
            DirectFileAccessOnPrivateComputersEnabled = $true
            OfflineEnabledWeb                         = $true
        }
    }

    function Initialize-TestState {
        $s = Get-TestState
        $s.Connected = $true
        $s.IsEopSession = $false
        $s.TenantGuid = '3e4b724c-4b60-45e6-a45f-3ee6d15c485b'
        $s.OrgDomain = 'contoso.onmicrosoft.com'
        $s.OrgDisplayName = 'Contoso'
        $s.AcceptedDomains = @('contoso.onmicrosoft.com', 'contoso.com')
        $s.Policies = @(Get-CompliantPolicyFixture)
        $s.ThrowOnPolicy = $null
        $s.ThrowOnConnect = $null
        $s.ThrowOnOrgConfig = $null
        $s.ModuleLoaded = $true
        $s.ModuleAvailable = $true
        $s.WebBaselineJson = @'
{
  "OwaMailboxPolicy-Default": {
    "InstantMessagingEnabled": true,
    "TextMessagingEnabled": true,
    "ActiveSyncIntegrationEnabled": false,
    "ContactsEnabled": true,
    "LinkedInEnabled": false,
    "AllAddressListsEnabled": true,
    "JournalEnabled": false,
    "NotesEnabled": true,
    "RulesEnabled": true,
    "RecoverDeletedItemsEnabled": true,
    "ChangePasswordEnabled": true,
    "ThemeSelectionEnabled": true,
    "PremiumClientEnabled": true,
    "SignaturesEnabled": true,
    "WeatherEnabled": true,
    "PlacesEnabled": false,
    "LocalEventsEnabled": false,
    "InterestingCalendarsEnabled": false,
    "CalendarEnabled": true,
    "TasksEnabled": true,
    "RemindersAndNotificationsEnabled": true,
    "DirectFileAccessOnPublicComputersEnabled": false,
    "DirectFileAccessOnPrivateComputersEnabled": true,
    "OfflineEnabledWeb": true
  }
}
'@
        $s.ThrowOnWebRequest = $null
        $s.ConnectCalls = 0
        $s.DisconnectCalls = 0
        $s.StartProcessCalls = 0
        $s.LastConnectParams = @{}
    }

    function Register-DefaultMock {
        Mock Get-Module {
            $s = Get-TestState
            if ($ListAvailable) {
                if ($s.ModuleAvailable) { return [pscustomobject]@{ Name = 'ExchangeOnlineManagement'; Version = [version]'3.11.1' } }
                return $null
            }
            if ($s.ModuleLoaded) { return [pscustomobject]@{ Name = 'ExchangeOnlineManagement'; Version = [version]'3.11.1' } }
            return $null
        } -ParameterFilter { $Name -eq 'ExchangeOnlineManagement' }

        Mock Import-Module {
            $s = Get-TestState
            $s.ModuleLoaded = $true
        } -ParameterFilter { $Name -eq 'ExchangeOnlineManagement' }

        Mock Get-ConnectionInformation {
            $s = Get-TestState
            if (-not $s.Connected) { return @() }
            return [pscustomobject]@{
                TenantID          = $s.TenantGuid
                UserPrincipalName = "admin@$($s.OrgDomain)"
                Organization      = $s.OrgDomain
                State             = 'Connected'
                IsEopSession      = $s.IsEopSession
            }
        }

        Mock Connect-ExchangeOnline {
            $s = Get-TestState
            $s.ConnectCalls++
            $s.LastConnectParams = @{
                Device                = ($PesterBoundParameters.ContainsKey('Device') -and [bool]$PesterBoundParameters['Device'])
                Organization          = if ($PesterBoundParameters.ContainsKey('Organization')) { $PesterBoundParameters['Organization'] } else { $null }
                AppId                 = if ($PesterBoundParameters.ContainsKey('AppId')) { $PesterBoundParameters['AppId'] } else { $null }
                CertificateThumbprint = if ($PesterBoundParameters.ContainsKey('CertificateThumbprint')) { $PesterBoundParameters['CertificateThumbprint'] } else { $null }
                CertificateFilePath   = if ($PesterBoundParameters.ContainsKey('CertificateFilePath')) { $PesterBoundParameters['CertificateFilePath'] } else { $null }
                HasCertPassword       = ($PesterBoundParameters.ContainsKey('CertificatePassword') -and $null -ne $PesterBoundParameters['CertificatePassword'])
            }
            if ($s.ThrowOnConnect) { throw $s.ThrowOnConnect }
            $s.Connected = $true
            $s.IsEopSession = $false
        }

        Mock Disconnect-ExchangeOnline {
            $s = Get-TestState
            $s.DisconnectCalls++
            $s.Connected = $false
        }

        Mock Get-OrganizationConfig {
            $s = Get-TestState
            if ($s.ThrowOnOrgConfig) { throw $s.ThrowOnOrgConfig }
            return [pscustomobject]@{
                Name                   = $s.OrgDomain
                DisplayName            = $s.OrgDisplayName
                OrganizationalUnitRoot = $s.OrgDomain
                OrganizationId         = "AUSP300A006.PROD.OUTLOOK.COM/Microsoft Exchange Hosted Organizations/$($s.OrgDomain)"
            }
        }

        Mock Get-AcceptedDomain {
            $s = Get-TestState
            return @($s.AcceptedDomains | ForEach-Object { [pscustomobject]@{ DomainName = $_; Default = ($_ -eq $s.OrgDomain) } })
        }

        Mock Get-OwaMailboxPolicy {
            $s = Get-TestState
            if ($s.ThrowOnPolicy) { throw $s.ThrowOnPolicy }
            return @($s.Policies)
        }

        Mock Invoke-WebRequest {
            $s = Get-TestState
            if ($s.ThrowOnWebRequest) { throw $s.ThrowOnWebRequest }
            return [pscustomobject]@{ StatusCode = 200; Content = $s.WebBaselineJson }
        }

        Mock Start-Process {
            $s = Get-TestState
            $s.StartProcessCalls++
        }
    }
}

Describe 'Static checks, help, encoding, and read-only enforcement' {
    It 'parses with zero syntax errors' {
        $tokens = $null; $errors = $null
        $null = [System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$tokens, [ref]$errors)
        $errors.Count | Should -Be 0
    }

    It 'is saved with a UTF-8 BOM' {
        $bytes = [System.IO.File]::ReadAllBytes($script:scriptPath)
        ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) | Should -BeTrue
    }

    It 'provides comment-based help with the wiki URL as the first .LINK' {
        $help = Get-Help -Name $script:scriptPath -Full
        $help.Synopsis | Should -Not -BeNullOrEmpty
        $help.Description | Should -Not -BeNullOrEmpty
        $links = @($help.relatedLinks.navigationLink | ForEach-Object { $_.uri } | Where-Object { $_ })
        $links.Count | Should -BeGreaterOrEqual 1
        $links[0] | Should -Be $script:wikiUrl
    }

    It 'documents every declared script parameter in comment-based help' {
        $tokens = $null; $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$tokens, [ref]$errors)
        $declared = @($ast.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath })
        $help = Get-Help -Name $script:scriptPath -Full
        $documented = @($help.parameters.parameter | ForEach-Object { $_.name })
        foreach ($p in $declared) {
            $documented | Should -Contain $p
        }
    }

    It 'never calls any state-changing Exchange Online cmdlets' {
        $tokens = $null; $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$tokens, [ref]$errors)
        $commands = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ })
        $mutatingExo = @($commands | Where-Object { $_ -match '^(Set|New|Remove|Enable|Disable)-(OwaMailboxPolicy|OrganizationConfig|AcceptedDomain|RemoteDomain|TransportRule|Hosted|Mailbox|DistributionGroup)' })
        $mutatingExo | Should -BeNullOrEmpty
    }
}

Describe 'Parameter validation' {
    BeforeEach {
        Initialize-TestState
        Register-DefaultMock
        $script:outDir = Join-Path -Path $TestDrive -ChildPath ([guid]::NewGuid().ToString())
    }

    It 'rejects -SkipConnection combined with -UseDeviceCode and writes zero files' {
        & $script:scriptPath -SkipConnection -UseDeviceCode -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 1
        (Test-Path -LiteralPath $script:outDir) | Should -BeFalse
    }

    It 'rejects -SkipConnection combined with -ClientId and writes zero files' {
        & $script:scriptPath -SkipConnection -ClientId '11111111-1111-1111-1111-111111111111' -TenantId 'contoso.onmicrosoft.com' -CertificateThumbprint 'AABBCC' -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 1
        (Test-Path -LiteralPath $script:outDir) | Should -BeFalse
    }

    It 'rejects -UseDeviceCode combined with -ClientId and writes zero files' {
        & $script:scriptPath -UseDeviceCode -ClientId '11111111-1111-1111-1111-111111111111' -TenantId 'contoso.onmicrosoft.com' -CertificateThumbprint 'AABBCC' -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 1
        (Test-Path -LiteralPath $script:outDir) | Should -BeFalse
    }

    It 'rejects certificate auth without -TenantId' {
        & $script:scriptPath -ClientId '11111111-1111-1111-1111-111111111111' -CertificateThumbprint 'AABBCC' -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 1
        (Test-Path -LiteralPath $script:outDir) | Should -BeFalse
    }

    It 'rejects certificate auth with both thumbprint and file path' {
        $certFile = Join-Path -Path $TestDrive -ChildPath 'dummy.pfx'
        Set-Content -LiteralPath $certFile -Value 'dummy'
        & $script:scriptPath -ClientId '11111111-1111-1111-1111-111111111111' -TenantId 'contoso.onmicrosoft.com' -CertificateThumbprint 'AABBCC' -CertificateFilePath $certFile -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 1
        (Test-Path -LiteralPath $script:outDir) | Should -BeFalse
    }

    It 'rejects non-existent -CertificateFilePath' {
        $missingFile = Join-Path -Path $TestDrive -ChildPath 'does-not-exist.pfx'
        & $script:scriptPath -ClientId '11111111-1111-1111-1111-111111111111' -TenantId 'contoso.onmicrosoft.com' -CertificateFilePath $missingFile -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 1
        (Test-Path -LiteralPath $script:outDir) | Should -BeFalse
    }
}

Describe 'Module, connection, session ownership, and tenant safety' {
    BeforeEach {
        Initialize-TestState
        Register-DefaultMock
        $script:outDir = Join-Path -Path $TestDrive -ChildPath ([guid]::NewGuid().ToString())
    }

    It 'exits 1 and writes zero files when ExchangeOnlineManagement module is missing' {
        $s = Get-TestState
        $s.ModuleLoaded = $false
        $s.ModuleAvailable = $false

        & $script:scriptPath -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 1
        (Test-Path -LiteralPath $script:outDir) | Should -BeFalse
    }

    It 'exits 1 and does not connect when -SkipConnection is set and no active session exists' {
        $s = Get-TestState
        $s.Connected = $false

        & $script:scriptPath -SkipConnection -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 1
        $s.ConnectCalls | Should -Be 0
        (Test-Path -LiteralPath $script:outDir) | Should -BeFalse
    }

    It 'reuses an existing session and does NOT disconnect it on exit' {
        $s = Get-TestState
        $s.Connected = $true

        $res = & $script:scriptPath -OutputPath $script:outDir -NoBrowser -PassThru
        $LASTEXITCODE | Should -Be 0
        $s.ConnectCalls | Should -Be 0
        $s.DisconnectCalls | Should -Be 0
        $res.Compliant | Should -BeTrue
    }

    It 'connects interactively when no session exists and disconnects in finally' {
        $s = Get-TestState
        $s.Connected = $false

        & $script:scriptPath -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 0
        $s.ConnectCalls | Should -Be 1
        $s.DisconnectCalls | Should -Be 1
    }

    It 'ignores an EOP-only session and opens a real Exchange Online session' {
        $s = Get-TestState
        $s.Connected = $true
        $s.IsEopSession = $true

        & $script:scriptPath -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 0
        $s.ConnectCalls | Should -Be 1
        $s.DisconnectCalls | Should -Be 1
    }

    It 'supports -UseDeviceCode (alias -Device) and disconnects in finally' {
        $s = Get-TestState
        $s.Connected = $false

        & $script:scriptPath -Device -TenantId 'contoso.onmicrosoft.com' -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 0
        $s.ConnectCalls | Should -Be 1
        $s.LastConnectParams.Device | Should -BeTrue
        $s.LastConnectParams.Organization | Should -Be 'contoso.onmicrosoft.com'
        $s.DisconnectCalls | Should -Be 1
    }

    It 'supports app-only certificate file auth and disconnects in finally' {
        $s = Get-TestState
        $s.Connected = $false
        $certFile = Join-Path -Path $TestDrive -ChildPath 'exo.pfx'
        Set-Content -LiteralPath $certFile -Value 'dummy'
        $secPass = [System.Security.SecureString]::new()
        foreach ($ch in 'test-only-not-real'.ToCharArray()) { $secPass.AppendChar($ch) }
        $secPass.MakeReadOnly()

        & $script:scriptPath -AppId '11111111-1111-1111-1111-111111111111' -Organization 'contoso.onmicrosoft.com' -CertificateFilePath $certFile -CertificatePassword $secPass -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 0
        $s.ConnectCalls | Should -Be 1
        $s.LastConnectParams.AppId | Should -Be '11111111-1111-1111-1111-111111111111'
        $s.LastConnectParams.Organization | Should -Be 'contoso.onmicrosoft.com'
        $s.LastConnectParams.HasCertPassword | Should -BeTrue
        $s.DisconnectCalls | Should -Be 1
    }

    It 'verifies -TenantId against accepted domains and tenant GUID' {
        & $script:scriptPath -TenantId 'CONTOSO.COM' -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 0

        $outDir2 = Join-Path -Path $TestDrive -ChildPath ([guid]::NewGuid().ToString())
        & $script:scriptPath -TenantId '3e4b724c-4b60-45e6-a45f-3ee6d15c485b' -OutputPath $outDir2 -NoBrowser
        $LASTEXITCODE | Should -Be 0
    }

    It 'exits 1, writes zero files (even with -DetailedLogging), and preserves existing session on tenant mismatch' {
        $s = Get-TestState
        $s.Connected = $true

        & $script:scriptPath -TenantId 'wrongtenant.onmicrosoft.com' -ExportToCSV -ExportJson -DetailedLogging -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 1
        $s.DisconnectCalls | Should -Be 0
        (Test-Path -LiteralPath $script:outDir) | Should -BeFalse
    }

    It 'disconnects owned session and writes zero files on tenant mismatch' {
        $s = Get-TestState
        $s.Connected = $false

        & $script:scriptPath -TenantId 'wrongtenant.onmicrosoft.com' -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 1
        $s.ConnectCalls | Should -Be 1
        $s.DisconnectCalls | Should -Be 1
        (Test-Path -LiteralPath $script:outDir) | Should -BeFalse
    }

    It 'exits 1 and writes zero files when Get-OwaMailboxPolicy throws Access Denied' {
        $s = Get-TestState
        $s.ThrowOnPolicy = 'Access Denied: user does not have permission'

        & $script:scriptPath -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 1
        (Test-Path -LiteralPath $script:outDir) | Should -BeFalse
    }

    It 'exits 1 and writes zero files when Get-OwaMailboxPolicy returns empty' {
        $s = Get-TestState
        $s.Policies = @()

        & $script:scriptPath -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 1
        (Test-Path -LiteralPath $script:outDir) | Should -BeFalse
    }
}

Describe 'ASD OWA compliance evaluation and baseline loading' {
    BeforeEach {
        Initialize-TestState
        Register-DefaultMock
        $script:outDir = Join-Path -Path $TestDrive -ChildPath ([guid]::NewGuid().ToString())
    }

    It 'scores a fully compliant OwaMailboxPolicy-Default as 100% (23 PASS, 1 IGNORED) and exits 0' {
        $res = & $script:scriptPath -OutputPath $script:outDir -NoBrowser -FailOnNonCompliant -FailOnDegraded -PassThru
        $LASTEXITCODE | Should -Be 0
        $res.Degraded | Should -BeFalse
        $res.TotalChecks | Should -Be 24
        $res.PassedChecks | Should -Be 23
        $res.InformationalChecks | Should -Be 1
        $res.FailedChecks | Should -Be 0
        $res.CompliancePercentage | Should -Be 100
        $res.Compliant | Should -BeTrue
    }

    It 'detects non-compliant settings and exits 2 with -FailOnNonCompliant' {
        $s = Get-TestState
        $p = Get-CompliantPolicyFixture
        $p.JournalEnabled = $true
        $p.PlacesEnabled = $true
        $p.InterestingCalendarsEnabled = $true
        $p.DirectFileAccessOnPublicComputersEnabled = $true
        $s.Policies = @($p)

        $res = & $script:scriptPath -OutputPath $script:outDir -NoBrowser -FailOnNonCompliant -PassThru
        $LASTEXITCODE | Should -Be 2
        $res.TotalChecks | Should -Be 24
        $res.PassedChecks | Should -Be 19
        $res.InformationalChecks | Should -Be 1
        $res.FailedChecks | Should -Be 4
        $res.CompliancePercentage | Should -Be 83.33
        $res.Compliant | Should -BeFalse

        $failedNames = @($res.CheckResults | Where-Object { $_.Status -eq 'FAIL' } | ForEach-Object { $_.Setting })
        $failedNames | Should -Contain 'JournalEnabled'
        $failedNames | Should -Contain 'PlacesEnabled'
        $failedNames | Should -Contain 'InterestingCalendarsEnabled'
        $failedNames | Should -Contain 'DirectFileAccessOnPublicComputersEnabled'
    }

    It 'marks a missing tenant policy property as N/A rather than FAIL' {
        $s = Get-TestState
        $s.WebBaselineJson = '{ "OwaMailboxPolicy-Default": { "JournalEnabled": false, "NonExistentExoProperty": true } }'

        $res = & $script:scriptPath -OutputPath $script:outDir -NoBrowser -PassThru
        $LASTEXITCODE | Should -Be 0
        $naCheck = $res.CheckResults | Where-Object { $_.Setting -eq 'NonExistentExoProperty' }
        $naCheck.Status | Should -Be 'N/A'
        $naCheck.Compliant | Should -BeTrue
        $res.Compliant | Should -BeTrue
    }

    It 'supports comma-separated -IgnoreSettings and empty -IgnoreSettings' {
        $s = Get-TestState
        $p = Get-CompliantPolicyFixture
        $p.WeatherEnabled = $false
        $p.ChangePasswordEnabled = $false
        $s.Policies = @($p)

        $res1 = & $script:scriptPath -IgnoreSettings 'ChangePasswordEnabled,WeatherEnabled' -OutputPath $script:outDir -NoBrowser -PassThru
        $LASTEXITCODE | Should -Be 0
        $res1.InformationalChecks | Should -Be 2
        $res1.FailedChecks | Should -Be 0

        $outDir2 = Join-Path -Path $TestDrive -ChildPath ([guid]::NewGuid().ToString())
        $res2 = & $script:scriptPath -IgnoreSettings @() -OutputPath $outDir2 -NoBrowser -PassThru
        $LASTEXITCODE | Should -Be 0
        $res2.InformationalChecks | Should -Be 0
        $res2.FailedChecks | Should -Be 2
    }

    It 'resolves property aliases, offline value synonyms, and null requirements' {
        $s = Get-TestState
        $s.WebBaselineJson = '{ "OwaMailboxPolicy-Default": { "JournalingEnabled": false, "OfflineAccessEnabled": "Always", "WeatherEnabled": null } }'

        $res = & $script:scriptPath -OutputPath $script:outDir -NoBrowser -PassThru
        $LASTEXITCODE | Should -Be 0
        $res.TotalChecks | Should -Be 3
        $res.PassedChecks | Should -Be 3
        $res.FailedChecks | Should -Be 0
    }

    It 'evaluates multiple policies in baseline and flags a missing baseline policy as FAIL' {
        $s = Get-TestState
        $custom = Get-CompliantPolicyFixture -Name 'OwaMailboxPolicy-Custom'
        $custom.ActiveSyncIntegrationEnabled = $true
        $s.Policies = @((Get-CompliantPolicyFixture), $custom)
        $s.WebBaselineJson = '{ "OwaMailboxPolicy-Default": { "JournalEnabled": false }, "OwaMailboxPolicy-Custom": { "ActiveSyncIntegrationEnabled": false }, "OwaMailboxPolicy-Missing": { "JournalEnabled": false } }'

        $res = & $script:scriptPath -OutputPath $script:outDir -NoBrowser -PassThru
        $LASTEXITCODE | Should -Be 0
        $res.PoliciesChecked | Should -Be 3
        $res.TotalChecks | Should -Be 3
        $res.PassedChecks | Should -Be 1
        $res.FailedChecks | Should -Be 2
    }

    It 'evaluates extra custom tenant policies against Default baseline when -IncludeAllPolicies is set' {
        $s = Get-TestState
        $extra = Get-CompliantPolicyFixture -Name 'OwaMailboxPolicy-Execs'
        $extra.JournalEnabled = $true
        $s.Policies = @((Get-CompliantPolicyFixture), $extra)

        $res = & $script:scriptPath -IncludeAllPolicies -OutputPath $script:outDir -NoBrowser -PassThru
        $LASTEXITCODE | Should -Be 0
        $res.PoliciesChecked | Should -Be 2
        $res.TotalChecks | Should -Be 48
        $res.FailedChecks | Should -Be 1
    }

    It 'falls back to built-in ASD Blueprint defaults and marks Degraded when baseline download fails' {
        $s = Get-TestState
        $s.ThrowOnWebRequest = 'Network unreachable'
        $p = Get-CompliantPolicyFixture
        $p.JournalEnabled = $true
        $s.Policies = @($p)

        $res = & $script:scriptPath -OutputPath $script:outDir -NoBrowser -FailOnDegraded -PassThru
        $LASTEXITCODE | Should -Be 2
        $res.Degraded | Should -BeTrue
        $res.DegradedReasons.Count | Should -BeGreaterOrEqual 1
        $res.FailedChecks | Should -Be 1
    }

    It 'loads a single-element JSON array baseline cleanly without degrading' {
        $customBaselinePath = Join-Path -Path $TestDrive -ChildPath 'wrapped-owamail.json'
        '[{ "OwaMailboxPolicy-Default": { "JournalEnabled": false, "OfflineEnabledWeb": true } }]' | Set-Content -LiteralPath $customBaselinePath -Encoding UTF8

        $res = & $script:scriptPath -BaselinePath $customBaselinePath -OutputPath $script:outDir -NoBrowser -PassThru
        $LASTEXITCODE | Should -Be 0
        $res.Degraded | Should -BeFalse
        $res.PassedChecks | Should -Be 2
    }
}

Describe 'Outputs, HTML XSS encoding, CSV, JSON, logging, and -NoBrowser' {
    BeforeEach {
        Initialize-TestState
        Register-DefaultMock
        $script:outDir = Join-Path -Path $TestDrive -ChildPath ([guid]::NewGuid().ToString())
    }

    It 'HTML-encodes untrusted tenant and policy strings to prevent XSS' {
        $s = Get-TestState
        $s.OrgDisplayName = 'Contoso <script>alert("xss")</script> & Co'
        $evilName = 'Owa<img src=x onerror=alert(1)>'
        $s.Policies = @(Get-CompliantPolicyFixture -Name $evilName)
        $s.WebBaselineJson = (@{ $evilName = @{ JournalEnabled = $false } } | ConvertTo-Json -Depth 4)

        $res = & $script:scriptPath -OutputPath $script:outDir -NoBrowser -PassThru
        $LASTEXITCODE | Should -Be 0
        $html = Get-Content -LiteralPath $res.HtmlReportPath -Raw
        $html | Should -Not -Match '<script>'
        $html | Should -Not -Match '<img src=x'
        $html | Should -BeLike '*&lt;script&gt;alert(&quot;xss&quot;)&lt;/script&gt;*'
        $html | Should -BeLike '*&lt;img src=x onerror=alert(1)&gt;*'
    }

    It 'exports CSV with exact backward-compatible 5 columns, JSON, and detailed log' {
        $res = & $script:scriptPath -ExportToCSV -ExportJson -DetailedLogging -OutputPath $script:outDir -NoBrowser -PassThru
        $LASTEXITCODE | Should -Be 0
        (Test-Path -LiteralPath $res.HtmlReportPath) | Should -BeTrue
        (Test-Path -LiteralPath $res.CsvReportPath) | Should -BeTrue
        (Test-Path -LiteralPath $res.JsonReportPath) | Should -BeTrue
        (Test-Path -LiteralPath $res.LogPath) | Should -BeTrue

        $csv = @(Import-Csv -LiteralPath $res.CsvReportPath)
        $csv.Count | Should -Be 24
        $cols = @($csv[0].PSObject.Properties.Name)
        ($cols -join ',') | Should -Be 'Policy,Setting,CurrentValue,RequiredValue,Status'

        $json = Get-Content -LiteralPath $res.JsonReportPath -Raw | ConvertFrom-Json
        $json.Summary.TotalChecks | Should -Be 24
        $json.Summary.Status | Should -Be 'COMPLIANT'
        $json.Tenant.TenantId | Should -Be '3e4b724c-4b60-45e6-a45f-3ee6d15c485b'
    }

    It 'does not launch browser when -NoBrowser is specified' {
        $s = Get-TestState
        & $script:scriptPath -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 0
        $s.StartProcessCalls | Should -Be 0
    }

    It 'auto-skips browser on headless Linux even without -NoBrowser' -Skip:(-not (Test-Path -Path 'Variable:\IsLinux') -or -not $IsLinux) {
        $s = Get-TestState
        $oldDisplay = $env:DISPLAY
        $oldWayland = $env:WAYLAND_DISPLAY
        try {
            $env:DISPLAY = $null
            $env:WAYLAND_DISPLAY = $null
            & $script:scriptPath -OutputPath $script:outDir
            $LASTEXITCODE | Should -Be 0
            $s.StartProcessCalls | Should -Be 0
        }
        finally {
            $env:DISPLAY = $oldDisplay
            $env:WAYLAND_DISPLAY = $oldWayland
        }
    }

    It 'resolves a relative -OutputPath and honours explicit -HTMLPath' {
        $relBase = Join-Path -Path $TestDrive -ChildPath 'relbase'
        $null = New-Item -Path $relBase -ItemType Directory -Force
        Push-Location -LiteralPath $relBase
        try {
            & $script:scriptPath -OutputPath './out' -HTMLPath './custom/owa.html' -NoBrowser
            $LASTEXITCODE | Should -Be 0
            (Test-Path -LiteralPath (Join-Path -Path $relBase -ChildPath 'custom/owa.html')) | Should -BeTrue
        }
        finally {
            Pop-Location
        }
    }

    It 'emits no pipeline objects unless -PassThru is specified' {
        $output = & $script:scriptPath -OutputPath $script:outDir -NoBrowser
        $LASTEXITCODE | Should -Be 0
        $output | Should -BeNullOrEmpty
    }
}
