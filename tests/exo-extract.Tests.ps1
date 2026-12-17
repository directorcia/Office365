#requires -Version 5.1
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline Pester 5 tests for Analysis/Exchange/exo-extract.ps1.
.DESCRIPTION
    Every Exchange Online cmdlet is mocked, so the tests need no tenant, network or signed-in
    session. The ExchangeOnlineManagement module must be installed because the script declares
    #Requires -Modules ExchangeOnlineManagement; the tests are skipped when it is not.
.EXAMPLE
    Invoke-Pester -Path ./tests/exo-extract.Tests.ps1
#>

BeforeDiscovery {
    $script:exoModuleMissing = $null -eq (Get-Module -ListAvailable -Name ExchangeOnlineManagement)
}

BeforeAll {
    $script:scriptPath = Join-Path -Path (Join-Path -Path (Join-Path -Path (Split-Path -Parent $PSScriptRoot) -ChildPath 'Analysis') -ChildPath 'Exchange') -ChildPath 'exo-extract.ps1'
    $script:tenantId = '11111111-2222-3333-4444-555555555555'
    $script:wikiUrl = 'https://github.com/directorcia/Office365/wiki/Extract-Exchange-Online-information'
    Import-Module ExchangeOnlineManagement -ErrorAction SilentlyContinue

    # Exchange Online REST cmdlets only exist after Connect-ExchangeOnline, so define inert
    # stand-ins that Pester can mock. Each takes the parameters the script passes.
    $restCmdlets = @(
        'Get-OrganizationConfig', 'Get-Mailbox', 'Get-MailboxPermission', 'Get-TransportRule', 'Get-RetentionPolicy',
        'Get-RetentionPolicyTag', 'Get-MobileDeviceMailboxPolicy', 'Get-InboundConnector', 'Get-OutboundConnector',
        'Get-AcceptedDomain', 'Get-RemoteDomain', 'Get-JournalRule', 'Get-HostedContentFilterPolicy', 'Get-MalwareFilterPolicy',
        'Get-SafeLinksPolicy', 'Get-SafeAttachmentPolicy', 'Get-SharingPolicy', 'Get-EmailAddressPolicy', 'Get-OwaMailboxPolicy',
        'Get-AntiPhishPolicy', 'Get-AtpPolicyForO365', 'Get-DistributionGroup', 'Get-DistributionGroupMember', 'Get-UnifiedGroup',
        'Get-UnifiedGroupLinks', 'Get-DkimSigningConfig', 'Get-HostedConnectionFilterPolicy', 'Get-HostedOutboundSpamFilterPolicy',
        'Get-AdminAuditLogConfig', 'Get-TransportConfig', 'Get-IRMConfiguration', 'Get-CASMailbox', 'Get-RoleGroup', 'Get-RoleGroupMember',
        'Get-HostedContentFilterRule', 'Get-MalwareFilterRule', 'Get-AntiPhishRule', 'Get-EOPProtectionPolicyRule', 'Get-SafeLinksRule',
        'Get-SafeAttachmentRule', 'Get-ATPProtectionPolicyRule', 'Get-ATPBuiltInProtectionRule'
    )
    $stub = { [CmdletBinding()] param($Identity, $ResultSize, $LinkType) $null = $Identity, $ResultSize, $LinkType }
    foreach ($name in $restCmdlets) {
        Set-Item -Path ('Function:\global:' + $name) -Value $stub
    }
    $moduleStubs = @{
        'Get-ConnectionInformation' = { [CmdletBinding()] param($ConnectionId) $null = $ConnectionId }
        'Connect-ExchangeOnline'    = { [CmdletBinding()] param($AppId, $Organization, $CertificateThumbprint, $CertificateFilePath, [securestring]$CertificatePassword, [switch]$Device, [pscredential]$Credential, $ShowBanner) $null = $AppId, $Organization, $CertificateThumbprint, $CertificateFilePath, $CertificatePassword, $Device, $Credential, $ShowBanner }
    }
    foreach ($name in $moduleStubs.Keys) {
        if (-not (Get-Command -Name $name -ErrorAction SilentlyContinue)) {
            Set-Item -Path ('Function:\global:' + $name) -Value $moduleStubs[$name]
        }
    }

    function ConvertTo-DeserializedEnum {
        # Mimics Exchange Online deserialized enums (for example RootPublicFolderMailbox.Type):
        # a number tagged Deserialized.System.Enum with a Value script property.
        param([byte]$Number, [string]$Name)
        $value = [psobject]$Number
        if ($value.PSObject.TypeNames -notcontains 'Deserialized.System.Enum') { $value.PSObject.TypeNames.Insert(0, 'Deserialized.System.Enum') }
        # ExchangeOnlineManagement's type data already adds a Value script property to this type name.
        if ($null -eq $value.PSObject.Properties['Value']) { $value | Add-Member -MemberType ScriptProperty -Name Value -Value ([scriptblock]::Create("'$Name'")) }
        return $value
    }

    function Get-MockConnection {
        param([string]$Organization = 'contoso.onmicrosoft.com', [string]$Upn = 'admin@contoso.com', [bool]$Certificate = $false, [string]$AppId = 'fb78d390-0c51-40cd-8e17-fdbfab77341b')
        return [pscustomobject]@{
            State = 'Connected'; Name = 'ExchangeOnline_1'; Organization = $Organization; DelegatedOrganization = $null
            TenantID = $script:tenantId; UserPrincipalName = $Upn; AppId = $AppId; CertificateAuthentication = $Certificate
            IsEopSession = $false; TokenStatus = 'Active'
        }
    }

    function Get-ExportFile {
        param([string]$Suffix)
        $pattern = 'exo_summary_*' + $Suffix + '.json'
        $files = @(Get-ChildItem -LiteralPath $script:tempDir -Filter $pattern -ErrorAction SilentlyContinue | Where-Object {
                if ($Suffix -eq '') { $_.Name -notmatch '_compact|_ultra-compact' } elseif ($Suffix -eq '_compact') { $_.Name -notmatch 'ultra' } else { $true }
            })
        if ($files.Count -eq 0) { return $null }
        return (Get-Content -LiteralPath $files[0].FullName -Raw | ConvertFrom-Json)
    }

    function Invoke-Extract {
        param([hashtable]$Parameters = @{}, [string]$TenantDomain = 'contoso.onmicrosoft.com')
        $p = @{ TenantDomain = $TenantDomain; OutputFolder = $script:tempDir; SkipConnection = $true; WarningAction = 'SilentlyContinue' }
        foreach ($key in $Parameters.Keys) {
            if ($null -eq $Parameters[$key]) { $p.Remove($key) } else { $p[$key] = $Parameters[$key] }
        }
        $global:LASTEXITCODE = 0
        $output = & $script:scriptPath @p *>&1 | Out-String -Width 400
        return [pscustomobject]@{
            ExitCode = $global:LASTEXITCODE
            Output   = $output
            Full     = (Get-ExportFile -Suffix '')
            Compact  = (Get-ExportFile -Suffix '_compact')
            Ultra    = (Get-ExportFile -Suffix '_ultra-compact')
        }
    }
}

Describe 'exo-extract.ps1' -Skip:$script:exoModuleMissing {
    BeforeEach {
        $script:tempDir = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ('exo-extract-tests-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:tempDir -Force | Out-Null
        # Mock bodies run inside the script under test, where $script: means the script's own
        # scope, so shared mock state lives in this hashtable (found through the caller scopes).
        $exoMock = @{ connected = $true; connection = (Get-MockConnection); domains = @('contoso.onmicrosoft.com', 'contoso.com'); remoteCalls = 0 }

        Mock Start-Sleep {}
        Mock Get-ConnectionInformation { if ($exoMock.connected) { $exoMock.connection } }
        Mock Connect-ExchangeOnline { $exoMock.connected = $true }
        Mock Get-OrganizationConfig {
            [pscustomobject]@{
                Name = 'contoso.onmicrosoft.com'; DisplayName = 'Contoso'; IsDehydrated = $false; PublicFoldersEnabled = 'Local'
                OAuth2ClientProfileEnabled = $true; DefaultAuthenticationPolicy = 'Block Basic Auth'; AuditDisabled = $false
                RootPublicFolderMailbox = [pscustomobject]@{ IsValid = $false; Type = (ConvertTo-DeserializedEnum -Number 1 -Name 'Unknown') }
            }
        }
        Mock Get-AcceptedDomain {
            foreach ($d in $exoMock.domains) { [pscustomobject]@{ Name = $d; DomainName = $d; DomainType = 'Authoritative'; Default = ($d -notlike '*.onmicrosoft.com'); InitialDomain = ($d -like '*.onmicrosoft.com') } }
        }
        Mock Get-Mailbox {
            [pscustomobject]@{ Guid = [guid]'aaaaaaaa-0000-0000-0000-000000000001'; Identity = 'Alice'; DisplayName = 'Alice'; PrimarySmtpAddress = 'alice@contoso.com'; UserPrincipalName = 'alice@contoso.com'; RecipientTypeDetails = 'UserMailbox'; ForwardingSmtpAddress = 'smtp:alice@fabrikam.com'; DeliverToMailboxAndForward = $true; AuditEnabled = $true; LitigationHoldEnabled = $false; Languages = @([System.Globalization.CultureInfo]::GetCultureInfo('en-AU')) }
            [pscustomobject]@{ Guid = [guid]'aaaaaaaa-0000-0000-0000-000000000002'; Identity = 'Shared'; DisplayName = 'Shared'; PrimarySmtpAddress = 'shared@contoso.com'; UserPrincipalName = 'shared@contoso.com'; RecipientTypeDetails = 'SharedMailbox'; ForwardingSmtpAddress = $null; DeliverToMailboxAndForward = $false; AuditEnabled = $true; LitigationHoldEnabled = $true; Languages = @() }
        }
        Mock Get-MailboxPermission { [pscustomobject]@{ Identity = [string]$Identity; User = 'NT AUTHORITY\SELF'; AccessRights = @('FullAccess'); IsInherited = $false; Deny = $false } }
        Mock Get-TransportRule { [pscustomobject]@{ Name = 'Block exe'; State = 'Enabled'; Priority = 0; Mode = 'Enforce' } }
        Mock Get-RetentionPolicy { [pscustomobject]@{ Name = 'Default MRM Policy'; IsDefault = $true } }
        Mock Get-RetentionPolicyTag { [pscustomobject]@{ Name = 'Deleted Items'; Type = 'DeletedItems'; RetentionEnabled = $true } }
        Mock Get-MobileDeviceMailboxPolicy { [pscustomobject]@{ Name = 'Default'; IsDefault = $true; PasswordEnabled = $false } }
        Mock Get-InboundConnector {}
        Mock Get-OutboundConnector {}
        Mock Get-RemoteDomain { [pscustomobject]@{ Name = 'Default'; DomainName = '*'; AutoForwardEnabled = $true } }
        Mock Get-JournalRule {}
        Mock Get-HostedContentFilterPolicy {
            [pscustomobject]@{ Name = 'Default'; IsDefault = $true; SpamAction = 'MoveToJmf'; SpamQuarantineTag = 'DefaultFullAccessPolicy' }
            [pscustomobject]@{ Name = 'Custom Spam'; IsDefault = $false; SpamAction = 'Quarantine'; SpamQuarantineTag = 'AdminOnlyAccessPolicy' }
        }
        Mock Get-HostedContentFilterRule { [pscustomobject]@{ Name = 'Custom Spam'; State = 'Enabled'; HostedContentFilterPolicy = 'Custom Spam' } }
        Mock Get-MalwareFilterPolicy { [pscustomobject]@{ Name = 'Default'; IsDefault = $true; EnableFileFilter = $true; FileTypes = @('exe', 'js') } }
        Mock Get-MalwareFilterRule {}
        Mock Get-SafeLinksPolicy {
            [pscustomobject]@{ Name = 'Built-In Protection Policy'; IsBuiltInProtection = $true; EnableSafeLinksForEmail = $true; EnableForInternalSenders = $false }
            [pscustomobject]@{ Name = 'SL Custom'; IsBuiltInProtection = $false; EnableSafeLinksForEmail = $true; EnableForInternalSenders = $true }
            [pscustomobject]@{ Name = 'SL Orphan'; IsBuiltInProtection = $false; EnableSafeLinksForEmail = $true; EnableForInternalSenders = $true }
        }
        Mock Get-SafeLinksRule { [pscustomobject]@{ Name = 'SL Custom'; State = 'Disabled'; SafeLinksPolicy = 'SL Custom' } }
        Mock Get-SafeAttachmentPolicy { [pscustomobject]@{ Name = 'SA Custom'; Enable = $true; Action = 'Block'; RedirectAddress = 'soc@contoso.com'; IsDefault = $false; IsBuiltInProtection = $false } }
        Mock Get-SafeAttachmentRule {}
        Mock Get-ATPProtectionPolicyRule { [pscustomobject]@{ Name = 'Standard Preset Security Policy'; State = 'Enabled'; SafeAttachmentPolicy = 'SA Custom'; SafeLinksPolicy = 'Standard SL' } }
        Mock Get-ATPBuiltInProtectionRule { [pscustomobject]@{ Name = 'ATP Built-In Protection Rule'; SafeLinksPolicy = 'Built-In Protection Policy' } }
        Mock Get-EOPProtectionPolicyRule {}
        Mock Get-SharingPolicy { [pscustomobject]@{ Name = 'Default Sharing Policy'; Default = $true; Enabled = $true; Domains = @('*:CalendarSharingFreeBusySimple') } }
        Mock Get-EmailAddressPolicy { [pscustomobject]@{ Name = 'Default Policy'; Priority = 'Lowest' } }
        Mock Get-OwaMailboxPolicy { [pscustomobject]@{ Name = 'OwaMailboxPolicy-Default'; IsDefault = $true } }
        Mock Get-AntiPhishPolicy { [pscustomobject]@{ Name = 'Office365 AntiPhish Default'; IsDefault = $true; Enabled = $true; EnableSpoofIntelligence = $true } }
        Mock Get-AntiPhishRule {}
        Mock Get-AtpPolicyForO365 { [pscustomobject]@{ Name = 'Default'; EnableATPForSPOTeamsODB = $true; EnableSafeDocs = $true } }
        Mock Get-DistributionGroup { [pscustomobject]@{ Guid = [guid]'bbbbbbbb-0000-0000-0000-000000000001'; Identity = 'Sales'; DisplayName = 'Sales'; PrimarySmtpAddress = 'sales@contoso.com' } }
        Mock Get-DistributionGroupMember { [pscustomobject]@{ DisplayName = 'Alice'; PrimarySmtpAddress = 'alice@contoso.com' } }
        Mock Get-UnifiedGroup { [pscustomobject]@{ Guid = [guid]'cccccccc-0000-0000-0000-000000000001'; Identity = 'Team'; DisplayName = 'Team'; PrimarySmtpAddress = 'team@contoso.com'; AccessType = 'Private'; Language = [System.Globalization.CultureInfo]::GetCultureInfo('en-US') } }
        Mock Get-UnifiedGroupLinks { [pscustomobject]@{ DisplayName = 'Alice'; PrimarySmtpAddress = 'alice@contoso.com' } }
        Mock Get-DkimSigningConfig { [pscustomobject]@{ Domain = 'contoso.com'; Enabled = $true; Status = 'Valid'; Selector1KeySize = 2048; Selector2KeySize = 2048 } }
        Mock Get-HostedConnectionFilterPolicy { [pscustomobject]@{ Name = 'Default'; IPAllowList = @(); IPBlockList = @(); EnableSafeList = $false } }
        Mock Get-HostedOutboundSpamFilterPolicy { [pscustomobject]@{ Name = 'Default'; IsDefault = $true; AutoForwardingMode = 'Automatic' } }
        Mock Get-AdminAuditLogConfig { [pscustomobject]@{ AdminAuditLogEnabled = $true; UnifiedAuditLogIngestionEnabled = $true } }
        Mock Get-TransportConfig { [pscustomobject]@{ SmtpClientAuthenticationDisabled = $true; MaxSendSize = '35 MB' } }
        Mock Get-IRMConfiguration { [pscustomobject]@{ AzureRMSLicensingEnabled = $true } }
        Mock Get-CASMailbox { [pscustomobject]@{ DisplayName = 'Alice'; PopEnabled = $false; ImapEnabled = $false; SmtpClientAuthenticationDisabled = $null } }
        Mock Get-RoleGroup {
            [pscustomobject]@{ Guid = [guid]'dddddddd-0000-0000-0000-000000000001'; Identity = 'Organization Management'; Name = 'Organization Management' }
            [pscustomobject]@{ Guid = [guid]'dddddddd-0000-0000-0000-000000000002'; Identity = 'Security Reader'; Name = 'Security Reader' }
        }
        Mock Get-RoleGroupMember { [pscustomobject]@{ Name = 'admin'; DisplayName = 'Admin'; RecipientTypeDetails = 'UserMailbox' } }
    }

    AfterEach {
        if ($script:tempDir -and (Test-Path -LiteralPath $script:tempDir)) { Remove-Item -LiteralPath $script:tempDir -Recurse -Force }
    }

    Context 'happy path' {
        It 'collects every category, writes all three files and exits 0' {
            $r = Invoke-Extract -Parameters @{ Compact = $true }
            $r.ExitCode | Should -Be 0
            $r.Full | Should -Not -BeNullOrEmpty
            $r.Compact | Should -Not -BeNullOrEmpty
            $r.Ultra | Should -Not -BeNullOrEmpty
            $r.Output | Should -Match 'ALL CONFIGURATION CATEGORIES COLLECTED'
            @($r.Full.CategoryStatus.PSObject.Properties | Where-Object { $_.Value.Status -ne 'Succeeded' }).Count | Should -Be 0
            $r.Full.DataQuality.Complete | Should -BeTrue
            $r.Full.TenantVerification.Matched | Should -BeTrue
            $r.Full.TenantDomain | Should -Be 'contoso.onmicrosoft.com'
            $r.Full.ScriptVersion | Should -Be '1.3'
            $r.Compact.Metadata.TenantVerified | Should -BeTrue
            $r.Compact.Metadata.CategoryStatus.'Role groups'.Status | Should -Be 'Succeeded'
        }

        It 'keeps every legacy key of the full and compact summaries' {
            $r = Invoke-Extract
            foreach ($key in 'OrganizationConfig', 'Mailboxes', 'MailboxPermissions', 'TransportRules', 'AntiSpamPolicies', 'SafeLinksPolicies', 'DistributionGroups', 'UnifiedGroups', 'RoleGroups', 'ErrorCount', 'WarningCount', 'Timings', 'ExportMetadata', 'CollectionDate', 'CollectedBy', 'ScriptVersion') {
                $r.Full.PSObject.Properties.Name | Should -Contain $key
            }
            foreach ($key in 'Metadata', 'OrganizationConfig', 'MailboxesSummary', 'MailboxPermissionsSummary', 'AntiSpamPolicies', 'SafeAttachmentsPolicies', 'RoleGroupsSummary', 'Timings') {
                $r.Compact.PSObject.Properties.Name | Should -Contain $key
            }
            $r.Compact.OrganizationConfig.PSObject.Properties.Name | Should -Contain 'IsMultiGeo'
            $r.Full.RoleGroups[0].RoleGroup.Name | Should -Be 'Organization Management'
            $r.Full.DistributionGroups.Group.DisplayName | Should -Be 'Sales'
        }

        It 'writes a full summary that ConvertFrom-Json can read (no CultureInfo or case-duplicate keys)' {
            $r = Invoke-Extract
            $r.Full | Should -Not -BeNullOrEmpty
            $r.Full.OrganizationConfig.RootPublicFolderMailbox.Type | Should -BeOfType [string]
            $r.Full.OrganizationConfig.RootPublicFolderMailbox.Type | Should -Not -BeNullOrEmpty
            $r.Full.UnifiedGroups.Group.Language | Should -Be 'en-US'
            @($r.Full.Mailboxes)[0].Languages | Should -Be 'en-AU'
        }
    }

    Context 'tenant verification' {
        It 'refuses to export when -SkipConnection reuses a session for another tenant' {
            $r = Invoke-Extract -TenantDomain 'fabrikam.onmicrosoft.com'
            $r.ExitCode | Should -Be 1
            $r.Output | Should -Match 'Tenant mismatch'
            $r.Full | Should -BeNullOrEmpty
            Should -Invoke Get-Mailbox -Times 0 -Exactly
            @(Get-ChildItem -LiteralPath $script:tempDir).Count | Should -Be 0
        }

        It 'accepts any accepted domain or the tenant ID' {
            (Invoke-Extract -TenantDomain 'CONTOSO.com').ExitCode | Should -Be 0
            (Invoke-Extract -TenantDomain $script:tenantId).ExitCode | Should -Be 0
        }

        It 'exits 1 when -SkipConnection is used without a session' {
            $exoMock.connected = $false
            $r = Invoke-Extract
            $r.ExitCode | Should -Be 1
            $r.Output | Should -Match 'No active Exchange Online session'
            Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
        }

        It 'connects to the requested tenant when the existing session belongs to another one' {
            $exoMock.domains = @('fabrikam.onmicrosoft.com')
            Mock Connect-ExchangeOnline { $exoMock.domains = @('contoso.onmicrosoft.com', 'contoso.com') }
            $r = Invoke-Extract -Parameters @{ SkipConnection = $null; Device = $true }
            $r.ExitCode | Should -Be 0
            $r.Output | Should -Match 'existing Exchange Online session is for another tenant'
            Should -Invoke Connect-ExchangeOnline -Times 1 -Exactly -ParameterFilter { $Device -eq $true }
            $r.Full.ConnectionMethod | Should -Be 'DeviceCode'
            $r.Full.TenantVerification.Matched | Should -BeTrue
        }

        It 'exits 1 when the new sign-in still lands in the wrong tenant' {
            $exoMock.connected = $false
            Mock Connect-ExchangeOnline { $exoMock.connected = $true; $exoMock.domains = @('fabrikam.onmicrosoft.com') }
            $r = Invoke-Extract -Parameters @{ SkipConnection = $null; Device = $true }
            $r.ExitCode | Should -Be 1
            $r.Output | Should -Match 'Tenant mismatch after sign-in'
            Should -Invoke Connect-ExchangeOnline -Times 1 -Exactly -ParameterFilter { $Device -eq $true }
            Should -Invoke Get-Mailbox -Times 0 -Exactly
        }
    }

    Context 'sign-in options' {
        It 'signs in with app-only certificate file auth and passes -Organization' {
            $exoMock.connected = $false
            $pfx = Join-Path -Path $script:tempDir -ChildPath 'app.pfx'
            Set-Content -LiteralPath $pfx -Value 'x'
            $password = [securestring]::new()
            foreach ($ch in 'x'.ToCharArray()) { $password.AppendChar($ch) }
            $r = Invoke-Extract -Parameters @{ SkipConnection = $null; AppId = 'app-id'; CertificateFilePath = $pfx; CertificatePassword = $password }
            $r.ExitCode | Should -Be 0
            Should -Invoke Connect-ExchangeOnline -Times 1 -Exactly -ParameterFilter { $AppId -eq 'app-id' -and $Organization -eq 'contoso.onmicrosoft.com' -and $CertificateFilePath -eq $pfx -and $null -ne $CertificatePassword }
            $r.Full.ConnectionMethod | Should -Be 'CertificateFile'
        }

        It 'uses -CertificateThumbprint where Connect-ExchangeOnline supports it, and rejects it clearly elsewhere' {
            $exoMock.connected = $false
            $r = Invoke-Extract -Parameters @{ SkipConnection = $null; AppId = 'app-id'; CertificateThumbprint = 'ABCDEF' }
            if ((Get-Command -Name Connect-ExchangeOnline).Parameters.ContainsKey('CertificateThumbprint')) {
                $r.ExitCode | Should -Be 0
                Should -Invoke Connect-ExchangeOnline -Times 1 -Exactly -ParameterFilter { $AppId -eq 'app-id' -and $Organization -eq 'contoso.onmicrosoft.com' -and $CertificateThumbprint -eq 'ABCDEF' }
                $r.Full.ConnectionMethod | Should -Be 'CertificateThumbprint'
            } else {
                $r.ExitCode | Should -Be 1
                $r.Output | Should -Match 'CertificateFilePath'
                Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
            }
        }

        It 'rejects conflicting or incomplete sign-in parameters before connecting' -TestCases @(
            @{ Extra = @{ Device = $true; AppId = 'app-id'; CertificateThumbprint = 'ABC' }; Pattern = 'only one sign-in method' }
            @{ Extra = @{ AppId = 'app-id' }; Pattern = 'needs -CertificateThumbprint or -CertificateFilePath' }
            @{ Extra = @{ CertificateThumbprint = 'ABC' }; Pattern = 'needs -AppId' }
            @{ Extra = @{ AppId = 'app-id'; CertificateFilePath = '/nonexistent/app.pfx' }; Pattern = 'Certificate file not found' }
        ) {
            param($Extra, $Pattern)
            $exoMock.connected = $false
            $p = @{ SkipConnection = $null }
            foreach ($k in $Extra.Keys) { $p[$k] = $Extra[$k] }
            $r = Invoke-Extract -Parameters $p
            $r.ExitCode | Should -Be 1
            $r.Output | Should -Match $Pattern
            Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
        }
    }

    Context 'no silent truncation and a single mailbox fetch' {
        It 'passes -ResultSize Unlimited to every large collection and per-item lookup' {
            $null = Invoke-Extract
            foreach ($cmd in 'Get-Mailbox', 'Get-MailboxPermission', 'Get-DistributionGroup', 'Get-DistributionGroupMember', 'Get-UnifiedGroup', 'Get-UnifiedGroupLinks', 'Get-RoleGroup', 'Get-RoleGroupMember', 'Get-CASMailbox', 'Get-TransportRule') {
                Should -Invoke $cmd -ParameterFilter { $ResultSize -eq 'Unlimited' } -Times 1
                Should -Invoke $cmd -ParameterFilter { $ResultSize -ne 'Unlimited' } -Times 0 -Exactly
            }
        }

        It 'fetches mailboxes once and reuses them for permissions, looked up by Guid' {
            $r = Invoke-Extract
            Should -Invoke Get-Mailbox -Times 1 -Exactly
            Should -Invoke Get-MailboxPermission -Times 2 -Exactly
            Should -Invoke Get-MailboxPermission -Times 1 -Exactly -ParameterFilter { $Identity -eq 'aaaaaaaa-0000-0000-0000-000000000001' }
            Should -Invoke Get-RoleGroupMember -Times 1 -Exactly -ParameterFilter { $Identity -eq 'dddddddd-0000-0000-0000-000000000002' }
            $r.Full.CategoryStatus.'Mailbox permissions'.Count | Should -Be 2
        }
    }

    Context 'errors, retries and exit codes' {
        It 'turns a non-terminating error in a critical category into Failed and exit 1' {
            Mock Get-TransportRule { Write-Error -Message 'Access denied to transport rules' }
            $r = Invoke-Extract
            $r.ExitCode | Should -Be 1
            $r.Full.CategoryStatus.'Transport rules'.Status | Should -Be 'Failed'
            $r.Full.CategoryStatus.'Transport rules'.Error | Should -Match 'Access denied'
            $r.Full.DataQuality.CriticalFailedCategories | Should -Contain 'Transport rules'
            $r.Output | Should -Not -Match 'ALL CONFIGURATION CATEGORIES COLLECTED'
            $r.Output | Should -Match 'COLLECTION FINISHED WITH ISSUES'
        }

        It 'records a failed per-item lookup as Degraded instead of an empty member list' {
            Mock Get-RoleGroupMember { throw "Couldn't find object 'Security Reader'" } -ParameterFilter { $Identity -eq 'dddddddd-0000-0000-0000-000000000002' }
            $r = Invoke-Extract
            $r.ExitCode | Should -Be 0
            $status = $r.Full.CategoryStatus.'Role groups'
            $status.Status | Should -Be 'Degraded'
            $status.ItemErrorCount | Should -Be 1
            $status.ItemErrors[0].Item | Should -Be 'Security Reader'
            ($r.Full.RoleGroups | Where-Object { $_.RoleGroup.Name -eq 'Security Reader' }).MembersCollected | Should -BeFalse
            $r.Full.DataQuality.Complete | Should -BeFalse
            $r.Full.DataQuality.DegradedCategories | Should -Contain 'Role groups'
        }

        It 'exits 2 with -FailOnDegraded when a category is degraded' {
            Mock Get-MailboxPermission { Write-Error -Message 'Mailbox lookup failed' } -ParameterFilter { $Identity -eq 'aaaaaaaa-0000-0000-0000-000000000002' }
            $r = Invoke-Extract -Parameters @{ FailOnDegraded = $true }
            $r.ExitCode | Should -Be 2
            $r.Full.CategoryStatus.'Mailbox permissions'.Status | Should -Be 'Degraded'
            $r.Full.CategoryStatus.'Mailbox permissions'.Count | Should -Be 1
        }

        It 'exits 0 for a non-critical failure, or 2 with -FailOnDegraded' {
            Mock Get-JournalRule { throw 'Unexpected journal error' }
            (Invoke-Extract).ExitCode | Should -Be 0
            $r = Invoke-Extract -Parameters @{ FailOnDegraded = $true }
            $r.ExitCode | Should -Be 2
            $r.Full.DataQuality.FailedCategories | Should -Contain 'Journaling rules'
        }

        It 'skips Defender cmdlets that are not available without counting them as failures' {
            Mock Get-SafeLinksPolicy { throw [System.Management.Automation.CommandNotFoundException]::new("The term 'Get-SafeLinksPolicy' is not recognized as a name of a cmdlet") }
            Mock Get-SafeAttachmentPolicy { throw 'This cmdlet is not available because your organization is not licensed for Microsoft Defender for Office 365.' }
            $r = Invoke-Extract -Parameters @{ FailOnDegraded = $true }
            $r.ExitCode | Should -Be 0
            $r.Full.CategoryStatus.'Safe Links policies'.Status | Should -Be 'Skipped'
            $r.Full.CategoryStatus.'Safe Attachments policies'.Status | Should -Be 'Skipped'
            $r.Full.DataQuality.SkippedCategories | Should -Contain 'Safe Links policies'
            $r.Full.DataQuality.Complete | Should -BeTrue
            $r.Full.ErrorCount | Should -Be 0
            Should -Invoke Get-SafeLinksPolicy -Times 1 -Exactly
        }

        It 'fails a core category whose cmdlet is unavailable (missing Exchange role)' {
            Mock Get-AcceptedDomain { throw [System.Management.Automation.CommandNotFoundException]::new("The term 'Get-HostedOutboundSpamFilterPolicy' is not recognized") } -ParameterFilter { $false }
            Mock Get-HostedOutboundSpamFilterPolicy { throw [System.Management.Automation.CommandNotFoundException]::new("The term 'Get-HostedOutboundSpamFilterPolicy' is not recognized") }
            $r = Invoke-Extract
            $r.ExitCode | Should -Be 1
            $r.Full.CategoryStatus.'Outbound spam policy'.Status | Should -Be 'Failed'
            $r.Full.CategoryStatus.'Outbound spam policy'.Reason | Should -Match 'Exchange role'
        }

        It 'retries transient errors and then succeeds' {
                Mock Get-RemoteDomain { $exoMock.remoteCalls++; if ($exoMock.remoteCalls -lt 2) { throw 'The server is busy. Please try again later.' }; [pscustomobject]@{ Name = 'Default' } }
            $r = Invoke-Extract
            $r.ExitCode | Should -Be 0
            $r.Full.CategoryStatus.'Remote domains'.Status | Should -Be 'Succeeded'
            $r.Full.CategoryStatus.'Remote domains'.Attempts | Should -Be 2
            Should -Invoke Start-Sleep -Times 1
        }

        It 'does not retry a non-transient error' {
            Mock Get-IRMConfiguration { throw 'Access is denied' }
            $r = Invoke-Extract -Parameters @{ MaxRetries = 3 }
            Should -Invoke Get-IRMConfiguration -Times 1 -Exactly
            $r.Full.CategoryStatus.'IRM configuration'.Attempts | Should -Be 1
        }

        It 'marks mailbox permissions Failed when the mailbox list failed' {
            Mock Get-Mailbox { throw 'Mailbox query failed' }
            $r = Invoke-Extract
            $r.ExitCode | Should -Be 1
            $r.Full.CategoryStatus.'Mailbox permissions'.Status | Should -Be 'Failed'
            $r.Full.CategoryStatus.'Mailbox permissions'.Reason | Should -Match "'Mailboxes' was not collected"
            Should -Invoke Get-MailboxPermission -Times 0 -Exactly
        }

        It 'finishes the export when the caller sets $ErrorActionPreference = Stop' {
            Mock Get-JournalRule { throw 'Unexpected journal error' }
            $ErrorActionPreference = 'Stop'
            $r = Invoke-Extract
            $ErrorActionPreference = 'Continue'
            $r.ExitCode | Should -Be 0
            $r.Full | Should -Not -BeNullOrEmpty
        }
    }

    Context 'compact summary properties' {
        It 'maps legacy compact keys to real Exchange Online properties' {
            $c = (Invoke-Extract).Compact
            $c.OrganizationConfig.DomainName | Should -Be 'contoso.onmicrosoft.com'
            $c.OrganizationConfig.DefaultAuthenticationPolicy | Should -Be 'Block Basic Auth'
            ($c.MailboxesSummary.Sample | Where-Object { $_.DisplayName -eq 'Alice' }).ForwardingSmtpAddress | Should -Be 'smtp:alice@fabrikam.com'
            ($c.AntiSpamPolicies | Where-Object { $_.Name -eq 'Custom Spam' }).QuarantineTag | Should -Be 'AdminOnlyAccessPolicy'
            $c.SharingPolicies.DefaultSharingPolicy | Should -BeTrue
            $c.SafeAttachmentsPolicies.RedirectUrl | Should -Be 'soc@contoso.com'
            $c.DkimSigningConfig.Selector1KeySize | Should -Be 2048
            $c.AntiMalwarePolicies.FileTypeCount | Should -Be 2
        }

        It 'derives policy enabled state from rules, preset rules and built-in protection' {
            $c = (Invoke-Extract).Compact
            $spam = @{}; foreach ($p in $c.AntiSpamPolicies) { $spam[$p.Name] = $p }
            $spam['Default'].RuleState | Should -Be 'Default'
            $spam['Custom Spam'].IsEnabled | Should -BeTrue
            $links = @{}; foreach ($p in $c.SafeLinksPolicies) { $links[$p.Name] = $p }
            $links['Built-In Protection Policy'].RuleState | Should -Be 'BuiltIn'
            $links['SL Custom'].RuleState | Should -Be 'Disabled'
            $links['SL Custom'].IsEnabled | Should -BeFalse
            $links['SL Custom'].IsEnabledForInternalSenders | Should -BeTrue
            $links['SL Orphan'].RuleState | Should -Be 'NoRule'
            $c.SafeAttachmentsPolicies.RuleState | Should -Be 'Enabled'
            $c.SafeAttachmentsPolicies.IsEnabled | Should -BeTrue
        }

        It 'reports Unknown enabled state when the rules could not be collected' {
            Mock Get-SafeLinksRule { throw 'Unexpected rule error' }
            $c = (Invoke-Extract).Compact
            ($c.SafeLinksPolicies | Where-Object { $_.Name -eq 'SL Orphan' }).RuleState | Should -Be 'Unknown'
            ($c.SafeLinksPolicies | Where-Object { $_.Name -eq 'SL Orphan' }).IsEnabled | Should -BeNullOrEmpty
        }
    }

    Context 'collector identity and paths' {
        It 'uses $env:USER when $env:USERNAME is not set (Linux and macOS)' {
            $savedUserName = $env:USERNAME
            $savedUser = $env:USER
            try {
                $env:USERNAME = $null
                $env:USER = 'linuxadmin'
                $r = Invoke-Extract
                $r.Full.CollectedByLocalUser | Should -Be 'linuxadmin'
                $r.Full.CollectedBy | Should -Be 'admin@contoso.com'
            } finally {
                $env:USERNAME = $savedUserName
                $env:USER = $savedUser
            }
        }

        It 'records app:<AppId> for an app-only certificate session' {
            $exoMock.connection = Get-MockConnection -Upn 'OAuthUser@contoso.onmicrosoft.com' -Certificate $true -AppId '99999999-8888-7777-6666-555555555555'
            $r = Invoke-Extract
            $r.Full.CollectedBy | Should -Be 'app:99999999-8888-7777-6666-555555555555'
            $r.Full.AuthType | Should -Be 'AppOnly'
        }

        It 'expands ~ in -OutputPath (alias of -OutputFolder)' {
            $leaf = 'exo-extract-tilde-' + [guid]::NewGuid().ToString('N')
            $expected = Join-Path -Path $HOME -ChildPath $leaf
            try {
                $r = Invoke-Extract -Parameters @{ OutputFolder = $null; OutputPath = ('~/' + $leaf) }
                $r.ExitCode | Should -Be 0
                @(Get-ChildItem -LiteralPath $expected -Filter 'exo_summary_*.json').Count | Should -Be 2
                Test-Path -LiteralPath (Join-Path -Path (Get-Location).Path -ChildPath '~') | Should -BeFalse
            } finally {
                if (Test-Path -LiteralPath $expected) { Remove-Item -LiteralPath $expected -Recurse -Force }
            }
        }
    }
}

Describe 'exo-extract.ps1 help and compatibility' {
    It 'has comment-based help for every parameter and links to the wiki' {
        $help = Get-Help -Name $script:scriptPath -Full
        $help.Synopsis | Should -Match 'Exchange Online'
        $params = @($help.parameters.parameter)
        $params.Count | Should -Be 14
        @($params | Where-Object { -not ($_.description | Out-String).Trim() }).Count | Should -Be 0
        @($help.relatedLinks.navigationLink.uri) | Should -Contain $script:wikiUrl
        @($help.examples.example).Count | Should -BeGreaterOrEqual 3
    }

    It 'documents exit codes and the new status fields' {
        $text = Get-Content -LiteralPath $script:scriptPath -Raw
        $text | Should -Match '-FailOnDegraded'
        $text | Should -Match 'CategoryStatus'
        $text | Should -Match 'DataQuality'
    }

    It 'has prompt data notes for every status field the script emits' {
        $prompt = Get-Content -LiteralPath (Join-Path -Path (Split-Path -Parent $script:scriptPath) -ChildPath 'prompt-long.txt') -Raw
        foreach ($field in 'CategoryStatus', 'DataQuality', 'Degraded', 'Skipped', 'ItemErrors', 'MembersCollected', 'TenantVerification', 'CollectedBy', 'RuleState') {
            $prompt | Should -Match $field
        }
    }

    It 'uses no PowerShell 7-only syntax (stays compatible with Windows PowerShell 5.1)' {
        $tokens = $null
        $errors = $null
        $null = [System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$tokens, [ref]$errors)
        $errors.Count | Should -Be 0
        $ps7Only = @('QuestionQuestion', 'QuestionQuestionEquals', 'QuestionDot', 'QuestionLBracket', 'QuestionMark', 'AndAnd', 'OrOr')
        @($tokens | Where-Object { $ps7Only -contains $_.Kind.ToString() }).Count | Should -Be 0
    }

    It 'is saved as UTF-8 with a BOM so Windows PowerShell 5.1 reads its non-ASCII characters' {
        $bytes = [System.IO.File]::ReadAllBytes($script:scriptPath)
        $bytes[0] | Should -Be 0xEF
        $bytes[1] | Should -Be 0xBB
        $bytes[2] | Should -Be 0xBF
    }
}
