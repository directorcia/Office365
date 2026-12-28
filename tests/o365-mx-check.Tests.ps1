#requires -Version 5.1
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline Pester 5 tests for o365-mx-check.ps1 (v2.0).
.DESCRIPTION
    Exchange Online calls are mocked, so the tests need no tenant, network or signed-in session.
    Stand-in commands are defined when the ExchangeOnlineManagement module is not loaded.
.EXAMPLE
    Invoke-Pester -Path ./tests/o365-mx-check.Tests.ps1
#>

BeforeAll {
    [System.AppDomain]::CurrentDomain.SetData('MxCheckTests', @{})
    function Get-TestState { return [System.AppDomain]::CurrentDomain.GetData('MxCheckTests') }

    $repoScript = Join-Path -Path (Split-Path -Parent $PSScriptRoot) -ChildPath 'o365-mx-check.ps1'
    $localScript = Join-Path -Path $PSScriptRoot -ChildPath 'o365-mx-check.ps1'
    $script:scriptPath = if (Test-Path -LiteralPath $repoScript) { $repoScript } else { $localScript }
    $script:wikiUrl = 'https://github.com/directorcia/Office365/wiki/Exchange-Online-Mailbox-Settings-Check'
    $script:stubNames = @(
        'Get-ConnectionInformation', 'Connect-ExchangeOnline', 'Disconnect-ExchangeOnline', 'Get-EXOMailbox', 'Get-Mailbox',
        'Get-OrganizationConfig', 'Get-EXOCasMailbox', 'Get-CASMailbox'
    )
    $script:createdStubs = New-Object 'System.Collections.Generic.List[string]'

    Import-Module ExchangeOnlineManagement -ErrorAction SilentlyContinue

    $stubs = @{
        'Get-ConnectionInformation' = { [CmdletBinding()] param() }
        'Connect-ExchangeOnline'    = { [CmdletBinding()] param([switch]$ShowBanner) $null = $ShowBanner }
        'Disconnect-ExchangeOnline' = { [CmdletBinding()] param() }
        'Get-EXOMailbox'            = { [CmdletBinding()] param([string]$ResultSize, [string[]]$Properties) $null = $ResultSize, $Properties }
        'Get-Mailbox'               = { [CmdletBinding()] param([string]$ResultSize) $null = $ResultSize }
        'Get-OrganizationConfig'    = { [CmdletBinding()] param() }
        'Get-EXOCasMailbox'         = { [CmdletBinding()] param([string]$Identity) $null = $Identity }
        'Get-CASMailbox'            = { [CmdletBinding()] param([string]$Identity) $null = $Identity }
    }
    foreach ($name in $script:stubNames) {
        if (-not (Get-Command -Name $name -ErrorAction SilentlyContinue)) {
            Set-Item -Path ('Function:\global:' + $name) -Value $stubs[$name]
            $script:createdStubs.Add($name)
        }
    }

    $script:tempRoot = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ('mxcheck-' + [guid]::NewGuid().ToString('N'))
    $null = New-Item -Path $script:tempRoot -ItemType Directory -Force

    function Get-MailboxFixture {
        param(
            [string]$DisplayName,
            [string]$UserPrincipalName,
            [string]$PrimarySmtpAddress = $UserPrincipalName,
            [bool]$AuditEnabled = $true,
            [string]$AuditLogAgeLimit = '180.00:00:00',
            [string]$RetainDeletedItemsFor = '30.00:00:00',
            [string]$ForwardingAddress = '',
            [string]$ForwardingSmtpAddress = '',
            [bool]$LitigationHoldEnabled = $true,
            [string]$ArchiveStatus = 'Active',
            [string]$RecipientTypeDetails = 'UserMailbox'
        )
        return [pscustomobject]@{
            DisplayName                = $DisplayName
            Alias                      = ($DisplayName -replace '\s', '')
            UserPrincipalName          = $UserPrincipalName
            PrimarySmtpAddress         = $PrimarySmtpAddress
            ExternalDirectoryObjectId  = [guid]::NewGuid().ToString()
            RecipientTypeDetails       = $RecipientTypeDetails
            WhenCreated                = [datetime]'2024-01-01'
            AuditEnabled               = $AuditEnabled
            AuditLogAgeLimit           = $AuditLogAgeLimit
            RetainDeletedItemsFor      = $RetainDeletedItemsFor
            ForwardingAddress          = $ForwardingAddress
            ForwardingSmtpAddress      = $ForwardingSmtpAddress
            DeliverToMailboxAndForward = $false
            LitigationHoldEnabled      = $LitigationHoldEnabled
            ArchiveStatus              = $ArchiveStatus
            MaxSendSize                = '35 MB (36,700,160 bytes)'
            MaxReceiveSize             = '36 MB (37,748,736 bytes)'
        }
    }

    function Initialize-FakeTenant {
        $state = Get-TestState
        $state.Clear()
        $state.ExoConnected = $true
        $state.Mailboxes = @(
            (Get-MailboxFixture -DisplayName 'Good User' -UserPrincipalName 'good@contoso.com'),
            (Get-MailboxFixture -DisplayName 'No Audit' -UserPrincipalName 'noaudit@contoso.com' -AuditEnabled $false),
            (Get-MailboxFixture -DisplayName 'Short Audit' -UserPrincipalName 'short@contoso.com' -AuditLogAgeLimit '90.00:00:00'),
            (Get-MailboxFixture -DisplayName 'Forwarder' -UserPrincipalName 'fwd@contoso.com' -ForwardingSmtpAddress 'smtp:ext@example.net'),
            (Get-MailboxFixture -DisplayName 'Pop User' -UserPrincipalName 'pop@contoso.com'),
            (Get-MailboxFixture -DisplayName 'Broken Cas' -UserPrincipalName '' -PrimarySmtpAddress 'broken@contoso.com')
        )
        $state.Cas = @{
            'pop@contoso.com' = [pscustomobject]@{ PopEnabled = $true; ImapEnabled = $false }
        }
        $state.CasFailures = @{ 'broken@contoso.com' = 'The operation could not be performed because the mailbox is not available.' }
        $state.CasCalls = New-Object 'System.Collections.Generic.List[string]'
    }

    function Register-CommonMock {
        Mock Get-ConnectionInformation {
            if ((Get-TestState).ExoConnected) { [pscustomobject]@{ State = 'Connected'; ConnectionUri = 'https://outlook.office365.com/powershell-liveid/' } }
        }
        Mock Connect-ExchangeOnline { (Get-TestState).ExoConnected = $true }
        Mock Disconnect-ExchangeOnline { }
        Mock Get-EXOMailbox { @((Get-TestState).Mailboxes) }
        Mock Get-Mailbox { @((Get-TestState).Mailboxes) }
        Mock Get-EXOCasMailbox {
            $state = Get-TestState
            $state.CasCalls.Add([string]$Identity)
            if ($state.CasFailures.ContainsKey([string]$Identity)) { throw $state.CasFailures[[string]$Identity] }
            if ($state.Cas.ContainsKey([string]$Identity)) { return $state.Cas[[string]$Identity] }
            return [pscustomobject]@{ PopEnabled = $false; ImapEnabled = $false }
        }
        Mock Get-CASMailbox { [pscustomobject]@{ PopEnabled = $false; ImapEnabled = $false } }
    }

    function Invoke-MxCheckScript {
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
        $script:runRows = @($all | Where-Object { $_ -is [pscustomobject] -and $_.PSObject.Properties['MailboxCompliant'] })
        $script:runWarnings = @($all | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { [string]$_ })
        $script:runInfo = @($all | Where-Object { $_ -is [System.Management.Automation.InformationRecord] } | ForEach-Object { [string]$_ })
        $script:runErrors = @($all | Where-Object { $_ -is [System.Management.Automation.ErrorRecord] } | ForEach-Object { [string]$_ })
        return $global:LASTEXITCODE
    }

    function Get-Row {
        param([string]$DisplayName)
        return @($script:runRows | Where-Object { $_.DisplayName -eq $DisplayName })[0]
    }
}

AfterAll {
    foreach ($fn in $script:createdStubs) {
        Remove-Item "Function:\$fn" -ErrorAction SilentlyContinue
    }
    [System.AppDomain]::CurrentDomain.SetData('MxCheckTests', $null)
    if ($script:tempRoot -and (Test-Path -LiteralPath $script:tempRoot)) { Remove-Item -LiteralPath $script:tempRoot -Recurse -Force }
}

Describe 'o365-mx-check.ps1 file and help' {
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
        $script:text.TrimStart([char]0xFEFF).StartsWith('<#') | Should -BeTrue
    }

    It 'has the wiki page as the first .LINK in comment-based help' {
        $links = @([regex]::Matches($script:text, '(?m)^\.LINK\s*\r?\n\s*(\S+)') | ForEach-Object { $_.Groups[1].Value })
        $links.Count | Should -BeGreaterThan 0
        $links[0] | Should -Be $script:wikiUrl
        (Get-Help $script:scriptPath -Full | Out-String) | Should -Match 'Exchange-Online-Mailbox-Settings-Check'
    }

    It 'documents every parameter in Get-Help' {
        $help = Get-Help $script:scriptPath -Full
        $help.Synopsis | Should -Match 'mailbox settings'
        $names = @($help.parameters.parameter | ForEach-Object { $_.name })
        foreach ($p in 'Identity', 'Csv', 'CsvPath', 'JsonPath', 'LogPath', 'Force', 'NonCompliantOnly', 'Detailed', 'MinimumAuditLogAgeDays', 'MinimumRetainDeletedItemsDays', 'PassThru', 'NoConnect', 'KeepConnected', 'FailOnNonCompliant') {
            $names | Should -Contain $p
        }
        (Get-Command $script:scriptPath).Parameters['Csv'].Aliases | Should -Contain 'ExportCsv'
        (Get-Command $script:scriptPath).Parameters['Identity'].Aliases | Should -Contain 'Mailbox'
    }

    It 'has advanced function binding and no Clear-Host, Write-Host, Start-Transcript or Set-Mailbox' {
        $script:ast.ParamBlock.Attributes.TypeName.Name | Should -Contain 'CmdletBinding'
        $script:text | Should -Match 'Set-StrictMode -Version Latest'
        $commands = @($script:ast.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() })
        foreach ($bad in 'Clear-Host', 'Write-Host', 'Start-Transcript', 'Stop-Transcript', 'Set-Mailbox', 'Set-CASMailbox') {
            $commands | Should -Not -Contain $bad
        }
    }

    It 'does not contain hardcoded backslash parent paths' {
        $strings = @($script:ast.FindAll({ $args[0] -is [System.Management.Automation.Language.StringConstantExpressionAst] }, $true) | ForEach-Object { $_.Value })
        @($strings | Where-Object { $_.Contains('..\') }).Count | Should -Be 0
    }

    It 'produces no PSScriptAnalyzer findings' {
        $findings = @(Invoke-ScriptAnalyzer -Path $script:scriptPath)
        ($findings | ForEach-Object { "$($_.RuleName) line $($_.Line)" }) -join '; ' | Should -BeNullOrEmpty
    }
}

Describe 'Compliance evaluation' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'returns one result per mailbox' {
        $null = Invoke-MxCheckScript
        $script:runRows.Count | Should -Be 6
    }

    It 'marks a mailbox that meets every check as compliant' {
        $null = Invoke-MxCheckScript
        $good = Get-Row 'Good User'
        $good.MailboxCompliant | Should -BeTrue
        $good.NonCompliantReasons | Should -Be ''
        $good.AuditLogAgeLimitDays | Should -Be 180
        $good.RetainDeletedItemsDays | Should -Be 30
        $good.PopEnabled | Should -BeFalse
    }

    It 'flags disabled auditing' {
        $null = Invoke-MxCheckScript
        $row = Get-Row 'No Audit'
        $row.MailboxCompliant | Should -BeFalse
        $row.NonCompliantReasons | Should -Match 'auditing is not enabled'
    }

    It 'treats an audit log age limit of exactly 90 days as non-compliant' {
        $null = Invoke-MxCheckScript
        $row = Get-Row 'Short Audit'
        $row.AuditLogAgeLimitDays | Should -Be 90
        $row.NonCompliantReasons | Should -Match 'not more than 90 days'
    }

    It 'flags forwarding and keeps the forwarding address' {
        $null = Invoke-MxCheckScript
        $row = Get-Row 'Forwarder'
        $row.ForwardingSmtpAddress | Should -Be 'smtp:ext@example.net'
        $row.NonCompliantReasons | Should -Match 'Forwarding SMTP address is set'
    }

    It 'flags POP enabled' {
        $null = Invoke-MxCheckScript
        $row = Get-Row 'Pop User'
        $row.PopEnabled | Should -BeTrue
        $row.NonCompliantReasons | Should -Be 'POP is enabled'
    }

    It 'records a CAS lookup failure, marks the mailbox non-compliant and continues' {
        Invoke-MxCheckScript | Should -Be 1
        $row = Get-Row 'Broken Cas'
        $row.MailboxCompliant | Should -BeFalse
        $row.CasLookupError | Should -Match 'not available'
        $row.NonCompliantReasons | Should -Match 'could not be read'
        $row.PopEnabled | Should -BeNullOrEmpty
        ($script:runWarnings -join ' ') | Should -Match 'Could not read CAS mailbox settings for Broken Cas'
        (Get-TestState).CasCalls.Count | Should -Be 6
        (Get-TestState).CasCalls | Should -Contain 'broken@contoso.com'
    }

    It 'flags litigation hold, archive and retention failures' {
        (Get-TestState).Mailboxes = @(
            (Get-MailboxFixture -DisplayName 'Weak' -UserPrincipalName 'weak@contoso.com' -LitigationHoldEnabled $false -ArchiveStatus 'None' -RetainDeletedItemsFor '14.00:00:00')
        )
        $null = Invoke-MxCheckScript
        $row = Get-Row 'Weak'
        $row.NonCompliantReasons | Should -Match 'Litigation hold is not enabled'
        $row.NonCompliantReasons | Should -Match 'Archive is not active'
        $row.NonCompliantReasons | Should -Match 'less than 30 days'
    }

    It 'applies custom thresholds' {
        $null = Invoke-MxCheckScript -Parameters @{ MinimumAuditLogAgeDays = 30; MinimumRetainDeletedItemsDays = 14 }
        (Get-Row 'Short Audit').MailboxCompliant | Should -BeTrue
    }

    It 'returns only non-compliant mailboxes with -NonCompliantOnly' {
        $null = Invoke-MxCheckScript -Parameters @{ NonCompliantOnly = $true }
        $script:runRows.Count | Should -Be 5
        @($script:runRows | Where-Object { $_.MailboxCompliant }).Count | Should -Be 0
        ($script:runInfo -join ' ') | Should -Match 'Summary: 1 compliant, 5 non-compliant, 6 total'
    }

    It 'shows per-mailbox details with -Detailed' {
        $null = Invoke-MxCheckScript -Parameters @{ Detailed = $true }
        $info = $script:runInfo -join "`n"
        $info | Should -Match 'Mailbox = Good User'
        $info | Should -Match 'Compliant = False - POP is enabled'
    }

    It 'limits the run with -Identity and the -Mailbox alias' {
        $null = Invoke-MxCheckScript -Parameters @{ Identity = 'good@contoso.com' }
        $script:runRows.Count | Should -Be 1
        $null = Invoke-MxCheckScript -Parameters @{ Mailbox = 'Pop User' }
        $script:runRows.Count | Should -Be 1
        $script:runRows[0].DisplayName | Should -Be 'Pop User'
    }

    It 'warns when -Identity matches nothing' {
        Invoke-MxCheckScript -Parameters @{ Identity = 'nobody@contoso.com' } | Should -Be 0
        ($script:runWarnings -join ' ') | Should -Match 'No mailbox matched'
        $script:runRows.Count | Should -Be 0
    }

    It 'handles zero mailboxes' {
        (Get-TestState).Mailboxes = @()
        Invoke-MxCheckScript | Should -Be 0
        $script:runError | Should -BeNullOrEmpty
        $script:runRows.Count | Should -Be 0
    }

    It 'exits 0 when all CAS lookups succeed' {
        (Get-TestState).CasFailures.Clear()
        Invoke-MxCheckScript | Should -Be 0
    }

    It 'exits 2 with -FailOnNonCompliant when non-compliant mailboxes exist and reads succeed' {
        (Get-TestState).CasFailures.Clear()
        Invoke-MxCheckScript -Parameters @{ FailOnNonCompliant = $true } | Should -Be 2
    }

    It 'exits 0 with -FailOnNonCompliant when every mailbox is compliant' {
        (Get-TestState).Mailboxes = @((Get-MailboxFixture -DisplayName 'Good User' -UserPrincipalName 'good@contoso.com'))
        Invoke-MxCheckScript -Parameters @{ FailOnNonCompliant = $true } | Should -Be 0
    }

    It 'requests the settings properties from Get-EXOMailbox' {
        $null = Invoke-MxCheckScript
        Should -Invoke Get-EXOMailbox -Times 1 -Exactly -ParameterFilter {
            $ResultSize -eq 'Unlimited' -and $Properties -contains 'AuditLogAgeLimit' -and $Properties -contains 'RetainDeletedItemsFor' -and $Properties -contains 'LitigationHoldEnabled'
        }
    }

    It 'accepts -PassThru' {
        $null = Invoke-MxCheckScript -Parameters @{ PassThru = $true }
        $script:runRows.Count | Should -Be 6
    }
}

Describe 'Mailbox types without CAS mailbox settings' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
        $state = Get-TestState
        $state.CasFailures.Clear()
        $state.Mailboxes = @(
            (Get-MailboxFixture -DisplayName 'Good User' -UserPrincipalName 'good@contoso.com'),
            (Get-MailboxFixture -DisplayName 'Consulting' -UserPrincipalName 'consulting@contoso.com' -RecipientTypeDetails 'SchedulingMailbox')
        )
        $state.CasFailures['consulting@contoso.com'] = 'Error while querying REST service. HttpStatusCode=404 ErrorMessage={"error":{"code":"NotFound","message":"The operation couldn''t be performed because object ''consulting@contoso.com'' couldn''t be found."}}'
    }

    It 'treats a SchedulingMailbox CAS 404 as not applicable and exits 0' {
        Invoke-MxCheckScript | Should -Be 0
        $row = Get-Row 'Consulting'
        $row.RecipientTypeDetails | Should -Be 'SchedulingMailbox'
        $row.CasLookupError | Should -BeNullOrEmpty
        $row.PopEnabled | Should -BeNullOrEmpty
        $row.ImapEnabled | Should -BeNullOrEmpty
        $row.NonCompliantReasons | Should -Not -Match 'could not be read'
        $row.NonCompliantReasons | Should -Not -Match 'POP|IMAP'
        $row.MailboxCompliant | Should -BeTrue
        ($script:runWarnings -join ' ') | Should -Not -Match 'Could not read CAS mailbox settings'
        ($script:runInfo -join ' ') | Should -Match 'POP/IMAP not applicable'
        ($script:runInfo -join ' ') | Should -Not -Match 'CAS mailbox settings could not be read'
    }

    It 'treats a GroupMailbox, TeamMailbox or PublicFolderMailbox not-found CAS lookup as not applicable' {
        foreach ($type in 'GroupMailbox', 'TeamMailbox', 'PublicFolderMailbox') {
            $state = Get-TestState
            $state.CasFailures.Clear()
            $state.Mailboxes = @((Get-MailboxFixture -DisplayName 'Special' -UserPrincipalName 'special@contoso.com' -RecipientTypeDetails $type))
            $state.CasFailures['special@contoso.com'] = "The operation couldn't be performed because object 'special@contoso.com' couldn't be found."
            Invoke-MxCheckScript | Should -Be 0 -Because "$type has no CAS mailbox settings"
            $row = Get-Row 'Special'
            $row.CasLookupError | Should -BeNullOrEmpty
            $row.MailboxCompliant | Should -BeTrue
            $row.NonCompliantReasons | Should -Be ''
        }
    }

    It 'treats an empty CAS result for a SchedulingMailbox as not applicable' {
        $state = Get-TestState
        $state.CasFailures.Clear()
        $state.Cas['consulting@contoso.com'] = $null
        Invoke-MxCheckScript | Should -Be 0
        (Get-Row 'Consulting').CasLookupError | Should -BeNullOrEmpty
    }

    It 'still evaluates the other checks for a SchedulingMailbox' {
        $state = Get-TestState
        $state.Mailboxes = @((Get-MailboxFixture -DisplayName 'Consulting' -UserPrincipalName 'consulting@contoso.com' -RecipientTypeDetails 'SchedulingMailbox' -LitigationHoldEnabled $false))
        Invoke-MxCheckScript | Should -Be 0
        $row = Get-Row 'Consulting'
        $row.MailboxCompliant | Should -BeFalse
        $row.NonCompliantReasons | Should -Be 'Litigation hold is not enabled'
        $row.CasLookupError | Should -BeNullOrEmpty
    }

    It 'exits 2 with -FailOnNonCompliant when a SchedulingMailbox fails another check, not 1' {
        $state = Get-TestState
        $state.Mailboxes = @((Get-MailboxFixture -DisplayName 'Consulting' -UserPrincipalName 'consulting@contoso.com' -RecipientTypeDetails 'SchedulingMailbox' -ArchiveStatus 'None'))
        Invoke-MxCheckScript -Parameters @{ FailOnNonCompliant = $true } | Should -Be 2
    }

    It 'exits 0 with -FailOnNonCompliant when the SchedulingMailbox passes every other check' {
        Invoke-MxCheckScript -Parameters @{ FailOnNonCompliant = $true } | Should -Be 0
    }

    It 'shows POP/IMAP as N/A for a SchedulingMailbox with -Detailed' {
        $null = Invoke-MxCheckScript -Parameters @{ Detailed = $true }
        ($script:runInfo -join "`n") | Should -Match 'POP3/IMAP = N/A \(CAS mailbox settings do not apply to SchedulingMailbox\)'
    }

    It 'still records a SchedulingMailbox CAS error that is not a not-found error' {
        (Get-TestState).CasFailures['consulting@contoso.com'] = 'Access to the path is denied.'
        Invoke-MxCheckScript | Should -Be 1
        $row = Get-Row 'Consulting'
        $row.CasLookupError | Should -Match 'denied'
        $row.NonCompliantReasons | Should -Match 'could not be read'
    }

    It 'still records a CAS lookup error on a <_> and exits 1' -ForEach 'UserMailbox', 'SharedMailbox', 'RoomMailbox', 'EquipmentMailbox' {
        $type = $_
        $state = Get-TestState
        $state.CasFailures.Clear()
        $state.Mailboxes = @((Get-MailboxFixture -DisplayName 'Standard' -UserPrincipalName 'standard@contoso.com' -RecipientTypeDetails $type))
        $state.CasFailures['standard@contoso.com'] = 'Error while querying REST service. HttpStatusCode=404 ErrorMessage=NotFound'
        Invoke-MxCheckScript | Should -Be 1
        $row = Get-Row 'Standard'
        $row.CasLookupError | Should -Match '404'
        $row.MailboxCompliant | Should -BeFalse
        $row.NonCompliantReasons | Should -Match 'CAS mailbox settings \(POP/IMAP\) could not be read'
        ($script:runWarnings -join ' ') | Should -Match 'Could not read CAS mailbox settings for Standard'
    }

    It 'uses the CAS settings when a SchedulingMailbox does return them' {
        $state = Get-TestState
        $state.CasFailures.Clear()
        $state.Cas['consulting@contoso.com'] = [pscustomobject]@{ PopEnabled = $true; ImapEnabled = $false }
        Invoke-MxCheckScript | Should -Be 0
        $row = Get-Row 'Consulting'
        $row.PopEnabled | Should -BeTrue
        $row.NonCompliantReasons | Should -Be 'POP is enabled'
    }
}

Describe 'File output' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
        $script:outDir = Join-Path -Path $script:tempRoot -ChildPath ([guid]::NewGuid().ToString('N'))
        $null = New-Item -Path $script:outDir -ItemType Directory
    }

    It 'writes no files and starts no transcript by default' {
        $scriptDir = Split-Path -Parent $script:scriptPath
        $parentDir = Split-Path -Parent $scriptDir
        $before = @(Get-ChildItem -LiteralPath $scriptDir -Force | Select-Object -ExpandProperty Name) + @(Get-ChildItem -LiteralPath $parentDir -Force | Select-Object -ExpandProperty Name)
        Push-Location -LiteralPath $script:outDir
        try { $null = Invoke-MxCheckScript -Parameters @{ Csv = $false } }
        finally { Pop-Location }
        $after = @(Get-ChildItem -LiteralPath $scriptDir -Force | Select-Object -ExpandProperty Name) + @(Get-ChildItem -LiteralPath $parentDir -Force | Select-Object -ExpandProperty Name)
        @(Compare-Object -ReferenceObject $before -DifferenceObject $after).Count | Should -Be 0
        @(Get-ChildItem -LiteralPath $script:outDir -Force).Count | Should -Be 0
    }

    It 'writes a timestamped CSV in the current directory with -Csv' {
        Push-Location -LiteralPath $script:outDir
        try { $null = Invoke-MxCheckScript -Parameters @{ Csv = $true } }
        finally { Pop-Location }
        $files = @(Get-ChildItem -LiteralPath $script:outDir -Filter 'o365-mx-check*.csv')
        $files.Count | Should -Be 1
        $files[0].Name | Should -Match '^o365-mx-check\d{14}\.csv$'
        @(Import-Csv -LiteralPath $files[0].FullName).Count | Should -Be 6
    }

    It 'writes CSV to -CsvPath with UTF-8 BOM' {
        $csv = Join-Path -Path $script:outDir -ChildPath 'mbx.csv'
        $null = Invoke-MxCheckScript -Parameters @{ CsvPath = $csv }
        $rows = @(Import-Csv -LiteralPath $csv)
        $rows.Count | Should -Be 6
        $rows[0].PSObject.Properties.Name | Should -Contain 'NonCompliantReasons'
        ([System.IO.File]::ReadAllBytes($csv))[0] | Should -Be 0xEF
    }

    It 'writes a CSV header only when there are no mailboxes' {
        (Get-TestState).Mailboxes = @()
        $csv = Join-Path -Path $script:outDir -ChildPath 'empty.csv'
        Invoke-MxCheckScript -Parameters @{ CsvPath = $csv } | Should -Be 0
        $lines = @(Get-Content -LiteralPath $csv)
        $lines.Count | Should -Be 1
        $lines[0] | Should -Match 'MailboxCompliant'
    }

    It 'writes JSON with -JsonPath' {
        $json = Join-Path -Path $script:outDir -ChildPath 'mbx.json'
        $null = Invoke-MxCheckScript -Parameters @{ JsonPath = $json }
        $parsed = @(Get-Content -LiteralPath $json -Raw | ConvertFrom-Json)
        $parsed.Count | Should -Be 6
        @($parsed | Where-Object { $_.MailboxCompliant }).Count | Should -Be 1
    }

    It 'writes a JSON array when there are no mailboxes' {
        (Get-TestState).Mailboxes = @()
        $json = Join-Path -Path $script:outDir -ChildPath 'empty.json'
        $null = Invoke-MxCheckScript -Parameters @{ JsonPath = $json }
        (Get-Content -LiteralPath $json -Raw).Trim() | Should -Be '[]'
    }

    It 'writes a timestamped log with -LogPath' {
        $log = Join-Path -Path $script:outDir -ChildPath 'run.log'
        $null = Invoke-MxCheckScript -Parameters @{ LogPath = $log; Detailed = $true }
        $text = Get-Content -LiteralPath $log -Raw
        $text | Should -Match 'Mailbox settings check v2.0 - started'
        $text | Should -Match 'Summary: 1 compliant'
        $text | Should -Match 'Mailbox = Good User'
    }

    It 'refuses to overwrite an existing output file unless -Force is used' {
        $json = Join-Path -Path $script:outDir -ChildPath 'exists.json'
        Set-Content -LiteralPath $json -Value 'keep me'
        Invoke-MxCheckScript -Parameters @{ JsonPath = $json } | Should -Be 1
        (Get-Content -LiteralPath $json -Raw).Trim() | Should -Be 'keep me'
        ($script:runErrors -join ' ') | Should -Match 'already exists'
        Should -Invoke Get-EXOMailbox -Times 0 -Exactly
        $null = Invoke-MxCheckScript -Parameters @{ JsonPath = $json; Force = $true }
        (Get-Content -LiteralPath $json -Raw) | Should -Match 'MailboxCompliant'
    }

    It 'fails clearly when the output folder does not exist' {
        $csv = Join-Path -Path (Join-Path -Path $script:outDir -ChildPath 'missing') -ChildPath 'x.csv'
        Invoke-MxCheckScript -Parameters @{ CsvPath = $csv } | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'does not exist'
    }
}

Describe 'Session handling' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'reuses an existing Exchange Online session and leaves it connected' {
        $null = Invoke-MxCheckScript
        Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 0 -Exactly
    }

    It 'connects when there is no session and disconnects the session it opened' {
        (Get-TestState).ExoConnected = $false
        $null = Invoke-MxCheckScript
        Should -Invoke Connect-ExchangeOnline -Times 1 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 1 -Exactly
    }

    It 'keeps a session it opened with -KeepConnected' {
        (Get-TestState).ExoConnected = $false
        $null = Invoke-MxCheckScript -Parameters @{ KeepConnected = $true }
        Should -Invoke Connect-ExchangeOnline -Times 1 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 0 -Exactly
    }

    It 'disconnects a session it opened even when reading mailboxes fails' {
        (Get-TestState).ExoConnected = $false
        Mock Get-EXOMailbox { throw 'boom' }
        Invoke-MxCheckScript | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'Could not read mailboxes'
        Should -Invoke Disconnect-ExchangeOnline -Times 1 -Exactly
    }

    It 'stops with exit 1 and does not sign in when -NoConnect is used without a session' {
        (Get-TestState).ExoConnected = $false
        Invoke-MxCheckScript -Parameters @{ NoConnect = $true } | Should -Be 1
        Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
        ($script:runErrors -join ' ') | Should -Match 'NoConnect'
    }

    It 'runs with -NoConnect when a session exists' {
        (Get-TestState).CasFailures.Clear()
        Invoke-MxCheckScript -Parameters @{ NoConnect = $true } | Should -Be 0
        Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
    }
}
