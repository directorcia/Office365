#requires -Version 5.1
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline Pester 5 tests for o365-exo-fwd-chk.ps1 (v2.0).
.DESCRIPTION
    Exchange Online calls are mocked, so the tests need no tenant, network or signed-in session.
    Stand-in commands are defined when the ExchangeOnlineManagement module is not loaded.
.EXAMPLE
    Invoke-Pester -Path ./tests/o365-exo-fwd-chk.Tests.ps1
#>

BeforeAll {
    [System.AppDomain]::CurrentDomain.SetData('ExoFwdChkTests', @{})
    function Get-TestState { return [System.AppDomain]::CurrentDomain.GetData('ExoFwdChkTests') }

    $repoScript = Join-Path -Path (Split-Path -Parent $PSScriptRoot) -ChildPath 'o365-exo-fwd-chk.ps1'
    $localScript = Join-Path -Path $PSScriptRoot -ChildPath 'o365-exo-fwd-chk.ps1'
    $script:scriptPath = if (Test-Path -LiteralPath $repoScript) { $repoScript } else { $localScript }
    $script:wikiUrl = 'https://github.com/directorcia/Office365/wiki/Report-email-forwards'
    $script:stubNames = @(
        'Get-ConnectionInformation', 'Connect-ExchangeOnline', 'Disconnect-ExchangeOnline', 'Get-EXOMailbox', 'Get-Mailbox',
        'Get-OrganizationConfig', 'Get-InboxRule', 'Get-SweepRule', 'Get-AcceptedDomain'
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
        'Get-InboxRule'             = { [CmdletBinding()] param([string]$Mailbox) $null = $Mailbox }
        'Get-SweepRule'             = { [CmdletBinding()] param([string]$Mailbox) $null = $Mailbox }
        'Get-AcceptedDomain'        = { [CmdletBinding()] param() }
    }
    foreach ($name in $script:stubNames) {
        if (-not (Get-Command -Name $name -ErrorAction SilentlyContinue)) {
            Set-Item -Path ('Function:\global:' + $name) -Value $stubs[$name]
            $script:createdStubs.Add($name)
        }
    }

    $script:tempRoot = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ('fwdchk-' + [guid]::NewGuid().ToString('N'))
    $null = New-Item -Path $script:tempRoot -ItemType Directory -Force

    function Get-MailboxFixture {
        param(
            [string]$DisplayName,
            [string]$UserPrincipalName,
            [string]$PrimarySmtpAddress = $UserPrincipalName,
            [string]$ForwardingSmtpAddress = '',
            [string]$ForwardingAddress = '',
            [bool]$DeliverToMailboxAndForward = $false
        )
        return [pscustomobject]@{
            DisplayName                = $DisplayName
            Alias                      = ($DisplayName -replace '\s', '')
            UserPrincipalName          = $UserPrincipalName
            PrimarySmtpAddress         = $PrimarySmtpAddress
            ExternalDirectoryObjectId  = [guid]::NewGuid().ToString()
            RecipientTypeDetails       = 'UserMailbox'
            ForwardingSmtpAddress      = $ForwardingSmtpAddress
            ForwardingAddress          = $ForwardingAddress
            DeliverToMailboxAndForward = $DeliverToMailboxAndForward
        }
    }

    function Get-InboxRuleFixture {
        param(
            [string]$Name,
            [bool]$Enabled = $true,
            [string[]]$ForwardTo = @(),
            [string[]]$ForwardAsAttachmentTo = @(),
            [string[]]$RedirectTo = @()
        )
        return [pscustomobject]@{
            Name                  = $Name
            Enabled               = $Enabled
            ForwardTo             = $ForwardTo
            ForwardAsAttachmentTo = $ForwardAsAttachmentTo
            RedirectTo            = $RedirectTo
        }
    }

    function Initialize-FakeTenant {
        $state = Get-TestState
        $state.Clear()
        $state.ExoConnected = $true
        $state.Mailboxes = @(
            (Get-MailboxFixture -DisplayName 'Alice Adams' -UserPrincipalName 'alice@contoso.com' -ForwardingSmtpAddress 'smtp:ext@example.net' -DeliverToMailboxAndForward $true),
            (Get-MailboxFixture -DisplayName 'Bob Brown' -UserPrincipalName 'bob@contoso.com'),
            (Get-MailboxFixture -DisplayName 'Carol Clark' -UserPrincipalName 'carol@contoso.com' -ForwardingAddress 'Bob Brown'),
            (Get-MailboxFixture -DisplayName 'Room One' -UserPrincipalName '' -PrimarySmtpAddress 'room1@contoso.com')
        )
        $state.InboxRules = @{
            'bob@contoso.com'   = @(
                (Get-InboxRuleFixture -Name 'Fwd copy' -ForwardTo @('Partner [SMTP:partner@fabrikam.com]')),
                (Get-InboxRuleFixture -Name 'Attach' -ForwardAsAttachmentTo @('Archive [SMTP:archive@contoso.com]')),
                (Get-InboxRuleFixture -Name 'Old rule' -Enabled $false -RedirectTo @('Old [SMTP:old@example.org]'))
            )
            'carol@contoso.com' = @(
                (Get-InboxRuleFixture -Name 'Redirect internal' -RedirectTo @('Alice Adams [SMTP:alice@contoso.com]'))
            )
        }
        $state.SweepRules = @{
            'alice@contoso.com' = @(
                [pscustomobject]@{ Name = 'Sweep newsletters'; Enabled = $true; SourceFolder = 'Inbox'; DestinationFolder = 'Newsletters' },
                [pscustomobject]@{ Name = 'Disabled sweep'; Enabled = $false; SourceFolder = 'Inbox'; DestinationFolder = 'Archive' }
            )
        }
        $state.InboxRuleFailures = @{}
        $state.SweepRuleFailures = @{ 'room1@contoso.com' = 'Sweep rules are not supported for this mailbox.' }
        $state.InboxCalls = New-Object 'System.Collections.Generic.List[string]'
        $state.SweepCalls = New-Object 'System.Collections.Generic.List[string]'
    }

    function Register-CommonMock {
        Mock Get-ConnectionInformation {
            if ((Get-TestState).ExoConnected) { [pscustomobject]@{ State = 'Connected'; ConnectionUri = 'https://outlook.office365.com/powershell-liveid/' } }
        }
        Mock Connect-ExchangeOnline { (Get-TestState).ExoConnected = $true }
        Mock Disconnect-ExchangeOnline { }
        Mock Get-EXOMailbox { @((Get-TestState).Mailboxes) }
        Mock Get-Mailbox { @((Get-TestState).Mailboxes) }
        Mock Get-AcceptedDomain { @([pscustomobject]@{ DomainName = 'contoso.com' }, [pscustomobject]@{ DomainName = 'contoso.onmicrosoft.com' }) }
        Mock Get-InboxRule {
            $state = Get-TestState
            $state.InboxCalls.Add([string]$Mailbox)
            if ($state.InboxRuleFailures.ContainsKey([string]$Mailbox)) { throw $state.InboxRuleFailures[[string]$Mailbox] }
            if ($state.InboxRules.ContainsKey([string]$Mailbox)) { return @($state.InboxRules[[string]$Mailbox]) }
            return @()
        }
        Mock Get-SweepRule {
            $state = Get-TestState
            $state.SweepCalls.Add([string]$Mailbox)
            if ($state.SweepRuleFailures.ContainsKey([string]$Mailbox)) { throw $state.SweepRuleFailures[[string]$Mailbox] }
            if ($state.SweepRules.ContainsKey([string]$Mailbox)) { return @($state.SweepRules[[string]$Mailbox]) }
            return @()
        }
    }

    function Invoke-FwdChkScript {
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
        $script:runRows = @($all | Where-Object { $_ -is [pscustomobject] -and $_.PSObject.Properties['FindingType'] })
        $script:runWarnings = @($all | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { [string]$_ })
        $script:runInfo = @($all | Where-Object { $_ -is [System.Management.Automation.InformationRecord] } | ForEach-Object { [string]$_ })
        $script:runErrors = @($all | Where-Object { $_ -is [System.Management.Automation.ErrorRecord] } | ForEach-Object { [string]$_ })
        return $global:LASTEXITCODE
    }
}

AfterAll {
    foreach ($fn in $script:createdStubs) {
        Remove-Item "Function:\$fn" -ErrorAction SilentlyContinue
    }
    [System.AppDomain]::CurrentDomain.SetData('ExoFwdChkTests', $null)
    if ($script:tempRoot -and (Test-Path -LiteralPath $script:tempRoot)) { Remove-Item -LiteralPath $script:tempRoot -Recurse -Force }
}

Describe 'o365-exo-fwd-chk.ps1 file and help' {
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
        (Get-Help $script:scriptPath -Full | Out-String) | Should -Match 'Report-email-forwards'
    }

    It 'documents every parameter in Get-Help' {
        $helpText = Get-Help $script:scriptPath -Full | Out-String -Width 250
        $helpText | Should -Match 'SYNOPSIS'
        foreach ($p in 'Identity', 'Mailbox', 'CsvPath', 'CsvFile', 'JsonPath', 'LogPath', 'LogFile', 'Force', 'SkipInboxRules', 'SkipSweepRules', 'IncludeDisabledRules', 'VerboseOutput', 'PassThru', 'NoConnect', 'KeepConnected', 'FailOnFindings') {
            $helpText | Should -Match ('-' + $p)
        }
        foreach ($s in 'Mailbox forwarding', 'Inbox rule forward', 'Inbox rule redirect', 'Sweep rule', 'Inbox rule error', 'Sweep rule error') {
            $helpText | Should -Match $s
        }
    }

    It 'has advanced function binding and no Clear-Host, Write-Host, Start-Transcript or Set-Content' {
        $script:ast.ParamBlock.Attributes.TypeName.Name | Should -Contain 'CmdletBinding'
        $script:text | Should -Match 'Set-StrictMode -Version Latest'
        $commands = @($script:ast.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() })
        foreach ($bad in 'Clear-Host', 'Write-Host', 'Start-Transcript', 'Set-Content', 'Add-Content', 'Set-Mailbox', 'Set-InboxRule', 'Remove-InboxRule', 'Disable-InboxRule') {
            $commands | Should -Not -Contain $bad
        }
    }

    It 'does not contain hardcoded backslash paths' {
        $script:text | Should -Not -Match ([regex]::Escape('..') + [regex]::Escape('\'))
    }

    It 'produces no PSScriptAnalyzer findings' {
        $findings = @(Invoke-ScriptAnalyzer -Path $script:scriptPath)
        ($findings | ForEach-Object { "$($_.RuleName) line $($_.Line)" }) -join '; ' | Should -BeNullOrEmpty
    }
}

Describe 'Forwarding detection' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'reports mailbox forwarding, inbox rule forwards, redirects and sweep rules' {
        Invoke-FwdChkScript | Should -Be 1
        $types = @($script:runRows | ForEach-Object { "$($_.Mailbox)|$($_.FindingType)" })
        $types | Should -Contain 'Alice Adams|Mailbox forwarding'
        $types | Should -Contain 'Alice Adams|Sweep rule'
        $types | Should -Contain 'Bob Brown|Inbox rule forward'
        $types | Should -Contain 'Bob Brown|Inbox rule forward as attachment'
        $types | Should -Contain 'Carol Clark|Mailbox forwarding'
        $types | Should -Contain 'Carol Clark|Inbox rule redirect'
    }

    It 'strips the smtp prefix and records whether a copy is kept' {
        $null = Invoke-FwdChkScript
        $alice = $script:runRows | Where-Object { $_.Mailbox -eq 'Alice Adams' -and $_.FindingType -eq 'Mailbox forwarding' }
        $alice.Target | Should -Be 'ext@example.net'
        $alice.Detail | Should -Match 'keeps a copy'
        $alice.External | Should -BeTrue
        $carol = $script:runRows | Where-Object { $_.Mailbox -eq 'Carol Clark' -and $_.FindingType -eq 'Mailbox forwarding' }
        $carol.Target | Should -Be 'Bob Brown'
        $carol.Detail | Should -Match 'without keeping a copy'
        $carol.External | Should -BeNullOrEmpty
    }

    It 'extracts SMTP addresses from inbox rule recipients and flags external targets' {
        $null = Invoke-FwdChkScript
        $bob = $script:runRows | Where-Object { $_.RuleName -eq 'Fwd copy' }
        $bob.Target | Should -Be 'partner@fabrikam.com'
        $bob.External | Should -BeTrue
        $bob.RuleEnabled | Should -BeTrue
        $attach = $script:runRows | Where-Object { $_.RuleName -eq 'Attach' }
        $attach.Target | Should -Be 'archive@contoso.com'
        $attach.External | Should -BeFalse
        $redirect = $script:runRows | Where-Object { $_.RuleName -eq 'Redirect internal' }
        $redirect.FindingType | Should -Be 'Inbox rule redirect'
        $redirect.Target | Should -Be 'alice@contoso.com'
    }

    It 'skips disabled rules by default' {
        $null = Invoke-FwdChkScript
        @($script:runRows | Where-Object { $_.RuleName -eq 'Old rule' }).Count | Should -Be 0
        @($script:runRows | Where-Object { $_.RuleName -eq 'Disabled sweep' }).Count | Should -Be 0
    }

    It 'reports disabled rules with -IncludeDisabledRules' {
        $null = Invoke-FwdChkScript -Parameters @{ IncludeDisabledRules = $true }
        $old = $script:runRows | Where-Object { $_.RuleName -eq 'Old rule' }
        $old.FindingType | Should -Be 'Inbox rule redirect'
        $old.RuleEnabled | Should -BeFalse
        $old.Detail | Should -Match 'disabled'
        ($script:runRows | Where-Object { $_.RuleName -eq 'Disabled sweep' }).Detail | Should -Be 'Sweep rule disabled'
    }

    It 'reports sweep rule source and destination folders' {
        $null = Invoke-FwdChkScript
        $sweep = $script:runRows | Where-Object { $_.RuleName -eq 'Sweep newsletters' }
        $sweep.Target | Should -Be 'Inbox -> Newsletters'
        $sweep.UPN | Should -Be 'alice@contoso.com'
    }

    It 'records a sweep rule read error as a row and warning, and continues' {
        Invoke-FwdChkScript | Should -Be 1
        $err = @($script:runRows | Where-Object { $_.FindingType -eq 'Sweep rule error' })
        $err.Count | Should -Be 1
        $err[0].PrimarySmtpAddress | Should -Be 'room1@contoso.com'
        $err[0].Detail | Should -Match 'not supported'
        ($script:runWarnings -join ' ') | Should -Match 'Could not read sweep rules for Room One'
        (Get-TestState).SweepCalls.Count | Should -Be 4
    }

    It 'records an inbox rule read error without aborting the other mailboxes' {
        (Get-TestState).InboxRuleFailures['bob@contoso.com'] = 'Access denied to mailbox.'
        Invoke-FwdChkScript | Should -Be 1
        $err = @($script:runRows | Where-Object { $_.FindingType -eq 'Inbox rule error' })
        $err.Count | Should -Be 1
        $err[0].Mailbox | Should -Be 'Bob Brown'
        @($script:runRows | Where-Object { $_.Mailbox -eq 'Carol Clark' }).Count | Should -Be 2
        ($script:runWarnings -join ' ') | Should -Match 'Access denied'
    }

    It 'reads rules by primary SMTP address when the UPN is blank' {
        $null = Invoke-FwdChkScript
        (Get-TestState).InboxCalls | Should -Contain 'room1@contoso.com'
    }

    It 'requests forwarding properties from Get-EXOMailbox' {
        $null = Invoke-FwdChkScript
        Should -Invoke Get-EXOMailbox -Times 1 -Exactly -ParameterFilter {
            $ResultSize -eq 'Unlimited' -and $Properties -contains 'ForwardingSmtpAddress' -and $Properties -contains 'DeliverToMailboxAndForward'
        }
    }

    It 'exits 0 when there are no read errors' {
        (Get-TestState).SweepRuleFailures.Clear()
        Invoke-FwdChkScript | Should -Be 0
    }

    It 'exits 2 with -FailOnFindings when findings exist and there are no read errors' {
        (Get-TestState).SweepRuleFailures.Clear()
        Invoke-FwdChkScript -Parameters @{ FailOnFindings = $true } | Should -Be 2
    }

    It 'exits 0 with -FailOnFindings when nothing is found' {
        $state = Get-TestState
        $state.SweepRuleFailures.Clear()
        $state.Mailboxes = @((Get-MailboxFixture -DisplayName 'Clean User' -UserPrincipalName 'clean@contoso.com'))
        Invoke-FwdChkScript -Parameters @{ FailOnFindings = $true } | Should -Be 0
        $script:runRows.Count | Should -Be 0
    }

    It 'handles zero mailboxes' {
        (Get-TestState).Mailboxes = @()
        Invoke-FwdChkScript | Should -Be 0
        $script:runError | Should -BeNullOrEmpty
        $script:runRows.Count | Should -Be 0
    }

    It 'limits the run with -Identity' {
        $null = Invoke-FwdChkScript -Parameters @{ Identity = 'bob@contoso.com' }
        @($script:runRows | Where-Object { $_.Mailbox -ne 'Bob Brown' }).Count | Should -Be 0
        (Get-TestState).InboxCalls.Count | Should -Be 1
    }

    It 'accepts -Mailbox as an alias of -Identity and matches display name' {
        $null = Invoke-FwdChkScript -Parameters @{ Mailbox = 'Carol Clark' }
        $script:runRows.Count | Should -Be 2
        @($script:runRows | Where-Object { $_.Mailbox -ne 'Carol Clark' }).Count | Should -Be 0
    }

    It 'warns when -Identity matches nothing' {
        Invoke-FwdChkScript -Parameters @{ Identity = 'nobody@contoso.com' } | Should -Be 0
        ($script:runWarnings -join ' ') | Should -Match 'No mailbox matched'
    }

    It 'skips inbox and sweep rule checks on request' {
        Invoke-FwdChkScript -Parameters @{ SkipInboxRules = $true; SkipSweepRules = $true } | Should -Be 0
        Should -Invoke Get-InboxRule -Times 0 -Exactly
        Should -Invoke Get-SweepRule -Times 0 -Exactly
        @($script:runRows | Where-Object { $_.FindingType -eq 'Mailbox forwarding' }).Count | Should -Be 2
    }

    It 'shows per-mailbox progress with -VerboseOutput' {
        $null = Invoke-FwdChkScript -Parameters @{ VerboseOutput = $true }
        ($script:runInfo -join ' ') | Should -Match 'Checking Bob Brown'
    }

    It 'writes the summary to the information stream' {
        $null = Invoke-FwdChkScript
        $info = $script:runInfo -join "`n"
        $info | Should -Match 'Mailboxes checked = 4'
        $info | Should -Match 'Mailbox forwarding \(forward and keep copy\) = 1'
        $info | Should -Match 'Sweep rule retrieval errors = 1'
    }

    It 'accepts -PassThru' {
        $null = Invoke-FwdChkScript -Parameters @{ PassThru = $true }
        $script:runRows.Count | Should -BeGreaterThan 0
    }
}

Describe 'File output' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
        $script:outDir = Join-Path -Path $script:tempRoot -ChildPath ([guid]::NewGuid().ToString('N'))
        $null = New-Item -Path $script:outDir -ItemType Directory
    }

    It 'writes no files by default and does not create a log next to the script' {
        $scriptDir = Split-Path -Parent $script:scriptPath
        $before = @(Get-ChildItem -LiteralPath $scriptDir -Force | Select-Object -ExpandProperty Name)
        $null = Invoke-FwdChkScript
        $after = @(Get-ChildItem -LiteralPath $scriptDir -Force | Select-Object -ExpandProperty Name)
        @(Compare-Object -ReferenceObject $before -DifferenceObject $after).Count | Should -Be 0
    }

    It 'writes CSV with -CsvPath and keeps the pipeline output' {
        $csv = Join-Path -Path $script:outDir -ChildPath 'findings.csv'
        $null = Invoke-FwdChkScript -Parameters @{ CsvPath = $csv }
        Test-Path -LiteralPath $csv | Should -BeTrue
        $rows = @(Import-Csv -LiteralPath $csv)
        $rows.Count | Should -Be $script:runRows.Count
        $rows[0].PSObject.Properties.Name | Should -Contain 'FindingType'
        $bytes = [System.IO.File]::ReadAllBytes($csv)
        $bytes[0] | Should -Be 0xEF
    }

    It 'accepts -CsvFile as an alias of -CsvPath' {
        $csv = Join-Path -Path $script:outDir -ChildPath 'alias.csv'
        $null = Invoke-FwdChkScript -Parameters @{ CsvFile = $csv }
        Test-Path -LiteralPath $csv | Should -BeTrue
    }

    It 'writes a CSV header only when there are no findings' {
        (Get-TestState).Mailboxes = @()
        $csv = Join-Path -Path $script:outDir -ChildPath 'empty.csv'
        Invoke-FwdChkScript -Parameters @{ CsvPath = $csv } | Should -Be 0
        $lines = @(Get-Content -LiteralPath $csv)
        $lines.Count | Should -Be 1
        $lines[0] | Should -Match 'FindingType'
    }

    It 'writes JSON with -JsonPath' {
        $json = Join-Path -Path $script:outDir -ChildPath 'findings.json'
        $null = Invoke-FwdChkScript -Parameters @{ JsonPath = $json }
        $parsed = @(Get-Content -LiteralPath $json -Raw | ConvertFrom-Json)
        $parsed.Count | Should -Be $script:runRows.Count
        @($parsed | Where-Object { $_.FindingType -eq 'Sweep rule error' }).Count | Should -Be 1
    }

    It 'writes a JSON array when there are no findings' {
        (Get-TestState).Mailboxes = @()
        $json = Join-Path -Path $script:outDir -ChildPath 'empty.json'
        $null = Invoke-FwdChkScript -Parameters @{ JsonPath = $json }
        (Get-Content -LiteralPath $json -Raw).Trim() | Should -Be '[]'
    }

    It 'writes a timestamped log with -LogPath and accepts -LogFile' {
        $log = Join-Path -Path $script:outDir -ChildPath 'run.log'
        $null = Invoke-FwdChkScript -Parameters @{ LogFile = $log }
        $text = Get-Content -LiteralPath $log -Raw
        $text | Should -Match '\[\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}\] Email forwarding check v2.0 - started'
        $text | Should -Match 'Total findings'
    }

    It 'refuses to overwrite an existing output file unless -Force is used' {
        $csv = Join-Path -Path $script:outDir -ChildPath 'exists.csv'
        Set-Content -LiteralPath $csv -Value 'keep me'
        Invoke-FwdChkScript -Parameters @{ CsvPath = $csv } | Should -Be 1
        (Get-Content -LiteralPath $csv -Raw).Trim() | Should -Be 'keep me'
        ($script:runErrors -join ' ') | Should -Match 'already exists'
        Should -Invoke Get-EXOMailbox -Times 0 -Exactly

        $null = Invoke-FwdChkScript -Parameters @{ CsvPath = $csv; Force = $true }
        (Get-Content -LiteralPath $csv -Raw) | Should -Match 'FindingType'
    }

    It 'fails clearly when the output folder does not exist' {
        $csv = Join-Path -Path (Join-Path -Path $script:outDir -ChildPath 'missing') -ChildPath 'x.csv'
        Invoke-FwdChkScript -Parameters @{ CsvPath = $csv } | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'does not exist'
    }
}

Describe 'Session handling' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'reuses an existing Exchange Online session and leaves it connected' {
        $null = Invoke-FwdChkScript
        Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 0 -Exactly
    }

    It 'connects when there is no session and disconnects the session it opened' {
        (Get-TestState).ExoConnected = $false
        $null = Invoke-FwdChkScript
        Should -Invoke Connect-ExchangeOnline -Times 1 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 1 -Exactly
    }

    It 'keeps a session it opened with -KeepConnected' {
        (Get-TestState).ExoConnected = $false
        $null = Invoke-FwdChkScript -Parameters @{ KeepConnected = $true }
        Should -Invoke Connect-ExchangeOnline -Times 1 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 0 -Exactly
    }

    It 'disconnects a session it opened even when reading mailboxes fails' {
        (Get-TestState).ExoConnected = $false
        Mock Get-EXOMailbox { throw 'boom' }
        Invoke-FwdChkScript | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'Could not read mailboxes'
        Should -Invoke Disconnect-ExchangeOnline -Times 1 -Exactly
    }

    It 'stops with exit 1 and does not sign in when -NoConnect is used without a session' {
        (Get-TestState).ExoConnected = $false
        Invoke-FwdChkScript -Parameters @{ NoConnect = $true } | Should -Be 1
        Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
        ($script:runErrors -join ' ') | Should -Match 'NoConnect'
    }

    It 'runs with -NoConnect when a session exists' {
        (Get-TestState).SweepRuleFailures.Clear()
        Invoke-FwdChkScript -Parameters @{ NoConnect = $true } | Should -Be 0
        Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
    }
}
