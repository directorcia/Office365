#requires -Version 5.1
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline Pester 5 tests for o365-atp-timer.ps1 (v2.0).
.DESCRIPTION
    Exchange Online calls are mocked, so the tests need no tenant, network or signed-in session.
    Stand-in commands are defined when the ExchangeOnlineManagement module is not loaded.
    No test omits -RecipientAddress in a way that could prompt, and Read-Host is stubbed to throw.
.EXAMPLE
    Invoke-Pester -Path ./tests/o365-atp-timer.Tests.ps1
#>

BeforeAll {
    [System.AppDomain]::CurrentDomain.SetData('AtpTimerTests', @{})
    function Get-TestState { return [System.AppDomain]::CurrentDomain.GetData('AtpTimerTests') }

    $repoScript = Join-Path -Path (Split-Path -Parent $PSScriptRoot) -ChildPath 'o365-atp-timer.ps1'
    $localScript = Join-Path -Path $PSScriptRoot -ChildPath 'o365-atp-timer.ps1'
    $script:scriptPath = if (Test-Path -LiteralPath $repoScript) { $repoScript } else { $localScript }
    $script:wikiUrl = 'https://github.com/directorcia/Office365/wiki/ATP-Safe-Attachments-Processing-Time'
    $script:stubNames = @(
        'Get-ConnectionInformation', 'Connect-ExchangeOnline', 'Disconnect-ExchangeOnline', 'Get-OrganizationConfig',
        'Get-MessageTraceV2', 'Get-MessageTrace', 'Get-MessageTraceDetailV2', 'Get-MessageTraceDetail'
    )
    $script:createdStubs = New-Object 'System.Collections.Generic.List[string]'

    Import-Module ExchangeOnlineManagement -ErrorAction SilentlyContinue

    $stubs = @{
        'Get-ConnectionInformation' = { [CmdletBinding()] param() }
        'Connect-ExchangeOnline'    = { [CmdletBinding()] param([switch]$ShowBanner) $null = $ShowBanner }
        'Disconnect-ExchangeOnline' = { [CmdletBinding()] param() }
        'Get-OrganizationConfig'    = { [CmdletBinding()] param() }
        'Get-MessageTraceV2'        = {
            [CmdletBinding()] param([datetime]$StartDate, [datetime]$EndDate, [int]$ResultSize, [string]$StartingRecipientAddress, [string[]]$RecipientAddress)
            $null = $StartDate, $EndDate, $ResultSize, $StartingRecipientAddress, $RecipientAddress
        }
        'Get-MessageTrace'          = {
            [CmdletBinding()] param([datetime]$StartDate, [datetime]$EndDate, [int]$Page, [int]$PageSize, [string[]]$RecipientAddress)
            $null = $StartDate, $EndDate, $Page, $PageSize, $RecipientAddress
        }
        'Get-MessageTraceDetailV2'  = { [CmdletBinding()] param([string]$MessageTraceId, [string]$RecipientAddress) $null = $MessageTraceId, $RecipientAddress }
        'Get-MessageTraceDetail'    = { [CmdletBinding()] param([string]$MessageTraceId, [string]$RecipientAddress) $null = $MessageTraceId, $RecipientAddress }
    }
    foreach ($name in $script:stubNames) {
        if (-not (Get-Command -Name $name -ErrorAction SilentlyContinue)) {
            Set-Item -Path ('Function:\global:' + $name) -Value $stubs[$name]
            $script:createdStubs.Add($name)
        }
    }
    # Guard against a prompt: if the script ever calls Read-Host in these tests it fails instead of waiting.
    $script:readHostExisted = $null -ne (Get-Item -Path 'Function:\global:Read-Host' -ErrorAction SilentlyContinue)
    Set-Item -Path 'Function:\global:Read-Host' -Value { [CmdletBinding()] param([string]$Prompt) $null = $Prompt; throw 'Read-Host was called' }

    $script:tempRoot = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ('atptimer-' + [guid]::NewGuid().ToString('N'))
    $null = New-Item -Path $script:tempRoot -ItemType Directory -Force

    function Get-Utc {
        param([string]$Text)
        return [datetime]::SpecifyKind([datetime]$Text, [System.DateTimeKind]::Utc)
    }

    function Get-TraceFixture {
        param([string]$MessageTraceId, [datetime]$Received, [string]$Subject, [string]$RecipientAddress = 'user@contoso.com', [string]$SenderAddress = 'sender@contoso.com', [string]$Status = 'Delivered')
        return [pscustomobject]@{
            MessageTraceId   = $MessageTraceId
            Received         = $Received
            Subject          = $Subject
            RecipientAddress = $RecipientAddress
            SenderAddress    = $SenderAddress
            Status           = $Status
        }
    }

    function Get-DetailFixture {
        param([datetime]$Date, [string]$EventName, [string]$Detail = '', [string]$Action = '')
        return [pscustomobject]@{ Date = $Date; Event = $EventName; Action = $Action; Detail = $Detail }
    }

    function Initialize-FakeTenant {
        $state = Get-TestState
        $state.Clear()
        $state.ExoConnected = $true
        $state.Traces = @(
            (Get-TraceFixture -MessageTraceId 'trace-attach' -Received (Get-Utc '2026-12-29 01:00:00') -Subject 'With attachment'),
            (Get-TraceFixture -MessageTraceId 'trace-plain' -Received (Get-Utc '2026-12-29 00:59:00') -Subject 'No attachment'),
            (Get-TraceFixture -MessageTraceId 'trace-legacy' -Received (Get-Utc '2026-12-29 00:58:00') -Subject 'Legacy event')
        )
        $state.Details = @{
            'trace-attach' = @(
                (Get-DetailFixture -Date (Get-Utc '2026-12-29 01:01:30') -EventName 'Deliver' -Detail 'The message was successfully delivered.'),
                (Get-DetailFixture -Date (Get-Utc '2026-12-29 01:00:00') -EventName 'Receive' -Detail 'Message received'),
                (Get-DetailFixture -Date (Get-Utc '2026-12-29 01:00:05') -EventName 'Defer' -Detail 'Reason: [ATP][Scan in progress] Message waiting for detonation result')
            )
            'trace-plain'  = @(
                (Get-DetailFixture -Date (Get-Utc '2026-12-29 00:59:00') -EventName 'Receive' -Detail 'Message received'),
                (Get-DetailFixture -Date (Get-Utc '2026-12-29 00:59:02') -EventName 'Deliver' -Detail 'The message was successfully delivered.')
            )
            'trace-legacy' = @(
                (Get-DetailFixture -Date (Get-Utc '2026-12-29 00:58:00') -EventName 'Receive' -Detail 'Message received'),
                (Get-DetailFixture -Date (Get-Utc '2026-12-29 00:58:10') -EventName 'Advanced Threat Protection' -Detail 'Scanned'),
                (Get-DetailFixture -Date (Get-Utc '2026-12-29 00:58:40') -EventName 'Deliver' -Detail 'The message was successfully delivered.')
            )
        }
        $state.DetailFailures = @{}
        $state.V2Calls = New-Object 'System.Collections.Generic.List[object]'
        $state.LegacyCalls = 0
        $state.DetailV2Calls = New-Object 'System.Collections.Generic.List[string]'
        $state.DetailLegacyCalls = 0
        $state.FailTrace = $false
    }

    function Register-CommonMock {
        Mock Get-ConnectionInformation {
            if ((Get-TestState).ExoConnected) { [pscustomobject]@{ State = 'Connected'; ConnectionUri = 'https://outlook.office365.com/powershell-liveid/' } }
        }
        Mock Connect-ExchangeOnline { (Get-TestState).ExoConnected = $true }
        Mock Disconnect-ExchangeOnline { }
        Mock Get-MessageTraceV2 {
            $state = Get-TestState
            $state.V2Calls.Add([pscustomobject]@{ StartDate = $StartDate; EndDate = $EndDate; ResultSize = $ResultSize; RecipientAddress = $RecipientAddress })
            if ($state.FailTrace) { throw 'trace service unavailable' }
            return @($state.Traces)
        }
        Mock Get-MessageTrace {
            (Get-TestState).LegacyCalls++
            return @((Get-TestState).Traces)
        }
        Mock Get-MessageTraceDetailV2 {
            $state = Get-TestState
            $state.DetailV2Calls.Add([string]$MessageTraceId)
            if ($state.DetailFailures.ContainsKey([string]$MessageTraceId)) { throw $state.DetailFailures[[string]$MessageTraceId] }
            if ($state.Details.ContainsKey([string]$MessageTraceId)) { return @($state.Details[[string]$MessageTraceId]) }
            return @()
        }
        Mock Get-MessageTraceDetail {
            (Get-TestState).DetailLegacyCalls++
            $state = Get-TestState
            if ($state.Details.ContainsKey([string]$MessageTraceId)) { return @($state.Details[[string]$MessageTraceId]) }
            return @()
        }
    }

    function Invoke-AtpTimerScript {
        param([hashtable]$Parameters = @{ RecipientAddress = 'user@contoso.com' })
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
        $script:runRows = @($all | Where-Object { $_ -is [pscustomobject] -and $_.PSObject.Properties['AtpScanned'] })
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
    if (-not $script:readHostExisted) { Remove-Item 'Function:\Read-Host' -ErrorAction SilentlyContinue }
    [System.AppDomain]::CurrentDomain.SetData('AtpTimerTests', $null)
    if ($script:tempRoot -and (Test-Path -LiteralPath $script:tempRoot)) { Remove-Item -LiteralPath $script:tempRoot -Recurse -Force }
}

Describe 'o365-atp-timer.ps1 file and help' {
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
        (Get-Help $script:scriptPath -Full | Out-String) | Should -Match 'ATP-Safe-Attachments-Processing-Time'
    }

    It 'documents every parameter in Get-Help' {
        $help = Get-Help $script:scriptPath -Full
        $help.Synopsis | Should -Match 'Safe Attachments'
        $names = @($help.parameters.parameter | ForEach-Object { $_.name })
        foreach ($p in 'RecipientAddress', 'Hours', 'IncludeAllMessages', 'CsvPath', 'JsonPath', 'LogPath', 'Force', 'UseLegacyCmdlets', 'NoLegacyFallback', 'PassThru', 'NoConnect', 'KeepConnected') {
            $names | Should -Contain $p
        }
    }

    It 'has advanced function binding and no Clear-Host, Write-Host or tenant write cmdlets' {
        $script:ast.ParamBlock.Attributes.TypeName.Name | Should -Contain 'CmdletBinding'
        $script:text | Should -Match 'Set-StrictMode -Version Latest'
        $commands = @($script:ast.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() })
        foreach ($bad in 'Clear-Host', 'Write-Host', 'Start-Transcript') {
            $commands | Should -Not -Contain $bad
        }
        @($commands | Where-Object { $_ -match '^(Set|New|Remove|Add|Enable|Disable)-' -and $_ -notmatch '^(Set-(StrictMode|Item)|New-Object)$' }).Count | Should -Be 0
    }

    It 'produces no PSScriptAnalyzer findings' {
        $findings = @(Invoke-ScriptAnalyzer -Path $script:scriptPath)
        ($findings | ForEach-Object { "$($_.RuleName) line $($_.Line)" }) -join '; ' | Should -BeNullOrEmpty
    }
}

Describe 'Safe Attachments timing' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'returns only messages scanned by Safe Attachments and exits 0' {
        Invoke-AtpTimerScript | Should -Be 0
        $script:runRows.Count | Should -Be 2
        @($script:runRows | ForEach-Object { $_.MessageTraceId }) | Should -Be @('trace-attach', 'trace-legacy')
        @($script:runRows | Where-Object { -not $_.AtpScanned }).Count | Should -Be 0
    }

    It 'detects the current [ATP] defer event and the legacy Advanced Threat Protection event' {
        $null = Invoke-AtpTimerScript
        ($script:runRows | Where-Object MessageTraceId -eq 'trace-attach').AtpEvent | Should -Match '\[ATP\]'
        ($script:runRows | Where-Object MessageTraceId -eq 'trace-legacy').AtpEvent | Should -Match 'Advanced Threat Protection'
    }

    It 'measures the time from the first to the last trace event regardless of event order' {
        $null = Invoke-AtpTimerScript
        $attach = $script:runRows | Where-Object MessageTraceId -eq 'trace-attach'
        $attach.TotalSeconds | Should -Be 90
        $attach.TotalMinutes | Should -Be 1.5
        $attach.EventCount | Should -Be 3
        $attach.FirstEventUtc | Should -Be (Get-Utc '2026-12-29 01:00:00')
        $attach.LastEventUtc | Should -Be (Get-Utc '2026-12-29 01:01:30')
        ($script:runRows | Where-Object MessageTraceId -eq 'trace-legacy').TotalSeconds | Should -Be 40
    }

    It 'returns every message with -IncludeAllMessages' {
        Invoke-AtpTimerScript -Parameters @{ RecipientAddress = 'user@contoso.com'; IncludeAllMessages = $true } | Should -Be 0
        $script:runRows.Count | Should -Be 3
        $plain = $script:runRows | Where-Object MessageTraceId -eq 'trace-plain'
        $plain.AtpScanned | Should -BeFalse
        $plain.TotalSeconds | Should -Be 2
    }

    It 'queries the recipient for the last hour by default using Get-MessageTraceV2 in UTC' {
        $null = Invoke-AtpTimerScript
        $call = (Get-TestState).V2Calls[0]
        @($call.RecipientAddress) | Should -Be @('user@contoso.com')
        $call.StartDate.Kind | Should -Be ([System.DateTimeKind]::Utc)
        [math]::Round(($call.EndDate - $call.StartDate).TotalHours) | Should -Be 1
        (Get-TestState).LegacyCalls | Should -Be 0
        (Get-TestState).DetailLegacyCalls | Should -Be 0
    }

    It 'uses the -Hours window' {
        $null = Invoke-AtpTimerScript -Parameters @{ RecipientAddress = 'user@contoso.com'; Hours = 6 }
        $call = (Get-TestState).V2Calls[0]
        [math]::Round(($call.EndDate - $call.StartDate).TotalHours) | Should -Be 6
    }

    It 'reads details once per message trace id' {
        $state = Get-TestState
        $state.Traces = @($state.Traces) + @($state.Traces[0])
        $null = Invoke-AtpTimerScript
        @($state.DetailV2Calls | Where-Object { $_ -eq 'trace-attach' }).Count | Should -Be 1
        $script:runRows.Count | Should -Be 2
    }

    It 'reports when no messages were found' {
        (Get-TestState).Traces = @()
        Invoke-AtpTimerScript | Should -Be 0
        $script:runRows.Count | Should -Be 0
        ($script:runInfo -join "`n") | Should -Match 'No messages were found'
    }

    It 'reports when messages exist but none were scanned by Safe Attachments' {
        $state = Get-TestState
        $state.Traces = @($state.Traces[1])
        Invoke-AtpTimerScript | Should -Be 0
        $script:runRows.Count | Should -Be 0
        ($script:runInfo -join "`n") | Should -Match 'No messages scanned by Safe Attachments'
    }

    It 'writes the average scanning time to the information stream' {
        $null = Invoke-AtpTimerScript
        ($script:runInfo -join "`n") | Should -Match 'average 65\.00 seconds'
    }

    It 'records a detail lookup error, warns, keeps a row and exits 1' {
        (Get-TestState).DetailFailures['trace-attach'] = 'detail service unavailable'
        Invoke-AtpTimerScript | Should -Be 1
        $row = $script:runRows | Where-Object MessageTraceId -eq 'trace-attach'
        $row.DetailLookupError | Should -Match 'detail service unavailable'
        ($script:runWarnings -join ' ') | Should -Match 'Could not read message trace details'
        @($script:runRows | Where-Object MessageTraceId -eq 'trace-legacy').Count | Should -Be 1
    }

    It 'exits 1 when the message trace cannot be read' {
        (Get-TestState).FailTrace = $true
        Invoke-AtpTimerScript | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'Error retrieving message trace'
    }

    It 'uses the legacy cmdlets with -UseLegacyCmdlets' {
        Invoke-AtpTimerScript -Parameters @{ RecipientAddress = 'user@contoso.com'; UseLegacyCmdlets = $true } | Should -Be 0
        (Get-TestState).LegacyCalls | Should -Be 1
        (Get-TestState).DetailLegacyCalls | Should -Be 3
        (Get-TestState).V2Calls.Count | Should -Be 0
        $script:runRows.Count | Should -Be 2
    }
}

Describe 'Recipient address' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'stops with exit 1 without prompting when -RecipientAddress is omitted in a non-interactive session' {
        Invoke-AtpTimerScript -Parameters @{} | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'RecipientAddress'
        ($script:runErrors -join ' ') | Should -Not -Match 'Read-Host was called'
        (Get-TestState).V2Calls.Count | Should -Be 0
    }

    It 'rejects an invalid recipient address' {
        Invoke-AtpTimerScript -Parameters @{ RecipientAddress = 'not-an-address' } | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'not a valid email address'
        (Get-TestState).V2Calls.Count | Should -Be 0
    }
}

Describe 'File output' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'writes CSV with -CsvPath' {
        $path = Join-Path $script:tempRoot 'atp.csv'
        Invoke-AtpTimerScript -Parameters @{ RecipientAddress = 'user@contoso.com'; CsvPath = $path } | Should -Be 0
        $csv = @(Import-Csv -LiteralPath $path)
        $csv.Count | Should -Be 2
        $csv[0].TotalSeconds | Should -Be '90'
    }

    It 'writes JSON and log files' {
        $json = Join-Path $script:tempRoot 'atp.json'
        $log = Join-Path $script:tempRoot 'atp.log'
        Invoke-AtpTimerScript -Parameters @{ RecipientAddress = 'user@contoso.com'; JsonPath = $json; LogPath = $log } | Should -Be 0
        @(Get-Content -LiteralPath $json -Raw | ConvertFrom-Json).Count | Should -Be 2
        (Get-Content -LiteralPath $log -Raw) | Should -Match 'Messages scanned by Safe Attachments'
    }

    It 'writes a header-only CSV when nothing is returned' {
        (Get-TestState).Traces = @()
        $path = Join-Path $script:tempRoot 'atp-empty.csv'
        Invoke-AtpTimerScript -Parameters @{ RecipientAddress = 'user@contoso.com'; CsvPath = $path } | Should -Be 0
        (Get-Content -LiteralPath $path | Select-Object -First 1) | Should -Match 'TotalSeconds'
    }

    It 'does not overwrite an existing file unless -Force is used' {
        $path = Join-Path $script:tempRoot 'atp-exists.csv'
        Set-Content -LiteralPath $path -Value 'keep'
        Invoke-AtpTimerScript -Parameters @{ RecipientAddress = 'user@contoso.com'; CsvPath = $path } | Should -Be 1
        (Get-Content -LiteralPath $path -Raw).Trim() | Should -Be 'keep'
        Invoke-AtpTimerScript -Parameters @{ RecipientAddress = 'user@contoso.com'; CsvPath = $path; Force = $true } | Should -Be 0
        @(Import-Csv -LiteralPath $path).Count | Should -Be 2
    }
}

Describe 'Session handling' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'reuses an existing Exchange Online session and leaves it connected' {
        $null = Invoke-AtpTimerScript
        Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 0 -Exactly
    }

    It 'connects when there is no session and disconnects the session it opened' {
        (Get-TestState).ExoConnected = $false
        $null = Invoke-AtpTimerScript
        Should -Invoke Connect-ExchangeOnline -Times 1 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 1 -Exactly
    }

    It 'keeps a session it opened with -KeepConnected' {
        (Get-TestState).ExoConnected = $false
        $null = Invoke-AtpTimerScript -Parameters @{ RecipientAddress = 'user@contoso.com'; KeepConnected = $true }
        Should -Invoke Connect-ExchangeOnline -Times 1 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 0 -Exactly
    }

    It 'disconnects a session it opened even when the trace fails' {
        (Get-TestState).ExoConnected = $false
        (Get-TestState).FailTrace = $true
        Invoke-AtpTimerScript | Should -Be 1
        Should -Invoke Disconnect-ExchangeOnline -Times 1 -Exactly
    }

    It 'stops with exit 1 and does not sign in when -NoConnect is used without a session' {
        (Get-TestState).ExoConnected = $false
        Invoke-AtpTimerScript -Parameters @{ RecipientAddress = 'user@contoso.com'; NoConnect = $true } | Should -Be 1
        Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
        ($script:runErrors -join ' ') | Should -Match 'NoConnect'
    }
}
