#requires -Version 5.1
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline Pester 5 tests for o365-msgtrace.ps1 (v2.0).
.DESCRIPTION
    Exchange Online calls are mocked, so the tests need no tenant, network or signed-in session.
    Stand-in commands are defined when the ExchangeOnlineManagement module is not loaded.
.EXAMPLE
    Invoke-Pester -Path ./tests/o365-msgtrace.Tests.ps1
#>

BeforeAll {
    [System.AppDomain]::CurrentDomain.SetData('MsgTraceTests', @{})
    function Get-TestState { return [System.AppDomain]::CurrentDomain.GetData('MsgTraceTests') }

    $repoScript = Join-Path -Path (Split-Path -Parent $PSScriptRoot) -ChildPath 'o365-msgtrace.ps1'
    $localScript = Join-Path -Path $PSScriptRoot -ChildPath 'o365-msgtrace.ps1'
    $script:scriptPath = if (Test-Path -LiteralPath $repoScript) { $repoScript } else { $localScript }
    $script:wikiUrl = 'https://github.com/directorcia/Office365/wiki/Exchange-Online-Message-Trace'
    $script:stubNames = @(
        'Get-ConnectionInformation', 'Connect-ExchangeOnline', 'Disconnect-ExchangeOnline', 'Get-OrganizationConfig',
        'Get-MessageTraceV2', 'Get-MessageTrace', 'Out-GridView'
    )
    $script:createdStubs = New-Object 'System.Collections.Generic.List[string]'

    Import-Module ExchangeOnlineManagement -ErrorAction SilentlyContinue

    $stubs = @{
        'Get-ConnectionInformation' = { [CmdletBinding()] param() }
        'Connect-ExchangeOnline'    = { [CmdletBinding()] param([switch]$ShowBanner) $null = $ShowBanner }
        'Disconnect-ExchangeOnline' = { [CmdletBinding()] param() }
        'Get-OrganizationConfig'    = { [CmdletBinding()] param() }
        'Get-MessageTraceV2'        = {
            [CmdletBinding()] param([datetime]$StartDate, [datetime]$EndDate, [int]$ResultSize, [string]$StartingRecipientAddress,
                [string[]]$SenderAddress, [string[]]$RecipientAddress, [string[]]$Status)
            $null = $StartDate, $EndDate, $ResultSize, $StartingRecipientAddress, $SenderAddress, $RecipientAddress, $Status
        }
        'Get-MessageTrace'          = {
            [CmdletBinding()] param([datetime]$StartDate, [datetime]$EndDate, [int]$Page, [int]$PageSize,
                [string[]]$SenderAddress, [string[]]$RecipientAddress, [string[]]$Status)
            $null = $StartDate, $EndDate, $Page, $PageSize, $SenderAddress, $RecipientAddress, $Status
        }
        'Out-GridView'              = { [CmdletBinding()] param([Parameter(ValueFromPipeline)]$InputObject, [string]$Title) process { $null = $InputObject, $Title } }
    }
    foreach ($name in $script:stubNames) {
        if (-not (Get-Command -Name $name -ErrorAction SilentlyContinue)) {
            Set-Item -Path ('Function:\global:' + $name) -Value $stubs[$name]
            $script:createdStubs.Add($name)
        }
    }

    $script:tempRoot = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ('msgtrace-' + [guid]::NewGuid().ToString('N'))
    $null = New-Item -Path $script:tempRoot -ItemType Directory -Force

    function Get-TraceFixture {
        param(
            [datetime]$Received,
            [string]$SenderAddress = 'sender@contoso.com',
            [string]$RecipientAddress = 'user@contoso.com',
            [string]$Subject = 'Test',
            [string]$Status = 'Delivered',
            [string]$MessageTraceId = [guid]::NewGuid().ToString()
        )
        return [pscustomobject]@{
            Received         = [datetime]::SpecifyKind($Received, [System.DateTimeKind]::Utc)
            SenderAddress    = $SenderAddress
            RecipientAddress = $RecipientAddress
            Subject          = $Subject
            Status           = $Status
            ToIP             = ''
            FromIP           = '203.0.113.10'
            Size             = 1234
            MessageId        = '<id@contoso.com>'
            MessageTraceId   = $MessageTraceId
        }
    }

    function Initialize-FakeTenant {
        $state = Get-TestState
        $state.Clear()
        $state.ExoConnected = $true
        $base = [datetime]::SpecifyKind([datetime]'2026-12-29 00:00:00', [System.DateTimeKind]::Utc)
        $state.Records = @(
            (Get-TraceFixture -Received $base.AddMinutes(-10) -SenderAddress 'alice@contoso.com' -RecipientAddress 'bob@contoso.com' -Status 'Delivered' -Subject 'One'),
            (Get-TraceFixture -Received $base.AddMinutes(-20) -SenderAddress 'alice@contoso.com' -RecipientAddress 'carol@contoso.com' -Status 'Failed' -Subject 'Two'),
            (Get-TraceFixture -Received $base.AddMinutes(-30) -SenderAddress 'dave@contoso.com' -RecipientAddress 'bob@contoso.com' -Status 'Delivered' -Subject 'Three')
        )
        $state.V2Calls = New-Object 'System.Collections.Generic.List[object]'
        $state.LegacyCalls = New-Object 'System.Collections.Generic.List[object]'
        $state.GridCalls = 0
        $state.FailV2 = $false
    }

    function Register-CommonMock {
        Mock Get-ConnectionInformation {
            if ((Get-TestState).ExoConnected) { [pscustomobject]@{ State = 'Connected'; ConnectionUri = 'https://outlook.office365.com/powershell-liveid/' } }
        }
        Mock Connect-ExchangeOnline { (Get-TestState).ExoConnected = $true }
        Mock Disconnect-ExchangeOnline { }
        Mock Get-MessageTraceV2 {
            $state = Get-TestState
            $state.V2Calls.Add([pscustomobject]@{ StartDate = $StartDate; EndDate = $EndDate; ResultSize = $ResultSize; StartingRecipientAddress = $StartingRecipientAddress; RecipientAddress = $RecipientAddress; SenderAddress = $SenderAddress; Status = $Status })
            if ($state.FailV2) { throw 'trace service unavailable' }
            $records = @($state.Records)
            if ($RecipientAddress) { $records = @($records | Where-Object { $RecipientAddress -contains $_.RecipientAddress }) }
            if ($SenderAddress) { $records = @($records | Where-Object { $SenderAddress -contains $_.SenderAddress }) }
            if ($Status) { $records = @($records | Where-Object { $Status -contains $_.Status }) }
            return $records
        }
        Mock Get-MessageTrace {
            $state = Get-TestState
            $state.LegacyCalls.Add([pscustomobject]@{ Page = $Page; PageSize = $PageSize })
            return @($state.Records)
        }
        Mock Out-GridView { (Get-TestState).GridCalls++ }
    }

    function Invoke-MsgTraceScript {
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
        $script:runRows = @($all | Where-Object { $_ -is [pscustomobject] -and $_.PSObject.Properties['MessageTraceId'] -and $_.PSObject.Properties['ReceivedUtc'] })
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
    [System.AppDomain]::CurrentDomain.SetData('MsgTraceTests', $null)
    if ($script:tempRoot -and (Test-Path -LiteralPath $script:tempRoot)) { Remove-Item -LiteralPath $script:tempRoot -Recurse -Force }
}

Describe 'o365-msgtrace.ps1 file and help' {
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
        (Get-Help $script:scriptPath -Full | Out-String) | Should -Match 'Exchange-Online-Message-Trace'
    }

    It 'documents every parameter in Get-Help' {
        $help = Get-Help $script:scriptPath -Full
        $help.Synopsis | Should -Match 'message trace'
        $names = @($help.parameters.parameter | ForEach-Object { $_.name })
        foreach ($p in 'Hours', 'SenderAddress', 'RecipientAddress', 'Status', 'ExportPath', 'JsonPath', 'LogPath', 'Force', 'GridView', 'NoGridView', 'UseLegacyCmdlets', 'NoLegacyFallback', 'PassThru', 'NoConnect', 'KeepConnected') {
            $names | Should -Contain $p
        }
        (Get-Command $script:scriptPath).Parameters['ExportPath'].Aliases | Should -Contain 'CsvPath'
        (Get-Command $script:scriptPath).Parameters['Hours'].Aliases.Count | Should -Be 0
    }

    It 'has advanced function binding and no Clear-Host, Write-Host, Out-GridView by default, or write cmdlets' {
        $script:ast.ParamBlock.Attributes.TypeName.Name | Should -Contain 'CmdletBinding'
        $script:text | Should -Match 'Set-StrictMode -Version Latest'
        $commands = @($script:ast.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() })
        foreach ($bad in 'Clear-Host', 'Write-Host', 'Start-Transcript', 'Read-Host') {
            $commands | Should -Not -Contain $bad
        }
        @($commands | Where-Object { $_ -match '^(Set|New|Remove|Add|Enable|Disable)-' -and $_ -notmatch '^(Set-(StrictMode|Item)|New-Object)$' }).Count | Should -Be 0
    }

    It 'produces no PSScriptAnalyzer findings' {
        $findings = @(Invoke-ScriptAnalyzer -Path $script:scriptPath)
        ($findings | ForEach-Object { "$($_.RuleName) line $($_.Line)" }) -join '; ' | Should -BeNullOrEmpty
    }
}

Describe 'Message trace results' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'returns one object per traced message with the expected columns and exits 0' {
        Invoke-MsgTraceScript | Should -Be 0
        $script:runRows.Count | Should -Be 3
        $names = @($script:runRows[0].PSObject.Properties.Name)
        foreach ($c in 'Received', 'ReceivedUtc', 'SenderAddress', 'RecipientAddress', 'Subject', 'Status', 'ToIP', 'FromIP', 'Size', 'MessageId', 'MessageTraceId') {
            $names | Should -Contain $c
        }
    }

    It 'sorts results by received time, newest first, and keeps UTC separately' {
        $null = Invoke-MsgTraceScript
        @($script:runRows | ForEach-Object { $_.Subject }) | Should -Be @('One', 'Two', 'Three')
        $script:runRows[0].ReceivedUtc.Kind | Should -Be ([System.DateTimeKind]::Utc)
        $script:runRows[0].Received | Should -Be $script:runRows[0].ReceivedUtc.ToLocalTime()
    }

    It 'queries Get-MessageTraceV2 with a UTC window of the requested hours and ResultSize 5000' {
        $null = Invoke-MsgTraceScript -Parameters @{ Hours = 24 }
        $calls = (Get-TestState).V2Calls
        $calls.Count | Should -Be 1
        $calls[0].ResultSize | Should -Be 5000
        $calls[0].StartDate.Kind | Should -Be ([System.DateTimeKind]::Utc)
        [math]::Round(($calls[0].EndDate - $calls[0].StartDate).TotalHours) | Should -Be 24
        (Get-TestState).LegacyCalls.Count | Should -Be 0
    }

    It 'uses 48 hours by default' {
        $null = Invoke-MsgTraceScript
        $call = (Get-TestState).V2Calls[0]
        [math]::Round(($call.EndDate - $call.StartDate).TotalHours) | Should -Be 48
    }

    It 'passes sender, recipient and status filters to the cmdlet' {
        Invoke-MsgTraceScript -Parameters @{ RecipientAddress = 'bob@contoso.com'; Status = 'Delivered' } | Should -Be 0
        $script:runRows.Count | Should -Be 2
        $call = (Get-TestState).V2Calls[0]
        @($call.RecipientAddress) | Should -Be @('bob@contoso.com')
        @($call.Status) | Should -Be @('Delivered')
    }

    It 'writes the status breakdown and top senders to the information stream' {
        $null = Invoke-MsgTraceScript
        ($script:runInfo -join "`n") | Should -Match 'Retrieved 3 message'
        ($script:runInfo -join "`n") | Should -Match 'Delivered: 2'
        ($script:runInfo -join "`n") | Should -Match 'alice@contoso.com: 2'
    }

    It 'reports no messages and exits 0 when the trace is empty' {
        (Get-TestState).Records = @()
        Invoke-MsgTraceScript | Should -Be 0
        $script:runRows.Count | Should -Be 0
        ($script:runInfo -join "`n") | Should -Match 'No messages found'
    }

    It 'stops with exit 1 when the hours value is outside 1 to 240' {
        $null = & /home/box/bin/pwsh -NoProfile -NonInteractive -File $script:scriptPath -Hours 241 *>&1
        $LASTEXITCODE | Should -Not -Be 0
        (Get-TestState).V2Calls.Count | Should -Be 0
    }

    It 'exits 1 with an error when the message trace cannot be read' {
        (Get-TestState).FailV2 = $true
        Invoke-MsgTraceScript | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'Error retrieving message trace'
    }

    It 'does not open the grid view by default' {
        $null = Invoke-MsgTraceScript
        (Get-TestState).GridCalls | Should -Be 0
    }

    It 'does not open the grid view with -GridView in a non-interactive session' {
        Invoke-MsgTraceScript -Parameters @{ GridView = $true } | Should -Be 0
        (Get-TestState).GridCalls | Should -Be 0
        ($script:runWarnings -join ' ') | Should -Match 'grid view was not opened'
    }
}

Describe 'Paging' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'requests the next page with the last recipient and received time and removes duplicates' {
        $state = Get-TestState
        $base = [datetime]::SpecifyKind([datetime]'2026-12-29 00:00:00', [System.DateTimeKind]::Utc)
        $first = @(for ($i = 0; $i -lt 5000; $i++) { Get-TraceFixture -Received $base.AddSeconds(-$i) -RecipientAddress ("r{0}@contoso.com" -f $i) -MessageTraceId ([guid]::NewGuid().ToString()) })
        $lastOfFirst = $first[4999]
        $second = @($lastOfFirst, (Get-TraceFixture -Received $base.AddSeconds(-6000) -RecipientAddress 'last@contoso.com'))
        Mock Get-MessageTraceV2 {
            $s = Get-TestState
            $s.V2Calls.Add([pscustomobject]@{ EndDate = $EndDate; StartingRecipientAddress = $StartingRecipientAddress })
            if ($StartingRecipientAddress) { return $second }
            return $first
        }
        Invoke-MsgTraceScript | Should -Be 0
        $script:runRows.Count | Should -Be 5001
        $state.V2Calls.Count | Should -Be 2
        $state.V2Calls[1].StartingRecipientAddress | Should -Be $lastOfFirst.RecipientAddress
        $state.V2Calls[1].EndDate | Should -Be $lastOfFirst.Received
    }

    It 'stops paging when a full page returns no new records' {
        $base = [datetime]::SpecifyKind([datetime]'2026-12-29 00:00:00', [System.DateTimeKind]::Utc)
        $repeatedPage = @(for ($i = 0; $i -lt 5000; $i++) { Get-TraceFixture -Received $base.AddSeconds(-$i) -RecipientAddress ("r{0}@contoso.com" -f $i) -MessageTraceId ('id-' + $i) })
        Mock Get-MessageTraceV2 {
            (Get-TestState).V2Calls.Add([pscustomobject]@{ EndDate = $EndDate })
            return $repeatedPage
        }
        Invoke-MsgTraceScript | Should -Be 0
        $script:runRows.Count | Should -Be 5000
        (Get-TestState).V2Calls.Count | Should -Be 2
        ($script:runWarnings -join ' ') | Should -Match 'no new records'
    }
}

Describe 'Legacy cmdlet fallback' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'uses Get-MessageTrace when -UseLegacyCmdlets is specified' {
        Invoke-MsgTraceScript -Parameters @{ UseLegacyCmdlets = $true } | Should -Be 0
        $script:runRows.Count | Should -Be 3
        (Get-TestState).LegacyCalls.Count | Should -Be 1
        (Get-TestState).V2Calls.Count | Should -Be 0
    }
}

Describe 'File output' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'writes CSV with -ExportPath' {
        $path = Join-Path $script:tempRoot 'trace.csv'
        Invoke-MsgTraceScript -Parameters @{ ExportPath = $path } | Should -Be 0
        $csv = @(Import-Csv -LiteralPath $path)
        $csv.Count | Should -Be 3
        $csv[0].Subject | Should -Be 'One'
    }

    It 'writes CSV with the -CsvPath alias' {
        $path = Join-Path $script:tempRoot 'trace-alias.csv'
        Invoke-MsgTraceScript -Parameters @{ CsvPath = $path } | Should -Be 0
        @(Import-Csv -LiteralPath $path).Count | Should -Be 3
    }

    It 'writes JSON with -JsonPath' {
        $path = Join-Path $script:tempRoot 'trace.json'
        Invoke-MsgTraceScript -Parameters @{ JsonPath = $path } | Should -Be 0
        $json = @(Get-Content -LiteralPath $path -Raw | ConvertFrom-Json)
        $json.Count | Should -Be 3
    }

    It 'writes a log with -LogPath' {
        $path = Join-Path $script:tempRoot 'trace.log'
        Invoke-MsgTraceScript -Parameters @{ LogPath = $path } | Should -Be 0
        (Get-Content -LiteralPath $path -Raw) | Should -Match 'Retrieved 3 message'
    }

    It 'writes a header-only CSV when there are no messages' {
        (Get-TestState).Records = @()
        $path = Join-Path $script:tempRoot 'empty.csv'
        Invoke-MsgTraceScript -Parameters @{ ExportPath = $path } | Should -Be 0
        (Get-Content -LiteralPath $path | Select-Object -First 1) | Should -Match 'MessageTraceId'
        @(Import-Csv -LiteralPath $path).Count | Should -Be 0
    }

    It 'does not overwrite an existing file unless -Force is used' {
        $path = Join-Path $script:tempRoot 'exists.csv'
        Set-Content -LiteralPath $path -Value 'keep'
        Invoke-MsgTraceScript -Parameters @{ ExportPath = $path } | Should -Be 1
        (Get-Content -LiteralPath $path -Raw).Trim() | Should -Be 'keep'
        (Get-TestState).V2Calls.Count | Should -Be 0
        Invoke-MsgTraceScript -Parameters @{ ExportPath = $path; Force = $true } | Should -Be 0
        @(Import-Csv -LiteralPath $path).Count | Should -Be 3
    }

    It 'fails before querying when the output folder does not exist' {
        $path = Join-Path $script:tempRoot 'missing-folder/trace.csv'
        Invoke-MsgTraceScript -Parameters @{ ExportPath = $path } | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'does not exist'
        (Get-TestState).V2Calls.Count | Should -Be 0
    }
}

Describe 'Session handling' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'reuses an existing Exchange Online session and leaves it connected' {
        $null = Invoke-MsgTraceScript
        Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 0 -Exactly
    }

    It 'connects when there is no session and disconnects the session it opened' {
        (Get-TestState).ExoConnected = $false
        $null = Invoke-MsgTraceScript
        Should -Invoke Connect-ExchangeOnline -Times 1 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 1 -Exactly
    }

    It 'keeps a session it opened with -KeepConnected' {
        (Get-TestState).ExoConnected = $false
        $null = Invoke-MsgTraceScript -Parameters @{ KeepConnected = $true }
        Should -Invoke Connect-ExchangeOnline -Times 1 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 0 -Exactly
    }

    It 'disconnects a session it opened even when the trace fails' {
        (Get-TestState).ExoConnected = $false
        (Get-TestState).FailV2 = $true
        Invoke-MsgTraceScript | Should -Be 1
        Should -Invoke Disconnect-ExchangeOnline -Times 1 -Exactly
    }

    It 'stops with exit 1 and does not sign in when -NoConnect is used without a session' {
        (Get-TestState).ExoConnected = $false
        Invoke-MsgTraceScript -Parameters @{ NoConnect = $true } | Should -Be 1
        Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
        ($script:runErrors -join ' ') | Should -Match 'NoConnect'
    }

    It 'runs with -NoConnect when a session exists' {
        Invoke-MsgTraceScript -Parameters @{ NoConnect = $true } | Should -Be 0
        Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
    }
}
