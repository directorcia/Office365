#requires -Version 5.1
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline Pester 5 tests for o365-spam-policy.ps1 (v2.0).
.DESCRIPTION
    Exchange Online calls are mocked, so the tests need no tenant, network or signed-in session.
    Stand-in commands are defined when the ExchangeOnlineManagement module is not loaded.
    Every write cmdlet is mocked and recorded. Read-Host is stubbed to throw.
.EXAMPLE
    Invoke-Pester -Path ./tests/o365-spam-policy.Tests.ps1
#>

BeforeAll {
    [System.AppDomain]::CurrentDomain.SetData('SpamPolicyTests', @{})
    function Get-TestState { return [System.AppDomain]::CurrentDomain.GetData('SpamPolicyTests') }

    $repoScript = Join-Path -Path (Split-Path -Parent $PSScriptRoot) -ChildPath 'o365-spam-policy.ps1'
    $localScript = Join-Path -Path $PSScriptRoot -ChildPath 'o365-spam-policy.ps1'
    $script:scriptPath = if (Test-Path -LiteralPath $repoScript) { $repoScript } else { $localScript }
    $script:wikiUrl = 'https://github.com/directorcia/Office365/wiki/Exchange-Online-Spam-Policy'
    $script:stubNames = @(
        'Get-ConnectionInformation', 'Connect-ExchangeOnline', 'Disconnect-ExchangeOnline', 'Get-OrganizationConfig', 'Get-AcceptedDomain',
        'Get-HostedContentFilterPolicy', 'New-HostedContentFilterPolicy', 'Set-HostedContentFilterPolicy',
        'Get-HostedContentFilterRule', 'New-HostedContentFilterRule', 'Set-HostedContentFilterRule', 'Enable-HostedContentFilterRule', 'Disable-HostedContentFilterRule'
    )
    $script:createdStubs = New-Object 'System.Collections.Generic.List[string]'

    Import-Module ExchangeOnlineManagement -ErrorAction SilentlyContinue

    $stubs = @{
        'Get-ConnectionInformation'      = { [CmdletBinding()] param() }
        'Connect-ExchangeOnline'         = { [CmdletBinding()] param([switch]$ShowBanner) $null = $ShowBanner }
        'Disconnect-ExchangeOnline'      = { [CmdletBinding()] param() }
        'Get-OrganizationConfig'         = { [CmdletBinding()] param() }
        'Get-AcceptedDomain'             = { [CmdletBinding()] param() }
        'Get-HostedContentFilterPolicy'  = { [CmdletBinding()] param([string]$Identity) $null = $Identity }
        'New-HostedContentFilterPolicy'  = { [CmdletBinding()] param([string]$Name, [string]$Identity, [int]$BulkThreshold, [bool]$InlineSafetyTipsEnabled, [bool]$SpamZapEnabled, [bool]$PhishZapEnabled, [string]$BulkSpamAction, [string]$HighConfidenceSpamAction, [string]$PhishSpamAction, [string]$SpamAction, [string]$IncreaseScoreWithImageLinks, [string]$IncreaseScoreWithNumericIps, [string]$IncreaseScoreWithRedirectToOtherPort, [string]$IncreaseScoreWithBizOrInfoUrls, [string]$MarkAsSpamBulkMail, [string]$MarkAsSpamEmptyMessages, [string]$MarkAsSpamJavaScriptInHtml, [string]$MarkAsSpamFramesInHtml, [string]$MarkAsSpamObjectTagsInHtml, [string]$MarkAsSpamEmbedTagsInHtml, [string]$MarkAsSpamFormTagsInHtml, [string]$MarkAsSpamWebBugsInHtml, [string]$MarkAsSpamSensitiveWordList, [string]$MarkAsSpamSpfRecordHardFail, [string]$MarkAsSpamFromAddressAuthFail, [string]$MarkAsSpamNdrBackscatter) $null = $Name, $Identity, $BulkThreshold, $InlineSafetyTipsEnabled, $SpamZapEnabled, $PhishZapEnabled, $BulkSpamAction, $HighConfidenceSpamAction, $PhishSpamAction, $SpamAction, $IncreaseScoreWithImageLinks, $IncreaseScoreWithNumericIps, $IncreaseScoreWithRedirectToOtherPort, $IncreaseScoreWithBizOrInfoUrls, $MarkAsSpamBulkMail, $MarkAsSpamEmptyMessages, $MarkAsSpamJavaScriptInHtml, $MarkAsSpamFramesInHtml, $MarkAsSpamObjectTagsInHtml, $MarkAsSpamEmbedTagsInHtml, $MarkAsSpamFormTagsInHtml, $MarkAsSpamWebBugsInHtml, $MarkAsSpamSensitiveWordList, $MarkAsSpamSpfRecordHardFail, $MarkAsSpamFromAddressAuthFail, $MarkAsSpamNdrBackscatter }
        'Set-HostedContentFilterPolicy'  = { [CmdletBinding()] param([string]$Name, [string]$Identity, [int]$BulkThreshold, [bool]$InlineSafetyTipsEnabled, [bool]$SpamZapEnabled, [bool]$PhishZapEnabled, [string]$BulkSpamAction, [string]$HighConfidenceSpamAction, [string]$PhishSpamAction, [string]$SpamAction, [string]$IncreaseScoreWithImageLinks, [string]$IncreaseScoreWithNumericIps, [string]$IncreaseScoreWithRedirectToOtherPort, [string]$IncreaseScoreWithBizOrInfoUrls, [string]$MarkAsSpamBulkMail, [string]$MarkAsSpamEmptyMessages, [string]$MarkAsSpamJavaScriptInHtml, [string]$MarkAsSpamFramesInHtml, [string]$MarkAsSpamObjectTagsInHtml, [string]$MarkAsSpamEmbedTagsInHtml, [string]$MarkAsSpamFormTagsInHtml, [string]$MarkAsSpamWebBugsInHtml, [string]$MarkAsSpamSensitiveWordList, [string]$MarkAsSpamSpfRecordHardFail, [string]$MarkAsSpamFromAddressAuthFail, [string]$MarkAsSpamNdrBackscatter) $null = $Name, $Identity, $BulkThreshold, $InlineSafetyTipsEnabled, $SpamZapEnabled, $PhishZapEnabled, $BulkSpamAction, $HighConfidenceSpamAction, $PhishSpamAction, $SpamAction, $IncreaseScoreWithImageLinks, $IncreaseScoreWithNumericIps, $IncreaseScoreWithRedirectToOtherPort, $IncreaseScoreWithBizOrInfoUrls, $MarkAsSpamBulkMail, $MarkAsSpamEmptyMessages, $MarkAsSpamJavaScriptInHtml, $MarkAsSpamFramesInHtml, $MarkAsSpamObjectTagsInHtml, $MarkAsSpamEmbedTagsInHtml, $MarkAsSpamFormTagsInHtml, $MarkAsSpamWebBugsInHtml, $MarkAsSpamSensitiveWordList, $MarkAsSpamSpfRecordHardFail, $MarkAsSpamFromAddressAuthFail, $MarkAsSpamNdrBackscatter }
        'Get-HostedContentFilterRule'    = { [CmdletBinding()] param([string]$Identity) $null = $Identity }
        'New-HostedContentFilterRule'    = { [CmdletBinding()] param([string]$Name, [string]$HostedContentFilterPolicy, [string[]]$RecipientDomainIs, [bool]$Enabled) $null = $Name, $HostedContentFilterPolicy, $RecipientDomainIs, $Enabled }
        'Set-HostedContentFilterRule'    = { [CmdletBinding()] param([string]$Identity, [string]$HostedContentFilterPolicy, [string[]]$RecipientDomainIs) $null = $Identity, $HostedContentFilterPolicy, $RecipientDomainIs }
        'Enable-HostedContentFilterRule' = { [CmdletBinding()] param([string]$Identity) $null = $Identity }
        'Disable-HostedContentFilterRule' = { [CmdletBinding()] param([string]$Identity) $null = $Identity }
    }
    foreach ($name in $script:stubNames) {
        if (-not (Get-Command -Name $name -ErrorAction SilentlyContinue)) {
            Set-Item -Path ('Function:\global:' + $name) -Value $stubs[$name]
            $script:createdStubs.Add($name)
        }
    }
    $script:readHostExisted = $null -ne (Get-Item -Path 'Function:\global:Read-Host' -ErrorAction SilentlyContinue)
    Set-Item -Path 'Function:\global:Read-Host' -Value { [CmdletBinding()] param([string]$Prompt) $null = $Prompt; throw 'Read-Host was called' }

    $script:tempRoot = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ('spampolicy-' + [guid]::NewGuid().ToString('N'))
    $null = New-Item -Path $script:tempRoot -ItemType Directory -Force
    $script:comment = 'This is a custom policy added via a PowerShell script'

    $script:desiredSpam = [ordered]@{
        BulkSpamAction = 'MoveToJmf'; BulkThreshold = 7; HighConfidenceSpamAction = 'MoveToJmf'; InlineSafetyTipsEnabled = $true; MarkAsSpamBulkMail = 'On'
        IncreaseScoreWithImageLinks = 'Off'; IncreaseScoreWithNumericIps = 'Off'; IncreaseScoreWithRedirectToOtherPort = 'Off'; IncreaseScoreWithBizOrInfoUrls = 'Off'
        MarkAsSpamEmptyMessages = 'Off'; MarkAsSpamJavaScriptInHtml = 'Off'; MarkAsSpamFramesInHtml = 'Off'; MarkAsSpamObjectTagsInHtml = 'Off'; MarkAsSpamEmbedTagsInHtml = 'Off'
        MarkAsSpamFormTagsInHtml = 'Off'; MarkAsSpamWebBugsInHtml = 'Off'; MarkAsSpamSensitiveWordList = 'Off'; MarkAsSpamSpfRecordHardFail = 'Off'; MarkAsSpamFromAddressAuthFail = 'Off'
        MarkAsSpamNdrBackscatter = 'Off'; PhishSpamAction = 'MoveToJmf'; SpamAction = 'MoveToJmf'; SpamZapEnabled = $true; PhishZapEnabled = $true
    }

    function Get-PolicyFixture {
        param([string]$Name = 'Configured Policy', [hashtable]$Overrides = @{})
        $p = [ordered]@{ Name = $Name; Identity = $Name; IsDefault = ($Name -eq 'Default') }
        foreach ($k in (Get-TestState).PolicySettings.Keys) { $p[$k] = (Get-TestState).PolicySettings[$k] }
        foreach ($k in $Overrides.Keys) { $p[$k] = $Overrides[$k] }
        return [pscustomobject]$p
    }

    function Get-RuleFixture {
        param([string]$Name = 'Configured Recipients', [string]$HostedContentFilterPolicy = 'Configured Policy', [string[]]$RecipientDomainIs = @('contoso.com'), [string]$State = 'Enabled')
        return [pscustomobject]@{ Name = $Name; Identity = $Name; HostedContentFilterPolicy = $HostedContentFilterPolicy; RecipientDomainIs = $RecipientDomainIs; Priority = 0; State = $State }
    }

    function Initialize-FakeTenant {
        $state = Get-TestState
        $state.Clear()
        $state.ExoConnected = $true
        $state.Policies = New-Object 'System.Collections.ArrayList'
        $state.Rules = New-Object 'System.Collections.ArrayList'
        $null = $state.Policies.Add((Get-PolicyFixture -Name 'Default'))
        $state.Writes = New-Object 'System.Collections.ArrayList'
        $state.AcceptedDomains = @('contoso.com', 'contoso.onmicrosoft.com')
        $state.PolicySettings = $script:desiredSpam
        $state.FailGet = $false
        $state.FailWrite = $false
        $state.IgnoreWrites = $false
    }

    function Get-BoundArgument {
        # Pester mock bodies do not populate $PSBoundParameters; named arguments arrive in $args as "-Name:", value.
        param([object[]]$Arguments)
        $bound = @{}
        $i = 0
        while ($i -lt @($Arguments).Count) {
            $a = $Arguments[$i]
            if ($a -is [string] -and $a.StartsWith('-') -and $a.EndsWith(':')) {
                $bound[$a.Substring(1, $a.Length - 2)] = $Arguments[$i + 1]
                $i += 2
            }
            else { $i++ }
        }
        return $bound
    }

    function Add-Write {
        param([string]$Command, [System.Collections.IDictionary]$Parameters)
        $copy = @{}
        foreach ($k in $Parameters.Keys) { $copy[[string]$k] = $Parameters[$k] }
        $null = (Get-TestState).Writes.Add([pscustomobject]@{ Command = $Command; Parameters = $copy })
    }

    function Register-CommonMock {
        Mock Get-ConnectionInformation {
            if ((Get-TestState).ExoConnected) { [pscustomobject]@{ State = 'Connected'; ConnectionUri = 'https://outlook.office365.com/powershell-liveid/' } }
        }
        Mock Connect-ExchangeOnline { (Get-TestState).ExoConnected = $true }
        Mock Disconnect-ExchangeOnline { }
        Mock Get-AcceptedDomain { @((Get-TestState).AcceptedDomains | ForEach-Object { [pscustomobject]@{ DomainName = $_ } }) }
        Mock Get-HostedContentFilterPolicy {
            $state = Get-TestState
            if ($state.FailGet) { throw 'policy read failed' }
            return @($state.Policies)
        }
        Mock Get-HostedContentFilterRule { return @((Get-TestState).Rules) }
        Mock New-HostedContentFilterPolicy {
            $state = Get-TestState
            $bound = Get-BoundArgument -Arguments $args
            Add-Write -Command 'New-HostedContentFilterPolicy' -Parameters $bound
            if ($state.FailWrite) { throw 'policy create failed' }
            if ($state.IgnoreWrites) { return }
            $overrides = @{}
            foreach ($k in $bound.Keys) { if ((Get-TestState).PolicySettings.Contains($k)) { $overrides[$k] = $bound[$k] } }
            $null = $state.Policies.Add((Get-PolicyFixture -Name ([string]$bound['Name']) -Overrides $overrides))
        }
        Mock Set-HostedContentFilterPolicy {
            $state = Get-TestState
            $bound = Get-BoundArgument -Arguments $args
            Add-Write -Command 'Set-HostedContentFilterPolicy' -Parameters $bound
            if ($state.FailWrite) { throw 'policy update failed' }
            if ($state.IgnoreWrites) { return }
            $p = @($state.Policies | Where-Object Name -eq $bound['Identity'])[0]
            foreach ($k in $bound.Keys) { if ((Get-TestState).PolicySettings.Contains($k)) { $p.$k = $bound[$k] } }
        }
        Mock New-HostedContentFilterRule {
            $state = Get-TestState
            $bound = Get-BoundArgument -Arguments $args
            Add-Write -Command 'New-HostedContentFilterRule' -Parameters $bound
            if ($state.FailWrite) { throw 'rule create failed' }
            if ($state.IgnoreWrites) { return }
            $r = Get-RuleFixture -Name ([string]$bound['Name']) -HostedContentFilterPolicy ([string]$bound['HostedContentFilterPolicy']) -RecipientDomainIs ([string[]]@($bound['RecipientDomainIs']))
            if ($bound.ContainsKey('Enabled') -and -not [bool]$bound['Enabled']) { $r.State = 'Disabled' }
            $null = $state.Rules.Add($r)
        }
        Mock Set-HostedContentFilterRule {
            $state = Get-TestState
            $bound = Get-BoundArgument -Arguments $args
            Add-Write -Command 'Set-HostedContentFilterRule' -Parameters $bound
            if ($state.FailWrite) { throw 'rule update failed' }
            if ($state.IgnoreWrites) { return }
            $r = @($state.Rules | Where-Object Name -eq $bound['Identity'])[0]
            foreach ($prop in 'HostedContentFilterPolicy', 'RecipientDomainIs') {
                if ($bound.ContainsKey($prop)) { $r.$prop = $bound[$prop] }
            }
        }
        Mock Enable-HostedContentFilterRule {
            $state = Get-TestState
            $bound = Get-BoundArgument -Arguments $args
            Add-Write -Command 'Enable-HostedContentFilterRule' -Parameters $bound
            if ($state.FailWrite) { throw 'rule enable failed' }
            if ($state.IgnoreWrites) { return }
            (@($state.Rules | Where-Object Name -eq $bound['Identity'])[0]).State = 'Enabled'
        }
        Mock Disable-HostedContentFilterRule { Add-Write -Command 'Disable-HostedContentFilterRule' -Parameters (Get-BoundArgument -Arguments $args) }
    }

    function Invoke-SpamPolicyScript {
        param([hashtable]$Parameters = @{ RecipientDomain = 'contoso.com'; PassThru = $true })
        $global:LASTEXITCODE = 0
        $script:runError = $null
        $all = @()
        try { $all = @(& $script:scriptPath @Parameters *>&1) }
        catch { $script:runError = $_; $global:LASTEXITCODE = -1 }
        $script:runRows = @($all | Where-Object { $_ -is [pscustomobject] -and $_.PSObject.Properties['ObjectType'] -and $_.PSObject.Properties['Result'] })
        $script:runWarnings = @($all | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { [string]$_ })
        $script:runInfo = @($all | Where-Object { $_ -is [System.Management.Automation.InformationRecord] } | ForEach-Object { [string]$_ })
        $script:runErrors = @($all | Where-Object { $_ -is [System.Management.Automation.ErrorRecord] } | ForEach-Object { [string]$_ })
        return $global:LASTEXITCODE
    }

    function Get-WriteRecord { return @((Get-TestState).Writes) }
    function Get-Row {
        param([string]$ObjectType, [string]$Setting)
        return @($script:runRows | Where-Object { $_.ObjectType -eq $ObjectType -and $_.Setting -eq $Setting })[0]
    }
}

AfterAll {
    foreach ($fn in $script:createdStubs) {
        Remove-Item "Function:\$fn" -ErrorAction SilentlyContinue
    }
    if (-not $script:readHostExisted) { Remove-Item 'Function:\Read-Host' -ErrorAction SilentlyContinue }
    [System.AppDomain]::CurrentDomain.SetData('SpamPolicyTests', $null)
    if ($script:tempRoot -and (Test-Path -LiteralPath $script:tempRoot)) { Remove-Item -LiteralPath $script:tempRoot -Recurse -Force }
}

Describe 'o365-spam-policy.ps1 file and help' {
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
        $script:text.Contains([string][char]13) | Should -BeFalse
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
        (Get-Help $script:scriptPath -Full | Out-String) | Should -Match 'Exchange-Online-Spam-Policy'
    }

    It 'documents every parameter in Get-Help' {
        $help = Get-Help $script:scriptPath -Full
        $help.Synopsis | Should -Match 'anti-spam'
        $names = @($help.parameters.parameter | ForEach-Object { $_.name })
        foreach ($p in 'PolicyName', 'RuleName', 'RecipientDomain', 'PassThru', 'LogPath', 'Force', 'NoConnect', 'KeepConnected', 'WhatIf', 'Confirm') {
            $names | Should -Contain $p
        }
    }

    It 'supports ShouldProcess with ConfirmImpact Medium and has no Clear-Host, Write-Host or Read-Host' {
        $binding = @($script:ast.ParamBlock.Attributes | Where-Object { $_.TypeName.Name -eq 'CmdletBinding' })[0]
        $binding | Should -Not -BeNullOrEmpty
        ($binding.NamedArguments | Where-Object { $_.ArgumentName -eq 'SupportsShouldProcess' }) | Should -Not -BeNullOrEmpty
        [string]($binding.NamedArguments | Where-Object { $_.ArgumentName -eq 'ConfirmImpact' }).Argument.Value | Should -Be 'Medium'
        $script:text | Should -Match 'Set-StrictMode -Version Latest'
        $commands = @($script:ast.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() })
        foreach ($bad in 'Clear-Host', 'Write-Host', 'Read-Host', 'Start-Transcript', 'Remove-HostedContentFilterPolicy', 'Remove-HostedContentFilterRule') {
            $commands | Should -Not -Contain $bad
        }
    }

    It 'produces no PSScriptAnalyzer findings' {
        $findings = @(Invoke-ScriptAnalyzer -Path $script:scriptPath)
        ($findings | ForEach-Object { "$($_.RuleName) line $($_.Line)" }) -join '; ' | Should -BeNullOrEmpty
    }
}

Describe 'o365-spam-policy.ps1 file and help' {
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
        $script:text.Contains([string][char]13) | Should -BeFalse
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
        (Get-Help $script:scriptPath -Full | Out-String) | Should -Match 'Exchange-Online-Spam-Policy'
    }

    It 'documents every parameter in Get-Help' {
        $help = Get-Help $script:scriptPath -Full
        $help.Synopsis | Should -Match 'anti-spam'
        $names = @($help.parameters.parameter | ForEach-Object { $_.name })
        foreach ($p in 'PolicyName', 'RuleName', 'RecipientDomain', 'PassThru', 'LogPath', 'Force', 'NoConnect', 'KeepConnected', 'WhatIf', 'Confirm') {
            $names | Should -Contain $p
        }
    }

    It 'supports ShouldProcess with ConfirmImpact Medium and has no Clear-Host, Write-Host or Read-Host' {
        $binding = @($script:ast.ParamBlock.Attributes | Where-Object { $_.TypeName.Name -eq 'CmdletBinding' })[0]
        $binding | Should -Not -BeNullOrEmpty
        ($binding.NamedArguments | Where-Object { $_.ArgumentName -eq 'SupportsShouldProcess' }) | Should -Not -BeNullOrEmpty
        [string]($binding.NamedArguments | Where-Object { $_.ArgumentName -eq 'ConfirmImpact' }).Argument.Value | Should -Be 'Medium'
        $script:text | Should -Match 'Set-StrictMode -Version Latest'
        $commands = @($script:ast.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() })
        foreach ($bad in 'Clear-Host', 'Write-Host', 'Read-Host', 'Start-Transcript', 'Remove-HostedContentFilterPolicy', 'Remove-HostedContentFilterRule') {
            $commands | Should -Not -Contain $bad
        }
    }

    It 'produces no PSScriptAnalyzer findings' {
        $findings = @(Invoke-ScriptAnalyzer -Path $script:scriptPath)
        ($findings | ForEach-Object { "$($_.RuleName) line $($_.Line)" }) -join '; ' | Should -BeNullOrEmpty
    }
}

Describe 'Create when missing' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'creates the policy and the rule with the desired settings and exits 0' {
        Invoke-SpamPolicyScript | Should -Be 0
        $writes = Get-WriteRecord
        @($writes | ForEach-Object Command) | Should -Be @('New-HostedContentFilterPolicy', 'New-HostedContentFilterRule')
        $p = $writes[0].Parameters
        $p['Name'] | Should -Be 'Configured Policy'
        $p['BulkThreshold'] | Should -Be 7
        $p['BulkSpamAction'] | Should -Be 'MoveToJmf'
        $p['HighConfidenceSpamAction'] | Should -Be 'MoveToJmf'
        $p['PhishSpamAction'] | Should -Be 'MoveToJmf'
        $p['SpamAction'] | Should -Be 'MoveToJmf'
        $p['InlineSafetyTipsEnabled'] | Should -BeTrue
        $p['MarkAsSpamBulkMail'] | Should -Be 'On'
        $p['IncreaseScoreWithImageLinks'] | Should -Be 'Off'
        foreach ($asf in 'IncreaseScoreWithImageLinks', 'IncreaseScoreWithNumericIps', 'IncreaseScoreWithRedirectToOtherPort', 'IncreaseScoreWithBizOrInfoUrls', 'MarkAsSpamEmptyMessages', 'MarkAsSpamJavaScriptInHtml', 'MarkAsSpamFramesInHtml', 'MarkAsSpamObjectTagsInHtml', 'MarkAsSpamEmbedTagsInHtml', 'MarkAsSpamFormTagsInHtml', 'MarkAsSpamWebBugsInHtml', 'MarkAsSpamSensitiveWordList', 'MarkAsSpamSpfRecordHardFail', 'MarkAsSpamFromAddressAuthFail', 'MarkAsSpamNdrBackscatter') {
            $p[$asf] | Should -Be 'Off'
        }
        $p['SpamZapEnabled'] | Should -BeTrue
        $p['PhishZapEnabled'] | Should -BeTrue
        $p.ContainsKey('ZapEnabled') | Should -BeFalse
        $writes[1].Parameters['HostedContentFilterPolicy'] | Should -Be 'Configured Policy'
        @($writes[1].Parameters['RecipientDomainIs']) | Should -Be @('contoso.com')
        $writes[1].Parameters['Enabled'] | Should -BeTrue
        (Get-Row 'Policy' 'BulkThreshold').Result | Should -Be 'Created'
        (Get-Row 'Rule' 'State').Result | Should -Be 'Created'
        (Get-Row 'Rule' 'State').FinalValue | Should -Be 'Enabled'
    }

    It 'uses the default names from earlier versions and warns for a domain that is not accepted' {
        $null = Invoke-SpamPolicyScript -Parameters @{ RecipientDomain = 'fabrikam.com'; PassThru = $true }
        $writes = Get-WriteRecord
        $writes[0].Parameters['Name'] | Should -Be 'Configured Policy'
        $writes[1].Parameters['Name'] | Should -Be 'Configured Recipients'
        @($writes[1].Parameters['RecipientDomainIs']) | Should -Be @('fabrikam.com')
        ($script:runWarnings -join ' ') | Should -Match 'not accepted domains'
    }

    It 'uses custom names and several domains' {
        $null = Invoke-SpamPolicyScript -Parameters @{ PolicyName = 'P1'; RuleName = 'R1'; RecipientDomain = @('contoso.com', 'contoso.onmicrosoft.com'); PassThru = $true }
        $writes = Get-WriteRecord
        $writes[0].Parameters['Name'] | Should -Be 'P1'
        $writes[1].Parameters['Name'] | Should -Be 'R1'
        @($writes[1].Parameters['RecipientDomainIs']).Count | Should -Be 2
        ($script:runWarnings -join ' ') | Should -Not -Match 'not accepted domains'
    }

    It 'creates only the rule when the policy already exists and is compliant' {
        (Get-TestState).Policies.Add((Get-PolicyFixture))
        Invoke-SpamPolicyScript | Should -Be 0
        @(Get-WriteRecord | ForEach-Object Command) | Should -Be @('New-HostedContentFilterRule')
        (Get-Row 'Policy' 'BulkThreshold').Result | Should -Be 'AlreadyCompliant'
        (Get-Row 'Rule' 'RecipientDomainIs').Result | Should -Be 'Created'
    }

    It 'does not create the rule when creating the policy fails, and exits 1' {
        (Get-TestState).FailWrite = $true
        Invoke-SpamPolicyScript | Should -Be 1
        @(Get-WriteRecord | ForEach-Object Command) | Should -Be @('New-HostedContentFilterPolicy')
        ($script:runErrors -join ' ') | Should -Match 'policy create failed'
        (Get-Row 'Rule' 'State').Result | Should -Be 'Failed'
    }

    It 'reports VerificationFailed and exits 2 when the read-back does not show the new policy' {
        (Get-TestState).IgnoreWrites = $true
        Invoke-SpamPolicyScript | Should -Be 2
        (Get-Row 'Policy' 'BulkThreshold').Result | Should -Be 'VerificationFailed'
    }
}

Describe '-WhatIf' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'makes no writes when the policy and rule are missing and reports WouldCreate' {
        Invoke-SpamPolicyScript -Parameters @{ RecipientDomain = 'contoso.com'; PassThru = $true; WhatIf = $true } | Should -Be 0
        @(Get-WriteRecord).Count | Should -Be 0
        (Get-Row 'Policy' 'BulkThreshold').Result | Should -Be 'WouldCreate'
        (Get-Row 'Rule' 'HostedContentFilterPolicy').Result | Should -Be 'WouldCreate'
    }

    It 'makes no writes when the policy and rule have drifted and reports WouldUpdate' {
        (Get-TestState).Policies.Add((Get-PolicyFixture -Overrides @{ BulkThreshold = 5; SpamZapEnabled = $false }))
        (Get-TestState).Rules.Add((Get-RuleFixture -State 'Disabled'))
        Invoke-SpamPolicyScript -Parameters @{ RecipientDomain = 'contoso.com'; PassThru = $true; WhatIf = $true } | Should -Be 0
        @(Get-WriteRecord).Count | Should -Be 0
        (Get-Row 'Policy' 'BulkThreshold').Result | Should -Be 'WouldUpdate'
        (Get-Row 'Policy' 'SpamZapEnabled').Result | Should -Be 'WouldUpdate'
        (Get-Row 'Policy' 'SpamAction').Result | Should -Be 'AlreadyCompliant'
        (Get-Row 'Rule' 'State').Result | Should -Be 'WouldUpdate'
        (Get-Row 'Rule' 'RecipientDomainIs').Result | Should -Be 'AlreadyCompliant'
    }
}

Describe 'Already compliant' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
        (Get-TestState).Policies.Add((Get-PolicyFixture))
        (Get-TestState).Rules.Add((Get-RuleFixture -RecipientDomainIs @('CONTOSO.COM')))
    }

    It 'makes no writes and reports AlreadyCompliant' {
        Invoke-SpamPolicyScript | Should -Be 0
        @(Get-WriteRecord).Count | Should -Be 0
        @($script:runRows | Where-Object { $_.Result -ne 'AlreadyCompliant' }).Count | Should -Be 0
        @($script:runRows).Count | Should -Be 27
    }

    It 'returns nothing without -PassThru' {
        $null = Invoke-SpamPolicyScript -Parameters @{ RecipientDomain = 'contoso.com' }
        @($script:runRows).Count | Should -Be 0
    }
}

Describe 'Drift' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'updates only the policy properties that differ' {
        (Get-TestState).Policies.Add((Get-PolicyFixture -Overrides @{ BulkThreshold = 6; MarkAsSpamSpfRecordHardFail = 'On' }))
        (Get-TestState).Rules.Add((Get-RuleFixture))
        Invoke-SpamPolicyScript | Should -Be 0
        $writes = Get-WriteRecord
        @($writes | ForEach-Object Command) | Should -Be @('Set-HostedContentFilterPolicy')
        $keys = @($writes[0].Parameters.Keys | Where-Object { $_ -notin 'Identity', 'ErrorAction', 'WhatIf' } | Sort-Object)
        $keys | Should -Be @('BulkThreshold', 'MarkAsSpamSpfRecordHardFail')
        (Get-Row 'Policy' 'BulkThreshold').Result | Should -Be 'Updated'
        (Get-Row 'Policy' 'BulkThreshold').CurrentValue | Should -Be '6'
        (Get-Row 'Policy' 'BulkThreshold').FinalValue | Should -Be '7'
        (Get-Row 'Policy' 'SpamAction').Result | Should -Be 'AlreadyCompliant'
    }

    It 'updates only the rule properties that differ' {
        (Get-TestState).Policies.Add((Get-PolicyFixture))
        (Get-TestState).Rules.Add((Get-RuleFixture -RecipientDomainIs @('fabrikam.com')))
        Invoke-SpamPolicyScript | Should -Be 0
        $writes = Get-WriteRecord
        @($writes | ForEach-Object Command) | Should -Be @('Set-HostedContentFilterRule')
        $keys = @($writes[0].Parameters.Keys | Where-Object { $_ -notin 'Identity', 'ErrorAction', 'WhatIf' } | Sort-Object)
        $keys | Should -Be @('RecipientDomainIs')
        (Get-Row 'Rule' 'RecipientDomainIs').Result | Should -Be 'Updated'
        (Get-Row 'Rule' 'RecipientDomainIs').CurrentValue | Should -Be 'fabrikam.com'
    }

    It 'enables a disabled rule without calling Set-HostedContentFilterRule' {
        (Get-TestState).Policies.Add((Get-PolicyFixture))
        (Get-TestState).Rules.Add((Get-RuleFixture -State 'Disabled'))
        Invoke-SpamPolicyScript | Should -Be 0
        @(Get-WriteRecord | ForEach-Object Command) | Should -Be @('Enable-HostedContentFilterRule')
        (Get-Row 'Rule' 'State').FinalValue | Should -Be 'Enabled'
    }

    It 'points a rule at the configured policy when it uses another policy' {
        (Get-TestState).Policies.Add((Get-PolicyFixture))
        (Get-TestState).Rules.Add((Get-RuleFixture -HostedContentFilterPolicy 'Default'))
        Invoke-SpamPolicyScript | Should -Be 0
        $writes = Get-WriteRecord
        @($writes | ForEach-Object Command) | Should -Be @('Set-HostedContentFilterRule')
        $writes[0].Parameters['HostedContentFilterPolicy'] | Should -Be 'Configured Policy'
    }

    It 'reports VerificationFailed and exits 2 when the update is not reflected by the read-back' {
        (Get-TestState).Policies.Add((Get-PolicyFixture -Overrides @{ BulkThreshold = 6 }))
        (Get-TestState).Rules.Add((Get-RuleFixture))
        (Get-TestState).IgnoreWrites = $true
        Invoke-SpamPolicyScript | Should -Be 2
        (Get-Row 'Policy' 'BulkThreshold').Result | Should -Be 'VerificationFailed'
    }

    It 'exits 1 when an update fails' {
        (Get-TestState).Policies.Add((Get-PolicyFixture -Overrides @{ BulkThreshold = 6 }))
        (Get-TestState).Rules.Add((Get-RuleFixture))
        (Get-TestState).FailWrite = $true
        Invoke-SpamPolicyScript | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'policy update failed'
        (Get-Row 'Policy' 'BulkThreshold').Result | Should -Be 'Failed'
    }
}

Describe 'Errors and sessions' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'exits 1 when the policies cannot be read and makes no writes' {
        (Get-TestState).FailGet = $true
        Invoke-SpamPolicyScript | Should -Be 1
        @(Get-WriteRecord).Count | Should -Be 0
        ($script:runErrors -join ' ') | Should -Match 'policy read failed'
    }

    It 'exits 1 when -LogPath points to a missing folder' {
        $missing = Join-Path $script:tempRoot 'missing/log.txt'
        Invoke-SpamPolicyScript -Parameters @{ RecipientDomain = 'contoso.com'; LogPath = $missing } | Should -Be 1
        @(Get-WriteRecord).Count | Should -Be 0
    }

    It 'writes a log file and does not overwrite it without -Force' {
        $log = Join-Path $script:tempRoot 'run.log'
        Invoke-SpamPolicyScript -Parameters @{ RecipientDomain = 'contoso.com'; LogPath = $log } | Should -Be 0
        (Get-Content -LiteralPath $log -Raw) | Should -Match 'Anti-spam policy'
        Invoke-SpamPolicyScript -Parameters @{ RecipientDomain = 'contoso.com'; LogPath = $log } | Should -Be 1
        Invoke-SpamPolicyScript -Parameters @{ RecipientDomain = 'contoso.com'; LogPath = $log; Force = $true } | Should -Be 0
    }

    It 'never prompts' {
        $null = Invoke-SpamPolicyScript
        ($script:runErrors -join ' ') | Should -Not -Match 'Read-Host was called'
    }

    It 'reuses an existing Exchange Online session and leaves it connected' {
        $null = Invoke-SpamPolicyScript
        Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 0 -Exactly
    }

    It 'connects when there is no session and disconnects the session it opened' {
        (Get-TestState).ExoConnected = $false
        $null = Invoke-SpamPolicyScript
        Should -Invoke Connect-ExchangeOnline -Times 1 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 1 -Exactly
    }

    It 'keeps a session it opened with -KeepConnected' {
        (Get-TestState).ExoConnected = $false
        $null = Invoke-SpamPolicyScript -Parameters @{ RecipientDomain = 'contoso.com'; KeepConnected = $true }
        Should -Invoke Connect-ExchangeOnline -Times 1 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 0 -Exactly
    }

    It 'disconnects a session it opened even when reading fails' {
        (Get-TestState).ExoConnected = $false
        (Get-TestState).FailGet = $true
        Invoke-SpamPolicyScript | Should -Be 1
        Should -Invoke Disconnect-ExchangeOnline -Times 1 -Exactly
    }

    It 'stops with exit 1 and does not sign in when -NoConnect is used without a session' {
        (Get-TestState).ExoConnected = $false
        Invoke-SpamPolicyScript -Parameters @{ RecipientDomain = 'contoso.com'; NoConnect = $true } | Should -Be 1
        Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
        ($script:runErrors -join ' ') | Should -Match 'NoConnect'
    }
}

Describe 'Required recipient domain' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'has no default value for -RecipientDomain' {
        $tokens = $null
        $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$tokens, [ref]$errors)
        $parameter = @($ast.ParamBlock.Parameters | Where-Object { $_.Name.VariablePath.UserPath -eq 'RecipientDomain' })
        $parameter.Count | Should -Be 1
        $parameter[0].DefaultValue | Should -BeNullOrEmpty
        [System.IO.File]::ReadAllText($script:scriptPath) | Should -Not -Match 'M365B555418'
    }

    It 'exits 1 without prompting, connecting or writing when -RecipientDomain is missing' {
        (Get-TestState).ExoConnected = $false
        Invoke-SpamPolicyScript -Parameters @{ PassThru = $true; WhatIf = $true } | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'RecipientDomain is required'
        ($script:runErrors -join ' ') | Should -Not -Match 'Read-Host was called'
        @(Get-WriteRecord).Count | Should -Be 0
        Should -Invoke Connect-ExchangeOnline -Times 0 -Exactly
        Should -Invoke Disconnect-ExchangeOnline -Times 0 -Exactly
    }

    It 'exits 1 and makes no writes for an empty or whitespace -RecipientDomain' {
        Invoke-SpamPolicyScript -Parameters @{ RecipientDomain = @(' ', ''); PassThru = $true } | Should -Be 1
        ($script:runErrors -join ' ') | Should -Match 'RecipientDomain is required'
        @(Get-WriteRecord).Count | Should -Be 0
    }

    It 'exits 1 in a non-interactive process when -RecipientDomain is missing' {
        $pwsh = (Get-Process -Id $PID).Path
        $process = Start-Process -FilePath $pwsh -ArgumentList @('-NoProfile', '-NonInteractive', '-File', $script:scriptPath, '-WhatIf', '-PassThru') -NoNewWindow -PassThru -RedirectStandardOutput (Join-Path $script:tempRoot 'missing-out.txt') -RedirectStandardError (Join-Path $script:tempRoot 'missing-err.txt')
        if (-not $process.WaitForExit(30000)) {
            $process.Kill()
            throw 'The script did not exit when -RecipientDomain was missing.'
        }
        $process.ExitCode | Should -Be 1
        (Get-Content -LiteralPath (Join-Path $script:tempRoot 'missing-err.txt') -Raw) | Should -Match 'RecipientDomain is required'
    }
}

Describe 'Advanced Spam Filter settings' {
    BeforeEach {
        Initialize-FakeTenant
        Register-CommonMock
    }

    It 'turns all 15 ASF settings Off when an existing policy has them On and leaves bulk mail marking On' {
        $names = @('IncreaseScoreWithImageLinks', 'IncreaseScoreWithNumericIps', 'IncreaseScoreWithRedirectToOtherPort', 'IncreaseScoreWithBizOrInfoUrls', 'MarkAsSpamEmptyMessages', 'MarkAsSpamJavaScriptInHtml', 'MarkAsSpamFramesInHtml', 'MarkAsSpamObjectTagsInHtml', 'MarkAsSpamEmbedTagsInHtml', 'MarkAsSpamFormTagsInHtml', 'MarkAsSpamWebBugsInHtml', 'MarkAsSpamSensitiveWordList', 'MarkAsSpamSpfRecordHardFail', 'MarkAsSpamFromAddressAuthFail', 'MarkAsSpamNdrBackscatter')
        $names.Count | Should -Be 15
        $overrides = @{}
        foreach ($name in $names) { $overrides[$name] = 'On' }
        (Get-TestState).Policies.Add((Get-PolicyFixture -Overrides $overrides))
        (Get-TestState).Rules.Add((Get-RuleFixture))
        Invoke-SpamPolicyScript | Should -Be 0
        $writes = @(Get-WriteRecord)
        $writes.Count | Should -Be 1
        $writes[0].Command | Should -Be 'Set-HostedContentFilterPolicy'
        $keys = @($writes[0].Parameters.Keys | Where-Object { $_ -notin 'Identity', 'ErrorAction', 'WhatIf' })
        $keys.Count | Should -Be 15
        foreach ($name in $names) {
            $writes[0].Parameters[$name] | Should -Be 'Off'
            (Get-Row 'Policy' $name).DesiredValue | Should -Be 'Off'
            (Get-Row 'Policy' $name).FinalValue | Should -Be 'Off'
            (Get-Row 'Policy' $name).Result | Should -Be 'Updated'
        }
        (Get-Row 'Policy' 'MarkAsSpamBulkMail').DesiredValue | Should -Be 'On'
        (Get-Row 'Policy' 'MarkAsSpamBulkMail').Result | Should -Be 'AlreadyCompliant'
    }

    It 'reports all 15 ASF settings as AlreadyCompliant and makes no writes when they are Off' {
        (Get-TestState).Policies.Add((Get-PolicyFixture))
        (Get-TestState).Rules.Add((Get-RuleFixture))
        Invoke-SpamPolicyScript | Should -Be 0
        $asfRows = @($script:runRows | Where-Object { $_.ObjectType -eq 'Policy' -and $_.Setting -match '^(IncreaseScoreWith|MarkAsSpam)' -and $_.Setting -ne 'MarkAsSpamBulkMail' })
        $asfRows.Count | Should -Be 15
        foreach ($row in $asfRows) {
            $row.DesiredValue | Should -Be 'Off'
            $row.Result | Should -Be 'AlreadyCompliant'
        }
        @(Get-WriteRecord).Count | Should -Be 0
    }
}

