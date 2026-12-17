#Requires -Version 5.1

BeforeAll {
    $script:ScriptPath = if ($env:M365_IR_TEST_SCRIPT) {
        $env:M365_IR_TEST_SCRIPT
    } else {
        Join-Path (Split-Path $PSScriptRoot -Parent) 'm365-ir.ps1'
    }
    $script:RawBytes = [System.IO.File]::ReadAllBytes($script:ScriptPath)
    $script:RawText  = Get-Content -Path $script:ScriptPath -Raw
    $script:Tokens   = $null
    $script:Errors   = $null
    $script:Ast      = [System.Management.Automation.Language.Parser]::ParseFile(
        $script:ScriptPath,
        [ref]$script:Tokens,
        [ref]$script:Errors
    )
    $script:CommandNames = @(
        $script:Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) |
            ForEach-Object { $_.GetCommandName() } |
            Where-Object { $_ }
    )
}

Describe 'm365-ir.ps1 syntax, encoding, and help' {
    It 'parses with zero PowerShell AST errors (fixes $userUPN: parse errors)' {
        $script:Errors | Should -BeNullOrEmpty
    }

    It 'is saved as UTF-8 with BOM and LF line endings' {
        $script:RawBytes[0] | Should -Be 0xEF
        $script:RawBytes[1] | Should -Be 0xBB
        $script:RawBytes[2] | Should -Be 0xBF
        $script:RawText | Should -Not -Match "`r`n"
    }

    It 'provides comment-based help linking to the GitHub wiki first' {
        $help = Get-Help -Name $script:ScriptPath -Full
        $help.Synopsis | Should -Not -BeNullOrEmpty
        $help.relatedLinks.navigationLink[0].uri | Should -Be 'https://github.com/directorcia/Office365/wiki/Microsoft-365-Incident-Response-Playbook'
    }

    It 'has zero PSScriptAnalyzer findings' {
        $findings = Invoke-ScriptAnalyzer -Path $script:ScriptPath
        $findings | Should -BeNullOrEmpty
    }
}

Describe 'm365-ir.ps1 bug and modernization regressions' {
    It 'contains no bare uncommented https:// URLs parsed as commands' {
        $urlCommands = $script:CommandNames | Where-Object { $_ -match '^https?://' }
        $urlCommands | Should -BeNullOrEmpty
    }

    It 'invokes no retired MSOnline cmdlets' {
        $retired = $script:CommandNames | Where-Object { $_ -in @('Connect-MsolService', 'Set-MsolUser', 'Get-MsolUser') }
        $retired | Should -BeNullOrEmpty
    }

    It 'uses Microsoft Graph per-user MFA requirements endpoint instead of MSOnline' {
        $script:RawText | Should -Match 'graph\.microsoft\.com/beta/users/\$userId/authentication/requirements'
    }

    It 'uses cross-platform cryptographic RNG instead of Windows-only System.Web' {
        $script:RawText | Should -Not -Match 'System\.Web\.Security\.Membership'
        $script:RawText | Should -Match 'System\.Security\.Cryptography\.RandomNumberGenerator'
    }

    It 'properly wraps the sign-in filter Get-Date subexpression' {
        $script:RawText | Should -Not -Match '\$\(Get-Date\)\.AddDays'
        $script:RawText | Should -Match '\$\(\(Get-Date\)\.ToUniversalTime\(\)\.AddDays\(-7\)\.ToString\('
    }

    It 'does not assign to the PowerShell automatic variable $event' {
        $script:RawText | Should -Not -Match 'foreach\s*\(\s*\$event\s+in\b'
    }

    It 'defines the Test-AccountSecurity helper function in the AST' {
        $fn = $script:Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Test-AccountSecurity' }, $true)
        $fn.Count | Should -Be 1
    }
}

Describe 'm365-ir.ps1 accidental-execution safety guard' {
    It 'returns immediately with a warning if executed directly without calling any Connect-* cmdlets' {
        $output = & $script:ScriptPath 3>&1
        $warningText = ($output | ForEach-Object { $_.ToString() }) -join ' '
        $warningText | Should -Match 'interactive incident-response command playbook'
    }
}
