#Requires -Version 5.1

BeforeAll {
    $script:ScriptPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'asd-mailflow-get.ps1'
    $script:RawBytes = [System.IO.File]::ReadAllBytes($script:ScriptPath)
    $script:RawText  = Get-Content -Path $script:ScriptPath -Raw
    . $script:ScriptPath -NoBrowser
}

Describe 'asd-mailflow-get.ps1 syntax, encoding, help, and PSSA' {
    It 'parses with zero AST errors' {
        $tokens = $null; $errors = $null
        [void][System.Management.Automation.Language.Parser]::ParseFile($script:ScriptPath, [ref]$tokens, [ref]$errors)
        $errors | Should -BeNullOrEmpty
    }

    It 'is saved as UTF-8 with BOM and LF line endings' {
        $script:RawBytes[0] | Should -Be 0xEF
        $script:RawBytes[1] | Should -Be 0xBB
        $script:RawBytes[2] | Should -Be 0xBF
        $script:RawText | Should -Not -Match "`r`n"
    }

    It 'lists the GitHub wiki page as the first .LINK in comment-based help' {
        $help = Get-Help -Name $script:ScriptPath -Full
        $help.relatedLinks.navigationLink[0].uri | Should -Be 'https://github.com/directorcia/Office365/wiki/ASD-Mail-Flow-Configuration-Check'
    }

    It 'has zero PSScriptAnalyzer findings' {
        $findings = Invoke-ScriptAnalyzer -Path $script:ScriptPath
        $findings | Should -BeNullOrEmpty
    }
}

Describe 'Baseline loading and schema mapping' {
    It 'falls back to built-in defaults cleanly under StrictMode when baseline file is missing' {
        $req = Get-BaselineSetting -Path (Join-Path $TestDrive 'does-not-exist.json')
        $req.DisablePlusAddressInRecipients | Should -BeTrue
        $req.SendFromAliasEnabled | Should -BeFalse
        $req.SmtpAuthProtocolEnabled | Should -BeFalse
        $req.LegacyTlsClientsAllowed | Should -BeFalse
        $req.ReplyAllStormEnabled | Should -BeTrue
        $req.ReplyAllStormMinimumRecipients | Should -Be 2500
        $req.ReplyAllStormMinimumReplyAlls | Should -Be 10
        $req.ReplyAllStormBlockDurationHours | Should -Be 6
        $req.MessageRecallEnabled | Should -BeTrue
        $req.MessageRecallMaxAgeDays | Should -Be 1
    }

    It 'honors official mailflow.json keys plusAddressingEnabled and sendFromAliasesEnabled' {
        $customPath = Join-Path $TestDrive 'custom-mailflow.json'
        @{
            general                 = @{ plusAddressingEnabled = $true; sendFromAliasesEnabled = $true }
            security                = @{ smtpAuthProtocolEnabled = $true; legacyTlsClientsAllowed = $false }
            replyAllStormProtection = @{ enabled = $true; minimumRecipients = 1000; minimumReplyAlls = 5; blockDurationHours = 12 }
            messageRecall           = @{ enabled = $true; allowRecallReadMessages = $false; enableRecipientAlerts = $true; alertReadMessagesOnly = $false; maxAgeDays = 7 }
        } | ConvertTo-Json -Depth 5 | Set-Content -Path $customPath -Encoding UTF8

        $req = Get-BaselineSetting -Path $customPath
        $req.DisablePlusAddressInRecipients | Should -BeFalse
        $req.SendFromAliasEnabled | Should -BeTrue
        $req.SmtpAuthProtocolEnabled | Should -BeTrue
        $req.ReplyAllStormMinimumRecipients | Should -Be 1000
        $req.MessageRecallMaxAgeDays | Should -Be 7
    }

    It 'still supports legacy disablePlusAddressInRecipients and sendFromAliasEnabled keys' {
        $legacyPath = Join-Path $TestDrive 'legacy-mailflow.json'
        @{
            general                 = @{ disablePlusAddressInRecipients = $false; sendFromAliasEnabled = $true }
            security                = @{ smtpAuthProtocolEnabled = $false; legacyTlsClientsAllowed = $false }
            replyAllStormProtection = @{ enabled = $true; minimumRecipients = 2500; minimumReplyAlls = 10; blockDurationHours = 6 }
            messageRecall           = @{ enabled = $true; allowRecallReadMessages = $true; enableRecipientAlerts = $true; alertReadMessagesOnly = $true; maxAgeDays = 1 }
        } | ConvertTo-Json -Depth 5 | Set-Content -Path $legacyPath -Encoding UTF8

        $req = Get-BaselineSetting -Path $legacyPath
        $req.DisablePlusAddressInRecipients | Should -BeFalse
        $req.SendFromAliasEnabled | Should -BeTrue
    }
}

Describe 'ConvertTo-RecallAgeDay TimeSpan parsing' {
    It 'parses d.hh:mm:ss strings accurately' {
        ConvertTo-RecallAgeDay -Value '365.00:00:00' | Should -Be 365
        ConvertTo-RecallAgeDay -Value '1.00:00:00' | Should -Be 1
    }

    It 'parses hh:mm:ss strings (< 1 day) as 0 days instead of misreading hours as days' {
        ConvertTo-RecallAgeDay -Value '12:00:00' | Should -Be 0
        ConvertTo-RecallAgeDay -Value '00:00:00' | Should -Be 0
    }

    It 'parses TimeSpan objects and null/blank safely' {
        ConvertTo-RecallAgeDay -Value ([TimeSpan]::FromDays(14)) | Should -Be 14
        ConvertTo-RecallAgeDay -Value $null | Should -Be 0
        ConvertTo-RecallAgeDay -Value '' | Should -Be 0
    }
}

Describe 'Test-Setting, CSV export, and HTML report safety' {
    It 'returns a PSCustomObject that exports populated columns to CSV' {
        $r = Test-Setting -SettingName 'AllowLegacyTLSClients' -CurrentValue $false -RequiredValue $false -Description 'Legacy TLS'
        $r | Should -BeOfType [PSCustomObject]
        $r.Status | Should -Be 'PASS'
        $csvFile = Join-Path $TestDrive 'out.csv'
        @($r) | Select-Object Setting, Description, CurrentValue, RequiredValue, Status | Export-Csv -Path $csvFile -NoTypeInformation -Encoding UTF8
        $imported = Import-Csv -Path $csvFile
        $imported[0].Setting | Should -Be 'AllowLegacyTLSClients'
        $imported[0].CurrentValue | Should -Be 'False'
        $imported[0].Status | Should -Be 'PASS'
    }

    It 'HTML-encodes organization display name and check values and handles 0 passing checks under StrictMode' {
        $failResult = Test-Setting -SettingName 'Test<Setting>' -CurrentValue '<script>alert(1)</script>' -RequiredValue 'Safe' -Description 'Desc & check'
        $org = [PSCustomObject]@{ DisplayName = 'Contoso <Labs> & Co'; Identity = 'id<1>' }
        $htmlFile = Join-Path $TestDrive 'report.html'

        $ok = Export-HTMLReport -CheckResults @($failResult) -OrgConfig $org -OutputPath $htmlFile
        $ok | Should -BeTrue
        $content = Get-Content -Path $htmlFile -Raw
        $content | Should -Not -Match '<script>alert\(1\)</script>'
        $content | Should -Match 'Contoso &lt;Labs&gt; &amp; Co'
        $content | Should -Match '0 out of 1 checks passed'
    }
}

Describe 'Invoke-MailFlowCheck end-to-end with mocked Exchange Online cmdlets' {
    BeforeAll {
        function global:Get-TransportConfig { param($ErrorAction) }
    }
    It 'evaluates all 13 checks cleanly and writes HTML + populated CSV without launching a browser' {
        Mock Get-TransportConfig {
            [PSCustomObject]@{
                SmtpClientAuthenticationDisabled        = $true
                AllowLegacyTLSClients                   = $null
                ReplyAllStormProtectionEnabled          = $true
                ReplyAllStormDetectionMinimumRecipients = 2500
                ReplyAllStormDetectionMinimumReplies    = 10
                ReplyAllStormBlockDurationHours         = 6
            }
        }

        $mockOrg = [PSCustomObject]@{
            DisplayName                                            = 'CIAOPS Lab'
            Identity                                               = 'ciaopslabs.onmicrosoft.com'
            DisablePlusAddressInRecipients                         = $true
            SendFromAliasEnabled                                   = $false
            MessageRecallEnabled                                   = $null
            RecallReadMessagesEnabled                              = $null
            MessageRecallAlertRecipientsEnabled                    = $true
            MessageRecallAlertRecipientsReadMessagesOnlyEnabled    = $true
            MessageRecallMaxRecallableAge                          = '1.00:00:00'
        }

        $script:HTMLPath = Join-Path $TestDrive 'e2e.html'
        $CSVPath = Join-Path $TestDrive 'e2e.csv'
        $ExportToCSV = $true

        $req = Get-BaselineSetting -Path (Join-Path $TestDrive 'nonexistent.json')
        $results = Invoke-MailFlowCheck -Requirements $req -OrgConfig $mockOrg -NoBrowser

        @($results).Count | Should -Be 13
        @($results | Where-Object { $_.Compliant }).Count | Should -Be 13
        Test-Path $script:HTMLPath | Should -BeTrue
        Test-Path $CSVPath | Should -BeTrue
        (Import-Csv -Path $CSVPath).Count | Should -Be 13
        (Import-Csv -Path $CSVPath)[0].Setting | Should -Be 'DisablePlusAddressInRecipients'
    }
}
