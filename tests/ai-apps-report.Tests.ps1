#requires -Version 5.1
$scriptPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'ai-apps-report.ps1'
. $scriptPath

function New-TestAiInventory {
    [pscustomobject]@{
        Findings = New-Object 'System.Collections.Generic.List[object]'
        Warnings = New-Object 'System.Collections.Generic.List[object]'
        Coverage = New-Object 'System.Collections.Generic.List[object]'
        Keys = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        Catalog = $null
    }
}

Describe 'Catalog loading, online refresh, and offline fallback' {
    AfterEach {
        Reset-AiCatalog
    }

    It 'validates the repository sidecar ai-apps-catalog.json and compiles all regex patterns' {
        $repoCatalog = Join-Path (Split-Path -Parent $PSScriptRoot) 'ai-apps-catalog.json'
        Test-Path -LiteralPath $repoCatalog | Should Be $true
        $state = New-TestAiInventory
        $meta = Initialize-AiCatalog -State $state -Path $repoCatalog
        $meta.Version | Should Be '2026.11.30'
        $state.Warnings.Count | Should Be 0
        $meta.RuleCount | Should Be $script:AiBuiltInProducts.Count
    }

    It 'merges custom local catalog products and CLI tools with the built-in catalog' {
        $customPath = Join-Path $TestDrive 'custom-catalog.json'
        @'
{
  "version": "2026.12.01-custom",
  "products": [
    { "product": "Contoso Copilot Pro", "pattern": "\\bcontoso-ai\\b" }
  ],
  "cliTools": ["contoso-ai-cli"]
}
'@ | Set-Content -LiteralPath $customPath
        $state = New-TestAiInventory
        $meta = Initialize-AiCatalog -State $state -Path $customPath -PathExplicit $true
        $meta.Version | Should Be '2026.12.01-custom'
        (Get-AiMatch 'contoso-ai-desktop').Confidence | Should Be 'Known AI-capable product'
        (Get-AiMatch 'Ollama').Confidence | Should Be 'Known AI-capable product'
        ($script:AiCliTools -contains 'contoso-ai-cli') | Should Be $true
    }

    Context 'Online download behavior' {
        It 'downloads and caches a remote catalog when UpdateCatalog is requested' {
            Mock Invoke-AiCatalogDownload {
                '{"version":"2027.01.15-remote","products":[{"product":"FutureAI","pattern":"\\bfuture-ai\\b"}]}'
            }
            $cachePath = Join-Path $TestDrive 'cached\ai-apps-catalog.json'
            $state = New-TestAiInventory
            $meta = Initialize-AiCatalog -State $state -Path $cachePath -RefreshOnline -Uri 'https://example.test/catalog.json'
            $meta.Version | Should Be '2027.01.15-remote'
            Test-Path -LiteralPath $cachePath | Should Be $true
            (Get-AiMatch 'future-ai-helper').Confidence | Should Be 'Known AI-capable product'
            $state.Warnings.Count | Should Be 0
        }

        It 'falls back cleanly to local or built-in rules when online download fails' {
            Mock Invoke-AiCatalogDownload { throw 'No network connection' }
            $missingPath = Join-Path $TestDrive 'missing-catalog.json'
            $state = New-TestAiInventory
            $meta = Initialize-AiCatalog -State $state -Path $missingPath -RefreshOnline -Uri 'https://example.test/catalog.json' -WarningAction SilentlyContinue
            $meta.Version | Should Be $script:AiBuiltInCatalogVersion
            $state.Warnings.Count | Should Be 1
            $state.Warnings[0].Message | Should Match 'falling back'
            (Get-AiMatch 'ChatGPT').Confidence | Should Be 'Known AI-capable product'
        }
    }

    It 'rejects non-HTTPS catalog URLs' {
        { Invoke-AiCatalogDownload -Uri 'http://insecure.example.test/catalog.json' } | Should Throw 'HTTPS'
    }
}

Describe 'AI product detection and source failures' {
    It 'separates known products, keyword candidates and unrelated names' {
        (Get-AiMatch 'Microsoft.Copilot').Confidence | Should Be 'Known AI-capable product'
        (Get-AiMatch 'Ollama').Confidence | Should Be 'Known AI-capable product'
        (Get-AiMatch 'Coding helper' '' 'saoudriz.claude-dev').Confidence | Should Be 'Known AI-capable product'
        (Get-AiMatch 'Writing helper' 'An AI-powered writing assistant').Confidence | Should Be 'Possible AI product'
        (Get-AiMatch 'Paint' 'Mail and calendar') | Should BeNullOrEmpty
        (Get-AiMatch 'Container' 'Continue a task with a cursor') | Should BeNullOrEmpty
    }

    It 'deduplicates identical evidence but retains different profiles and versions' {
        $state = New-TestAiInventory
        Add-AiFinding $state 'ChatGPT' '' '1' 'Browser extension' 'user' 'Chrome / Default' 'path' 'id'
        Add-AiFinding $state 'ChatGPT' '' '1' 'Browser extension' 'user' 'Chrome / Default' 'path' 'id'
        Add-AiFinding $state 'ChatGPT' '' '2' 'Browser extension' 'user' 'Chrome / Default' 'path2' 'id'
        Add-AiFinding $state 'ChatGPT' '' '1' 'Browser extension' 'user' 'Chrome / Profile 1' 'path3' 'id'
        $state.Findings.Count | Should Be 3
    }

    It 'matches AI publisher metadata for a generically named installed application' {
        (Get-AiMatch 'Assistant' 'Anthropic Inc. AI-powered assistant').Confidence |
            Should Be 'Possible AI product'
    }

    It 'records failures and preserves other sources rather than reporting complete coverage' {
        $state = New-TestAiInventory
        Invoke-AiSource $state 'Denied registry' { throw 'Access denied' } -WarningAction SilentlyContinue
        Invoke-AiSource $state 'Readable source' {
            Add-AiFinding $state 'Ollama' '' '1' 'Installed application' 'user' 'source' 'path'
        }
        $state.Warnings.Count | Should Be 1
        $state.Warnings[0].Message | Should Match 'Access denied'
        $state.Coverage[0].Status | Should Be 'Partial / failed'
        $state.Coverage[1].Status | Should Be 'Scanned'
        $state.Findings.Count | Should Be 1
    }
}

Describe 'Browser extension inventory' {
    It 'resolves localized Chromium manifests across profiles and retains malformed-file warnings' {
        $root = Join-Path $TestDrive 'Chromium'
        $first = Join-Path $root 'Default\Extensions\abc\1.0'
        $second = Join-Path $root 'Profile 1\Extensions\def\2.0'
        $bad = Join-Path $root 'Profile 1\Extensions\bad\1.0'
        New-Item -ItemType Directory -Path (Join-Path $first '_locales\en'), $second, $bad -Force | Out-Null
        '{"name":"__MSG_title__","description":"__MSG_desc__","default_locale":"en","version":"1.0"}' |
            Set-Content -LiteralPath (Join-Path $first 'manifest.json')
        '{"title":{"message":"ChatGPT helper"},"Title":{"message":"Unrelated title"},"desc":{"message":"AI-powered assistant"}}' |
            Set-Content -LiteralPath (Join-Path $first '_locales\en\messages.json')
        '{"name":"Writing helper","description":"Generative AI assistant","version":"2.0"}' |
            Set-Content -LiteralPath (Join-Path $second 'manifest.json')
        '{ invalid json' | Set-Content -LiteralPath (Join-Path $bad 'manifest.json')

        $state = New-TestAiInventory
        Invoke-AiSource $state 'Chrome' {
            Read-AiChromiumExtensions $state $root 'Chrome' 'test-user'
        } -WarningAction SilentlyContinue
        $state.Findings.Count | Should Be 2
        $state.Findings[0].Name | Should Be 'ChatGPT helper'
        $state.Findings[0].Source | Should Be 'Chrome / Default'
        $state.Findings[1].Source | Should Be 'Chrome / Profile 1'
        $state.Findings[1].Confidence | Should Be 'Possible AI product'
        $state.Warnings.Count | Should Be 1
        $state.Coverage[0].Status | Should Be 'Partial'
    }

    It 'reads localized Firefox XPI archives and unpacked extensions without extracting them' {
        $root = Join-Path $TestDrive 'Firefox'
        $extensions = Join-Path $root 'profile.default\extensions'
        New-Item -ItemType Directory -Path (Join-Path $extensions 'unpacked') -Force | Out-Null
        '{"name":"Perplexity","version":"1.0"}' |
            Set-Content -LiteralPath (Join-Path $extensions 'unpacked\manifest.json')
        Add-Type -AssemblyName System.IO.Compression
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $xpi = Join-Path $extensions 'claude@example.xpi'
        $archive = [IO.Compression.ZipFile]::Open($xpi, [IO.Compression.ZipArchiveMode]::Create)
        try {
            # Standard XPI entry names use forward slashes on both .NET runtimes.
            $entries = @{
                'manifest.json' = '{"name":"__MSG_title__","description":"AI-powered helper","default_locale":"en","version":"3.0"}'
                '_locales/en/messages.json' = '{"title":{"message":"Claude helper"},"Title":{"message":"Unrelated title"}}'
            }
            foreach ($entryName in $entries.Keys) {
                $writer = New-Object IO.StreamWriter($archive.CreateEntry($entryName).Open())
                try { $writer.Write($entries[$entryName]) }
                finally { $writer.Dispose() }
            }
        }
        finally { $archive.Dispose() }
        $state = New-TestAiInventory
        Read-AiFirefoxExtensions $state $root 'test-user'
        $state.Findings.Count | Should Be 2
        @($state.Findings | Where-Object Name -eq 'Claude helper').Count | Should Be 1
        @($state.Findings | Where-Object Name -eq 'Perplexity').Count | Should Be 1
        $state.Warnings.Count | Should Be 0
        # Disposed archive handles allow an immediate move after scanning.
        Move-Item -LiteralPath $xpi -Destination (Join-Path $extensions 'moved.xpi') -ErrorAction Stop
    }

    It 'falls back to an available English locale when the declared Chromium locale is missing' {
        $root = Join-Path $TestDrive 'FallbackChromium'
        $directory = Join-Path $root 'Default\Extensions\localized\1.0'
        New-Item -ItemType Directory -Path (Join-Path $directory '_locales\en_US') -Force | Out-Null
        '{"name":"__MSG_title__","description":"AI assistant","default_locale":"en-GB","version":"1.0"}' |
            Set-Content -LiteralPath (Join-Path $directory 'manifest.json')
        '{"title":{"message":"ChatGPT localized fallback"}}' |
            Set-Content -LiteralPath (Join-Path $directory '_locales\en_US\messages.json')
        $state = New-TestAiInventory
        Read-AiChromiumExtensions $state $root 'Chrome' 'user'
        $state.Findings.Count | Should Be 1
        $state.Findings[0].Name | Should Be 'ChatGPT localized fallback'
        $state.Warnings.Count | Should Be 0
    }

    It 'resolves enabled and disabled extension states from Chromium and Firefox profile metadata' {
        $chromeRoot = Join-Path $TestDrive 'StateChromium'
        $enabledExt = Join-Path $chromeRoot 'Default\Extensions\extenabled\1.0'
        $disabledExt = Join-Path $chromeRoot 'Default\Extensions\extdisabled\1.0'
        New-Item -ItemType Directory -Path $enabledExt, $disabledExt -Force | Out-Null
        '{"name":"ChatGPT enabled","version":"1.0"}' | Set-Content -LiteralPath (Join-Path $enabledExt 'manifest.json')
        '{"name":"Claude disabled","version":"1.0"}' | Set-Content -LiteralPath (Join-Path $disabledExt 'manifest.json')
        '{"extensions":{"settings":{"extenabled":{"state":1},"extdisabled":{"state":0,"disable_reasons":[8192]}}}}' |
            Set-Content -LiteralPath (Join-Path $chromeRoot 'Default\Secure Preferences')

        $ffRoot = Join-Path $TestDrive 'StateFirefox'
        $ffProfile = Join-Path $ffRoot 'profile.default'
        $ffUnpacked = Join-Path $ffProfile 'extensions\perplexity@example'
        New-Item -ItemType Directory -Path $ffUnpacked -Force | Out-Null
        '{"name":"Perplexity","version":"2.0"}' | Set-Content -LiteralPath (Join-Path $ffUnpacked 'manifest.json')
        '{"addons":[{"id":"perplexity@example","active":false,"userDisabled":true}]}' |
            Set-Content -LiteralPath (Join-Path $ffProfile 'extensions.json')

        $state = New-TestAiInventory
        Read-AiChromiumExtensions $state $chromeRoot 'Edge' 'user'
        Read-AiFirefoxExtensions $state $ffRoot 'user' 'Zen Browser'
        $state.Findings.Count | Should Be 3
        (@($state.Findings | Where-Object Name -eq 'ChatGPT enabled')[0]).Status | Should Be 'Enabled (Secure Preferences)'
        (@($state.Findings | Where-Object Name -eq 'Claude disabled')[0]).Status | Should Be 'Disabled (Secure Preferences)'
        $zenFinding = @($state.Findings | Where-Object Name -eq 'Perplexity')[0]
        $zenFinding.Status | Should Be 'Disabled (extensions.json)'
        $zenFinding.Source | Should Be 'Zen Browser / profile.default'
    }

    It 'detects Start Menu application shortcuts and installed browser PWA shortcuts' {
        $shortcutRoot = Join-Path $TestDrive 'StartMenu'
        $targetExe = Join-Path $TestDrive 'Grok.exe'
        New-Item -ItemType Directory -Path $shortcutRoot -Force | Out-Null
        '' | Set-Content -LiteralPath $targetExe

        $shell = New-Object -ComObject WScript.Shell
        $appLnk = $null
        $pwaLnk = $null
        try {
            $appLnk = $shell.CreateShortcut((Join-Path $shortcutRoot 'Grok Desktop.lnk'))
            $appLnk.TargetPath = $targetExe
            $appLnk.Description = 'xAI assistant'
            $appLnk.Save()

            $pwaLnk = $shell.CreateShortcut((Join-Path $shortcutRoot 'NotebookLM.lnk'))
            $pwaLnk.TargetPath = $targetExe
            $pwaLnk.Arguments = '--profile-directory=Default --app-id=notebooklm123'
            $pwaLnk.Save()
        }
        finally {
            if ($null -ne $appLnk) { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($appLnk) }
            if ($null -ne $pwaLnk) { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($pwaLnk) }
            [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($shell)
        }

        $state = New-TestAiInventory
        Read-AiShortcuts $state $shortcutRoot 'test-user' 'User Start Menu'
        $state.Findings.Count | Should Be 2
        (@($state.Findings | Where-Object Name -eq 'Grok Desktop')[0]).Kind | Should Be 'Application shortcut'
        (@($state.Findings | Where-Object Name -eq 'NotebookLM')[0]).Kind | Should Be 'Browser web app shortcut'
        (@($state.Findings | Where-Object Name -eq 'NotebookLM')[0]).Status | Should Be 'Installed PWA / web app shortcut'
    }
}

Describe 'Administrator guidance' {
    BeforeEach {
        $script:guidanceFolder = Join-Path $TestDrive "user's report folder"
        New-Item -ItemType Directory -Path $script:guidanceFolder -Force | Out-Null
        $script:guidanceScript = Join-Path $script:guidanceFolder 'inventory tool.ps1'
        @'
param([string]$OutputPath, [switch]$NoLaunch)
[pscustomobject]@{ ReportPath = $OutputPath; NoLaunch = $NoLaunch.IsPresent }
'@ | Set-Content -LiteralPath $script:guidanceScript
        $script:originalReport = Join-Path $script:guidanceFolder 'original report.html'
    }

    It 'provides an executable command that handles spaces and apostrophes and preserves NoLaunch' {
        $guidance = Get-AiElevationGuidance -Elevated $false -ScriptPath $script:guidanceScript `
            -ReportPath $script:originalReport -SkipLaunch
        $guidance | Should Match 'Run as administrator'
        $commands = @($guidance -split '\r?\n' | Where-Object { $_.TrimStart().StartsWith("& '") })
        $commands[0] | Should Match ' -Elevate '
        $command = @($commands | Where-Object { $_ -notlike '* -Elevate*' })[0].Trim()
        $result = & ([scriptblock]::Create($command))
        (Split-Path -Parent $result.ReportPath) | Should Be $script:guidanceFolder
        (Split-Path -Leaf $result.ReportPath) | Should Match '^AI-apps-admin-\d{8}-\d{6}\.html$'
        $result.ReportPath | Should Not Be $script:originalReport
        $result.NoLaunch | Should Be $true
    }

    It 'retains automatic launch when NoLaunch was not selected' {
        $guidance = Get-AiElevationGuidance -Elevated $false -ScriptPath $script:guidanceScript `
            -ReportPath $script:originalReport
        $command = @($guidance -split '\r?\n' | Where-Object {
                $_.TrimStart().StartsWith("& '") -and $_ -notlike '* -Elevate*'
            })[0].Trim()
        $result = & ([scriptblock]::Create($command))
        $result.NoLaunch | Should Be $false
    }

    It 'does not suggest elevation when already elevated' {
        Get-AiElevationGuidance -Elevated $true -ScriptPath $script:guidanceScript `
            -ReportPath $script:originalReport | Should BeNullOrEmpty
    }

    It 'retains readable and safely encoded instructions in the report' {
        $state = New-TestAiInventory
        $guidance = Get-AiElevationGuidance -Elevated $false -ScriptPath $script:guidanceScript `
            -ReportPath $script:originalReport
        Add-AiScanWarning $state 'Permissions' $guidance -WarningAction SilentlyContinue
        $html = ConvertTo-AiHtml $state 'device' (Get-Date) (Get-Date)
        $html | Should Match 'Run as administrator'
        $html | Should Match '<br>'
        $html | Should Match 'user&#39;&#39;s report folder'
        $html | Should Match 'AI-apps-admin-\{0\}.html'
    }

    It 'starts an encoded elevated command and does not propagate the Elevate switch' {
        Mock Get-Process {
            [pscustomobject]@{ Path = 'C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe' }
        }
        $script:elevationArgumentList = $null
        Mock Start-Process {
            $script:elevationArgumentList = $ArgumentList
        }
        Invoke-AiElevation -ScriptPath $script:guidanceScript -ReportPath $script:originalReport -SkipLaunch
        Assert-MockCalled Start-Process -Times 1 -Exactly -Scope It -ParameterFilter {
            $Verb -eq 'RunAs' -and
            $FilePath -eq 'C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe' -and
            $ArgumentList[2] -eq '-EncodedCommand'
        }
        $encodedIndex = [Array]::IndexOf($script:elevationArgumentList, '-EncodedCommand') + 1
        $decoded = [Text.Encoding]::Unicode.GetString(
            [Convert]::FromBase64String($script:elevationArgumentList[$encodedIndex]))
        $decoded | Should Match 'inventory tool\.ps1'
        $decoded | Should Match '-NoLaunch'
        $decoded | Should Not Match ' -Elevate'
    }

    It 'reports a declined or failed elevation request explicitly' {
        Mock Get-Process {
            [pscustomobject]@{ Path = 'powershell.exe' }
        }
        Mock Start-Process { throw 'The operation was canceled by the user.' }
        { Invoke-AiElevation -ScriptPath $script:guidanceScript -ReportPath $script:originalReport } |
            Should Throw 'elevation was not approved'
    }
}

Describe 'HTML reporting and automatic launch' {
    BeforeEach {
        $script:inventory = New-TestAiInventory
        Mock Get-AiDeviceInventory { $script:inventory }
        Mock Start-Process {}
    }

    It 'encodes all inventory fields and labels partial coverage' {
        $state = New-TestAiInventory
        Add-AiFinding $state 'ChatGPT <script>alert(1)</script>' '' '1' 'Browser extension' 'A&B' 'Chrome' '<path>' 'id'
        Add-AiScanWarning $state '<source>' '<denied>' -WarningAction SilentlyContinue
        $state.Coverage.Add([pscustomobject]@{ Source = '<registry>'; Status = 'Partial' })
        $html = ConvertTo-AiHtml $state '<device>' (Get-Date) (Get-Date)
        $html | Should Match 'ChatGPT &lt;script&gt;alert\(1\)&lt;/script&gt;'
        $html | Should Match 'A&amp;B'
        $html | Should Match '&lt;device&gt;'
        $html | Should Match '&lt;source&gt;'
        $html | Should Match '&lt;registry&gt;'
        $html | Should Match 'Scan completed with coverage warnings'
        $html | Should Not Match '<script>alert\(1\)</script>'
        $html | Should Match 'Distinct matched names'
        $html | Should Match 'Scan duration'
        $html | Should Match 'Export visible rows to CSV'
        $html | Should Match 'Export visible rows to JSON'
        $html | Should Match 'Toggle light / dark'
        $html | Should Match '<option>Browser extension</option>'
    }

    It 'saves a persistent HTML report and launches it by default' {
        $path = Join-Path $TestDrive 'reports\AI report.html'
        $result = Invoke-AiDeviceReport -Path $path
        Test-Path -LiteralPath $result.ReportPath | Should Be $true
        (Get-Content -LiteralPath $path -Raw) | Should Match 'No AI matches found'
        Assert-MockCalled Start-Process -Times 1 -Exactly -Scope It -ParameterFilter { $FilePath -eq $path }
    }

    It 'does not launch when requested' {
        $path = Join-Path $TestDrive 'no-launch.html'
        $result = Invoke-AiDeviceReport -Path $path -SkipLaunch
        Test-Path -LiteralPath $result.ReportPath | Should Be $true
        Assert-MockCalled Start-Process -Times 0 -Exactly -Scope It
        Assert-MockCalled Get-AiDeviceInventory -Times 1 -Exactly -Scope It -ParameterFilter {
            $ReportPath -eq $path -and $SkipLaunch
        }
    }

    It 'surfaces browser launch failures while preserving the saved report' {
        Mock Start-Process { throw 'No file association' }
        $path = Join-Path $TestDrive 'launch-failed.html'
        { Invoke-AiDeviceReport -Path $path } | Should Throw 'automatic launch failed'
        Test-Path -LiteralPath $path | Should Be $true
    }

    It 'rejects invalid output formats before scanning' {
        { Invoke-AiDeviceReport -Path (Join-Path $TestDrive 'report.txt') } | Should Throw 'must end in'
        Assert-MockCalled Get-AiDeviceInventory -Times 0 -Exactly -Scope It
    }

    It 'launches an elevated process without starting a normal scan when requested' {
        Mock Test-AiIsElevated { $false }
        Mock Invoke-AiElevation {}
        $result = Invoke-AiDeviceReport -Path (Join-Path $TestDrive 'elevated.html') -RequestElevation
        $result.ElevationRequested | Should Be $true
        $result.ReportPath | Should BeNullOrEmpty
        Assert-MockCalled Invoke-AiElevation -Times 1 -Exactly -Scope It -ParameterFilter {
            $ReportPath -like '*elevated.html'
        }
        Assert-MockCalled Get-AiDeviceInventory -Times 0 -Exactly -Scope It
        Assert-MockCalled Start-Process -Times 0 -Exactly -Scope It
    }

    It 'continues normally when elevation was requested in an elevated process' {
        Mock Test-AiIsElevated { $true }
        Mock Invoke-AiElevation {}
        $result = Invoke-AiDeviceReport -Path (Join-Path $TestDrive 'already-elevated.html') `
            -RequestElevation -SkipLaunch
        Test-Path -LiteralPath $result.ReportPath | Should Be $true
        Assert-MockCalled Invoke-AiElevation -Times 0 -Exactly -Scope It
        Assert-MockCalled Get-AiDeviceInventory -Times 1 -Exactly -Scope It
    }
}
