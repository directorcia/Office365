#requires -Version 5.1
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline Pester 5 tests for test-m365-connect-speed.ps1 (v2.1.0).
.DESCRIPTION
    Upload SAS handling is tested with mocks and without network access.
    Dummy SAS URLs are assembled at run time so the repository contains no
    signature query literal.
.EXAMPLE
    Invoke-Pester -Path ./tests/test-m365-connect-speed.Tests.ps1
#>

BeforeAll {
    $repoScript = Join-Path -Path (Split-Path -Parent $PSScriptRoot) -ChildPath 'test-m365-connect-speed.ps1'
    $localScript = Join-Path -Path $PSScriptRoot -ChildPath 'test-m365-connect-speed.ps1'
    $script:scriptPath = if (Test-Path -LiteralPath $repoScript) { $repoScript } else { $localScript }
    $script:wikiUrl = 'https://github.com/directorcia/Office365/wiki/Microsoft-365-Connection-Speed-Test'
    $script:signatureQueryName = -join @([char]115, [char]105, [char]103)
    $script:signatureQueryLiteral = $script:signatureQueryName + '='

    function Get-DummyUploadSasUrl {
        param(
            [string]$Scheme = 'https',
            [string]$HostName = 'example.blob.core.windows.net',
            [string]$Container = 'm365-metric-uploads',
            [string]$Permissions = 'cw',
            [string]$Expiry = '2099-01-01T00:00:00Z',
            [switch]$OmitSignature,
            [switch]$OmitExpiry,
            [switch]$OmitPermissions
        )

        $parts = New-Object 'System.Collections.Generic.List[string]'
        if (-not $OmitPermissions) {
            $parts.Add("sp=$Permissions")
        }
        if (-not $OmitExpiry) {
            $parts.Add("se=$Expiry")
        }
        $parts.Add('sr=c')
        if (-not $OmitSignature) {
            $parts.Add("$($script:signatureQueryName)=dGVzdC1zaWduYXR1cmU")
        }

        return ('{0}://{1}/{2}?{3}' -f $Scheme, $HostName, $Container, ($parts -join '&'))
    }

    function Invoke-SpeedTestScript {
        param([hashtable]$Parameters = @{})
        $script:runError = $null
        $output = @()
        try {
            $output = @(& $script:scriptPath @Parameters)
        }
        catch {
            $script:runError = $_
        }
        return $output
    }

    . $script:scriptPath
}

Describe 'test-m365-connect-speed.ps1 file contents' {
    BeforeAll {
        $script:fileText = Get-Content -LiteralPath $script:scriptPath -Raw
        $script:tokens = $null
        $script:parseErrors = $null
        $null = [System.Management.Automation.Language.Parser]::ParseFile($script:scriptPath, [ref]$script:tokens, [ref]$script:parseErrors)
    }

    It 'parses with no errors' {
        $script:parseErrors.Count | Should -Be 0
    }

    It 'contains no signature query literal or embedded SAS URL' {
        $script:fileText.Contains($script:signatureQueryLiteral) | Should -BeFalse
        $script:fileText | Should -Not -Match 'blob\.core\.windows\.net/[^\s''"]+\?'
        $script:fileText | Should -Not -Match '\$AzureUploadConfig\s*=\s*@\{[\s\S]*SasUrl'
    }

    It 'documents version 2.1.0 and the wiki link' {
        $script:fileText | Should -Match '2\.1\.0'
        $script:fileText | Should -Match ([regex]::Escape($script:wikiUrl))
        $script:fileText | Should -Match 'UploadSasUrlEnvironmentVariable'
    }

    It 'exposes the upload parameters through Get-Help' {
        $help = Get-Help -Name $script:scriptPath -Full
        $parameterNames = @($help.parameters.parameter | ForEach-Object { $_.name })
        $parameterNames | Should -Contain 'UploadResults'
        $parameterNames | Should -Contain 'UploadSasUrl'
        $parameterNames | Should -Contain 'UploadSasUrlEnvironmentVariable'
        ($help.Description | Out-String) | Should -Match 'built-in upload URL'
        ($help.Examples | Out-String) | Should -Match 'UploadSasUrlEnvironmentVariable'
    }
}

Describe 'upload SAS URL requirement' {
    It 'stops when -UploadResults is used without a URL' {
        Mock Get-PublicIPAddress { throw 'Network call was not expected' }
        Mock Send-AzureBlobFile { throw 'Upload was not expected' }

        { & $script:scriptPath -UploadResults -NoPrompt -NoBrowser } | Should -Throw '*upload SAS URL*'
        Should -Invoke Get-PublicIPAddress -Times 0 -Scope It
        Should -Invoke Send-AzureBlobFile -Times 0 -Scope It
    }

    It 'stops when the named environment variable is missing' {
        $missingName = 'M365_UPLOAD_SAS_URL_MISSING_TEST'
        Remove-Item -Path ("Env:\" + $missingName) -ErrorAction SilentlyContinue
        Mock Get-PublicIPAddress { throw 'Network call was not expected' }

        { & $script:scriptPath -UploadResults -UploadSasUrlEnvironmentVariable $missingName -NoPrompt -NoBrowser } |
            Should -Throw '*not set or is empty*'
        Should -Invoke Get-PublicIPAddress -Times 0 -Scope It
    }
}

Describe 'Test-M365UploadSasUrl' {
    It 'accepts a future HTTPS blob URL with create and write permissions' {
        $url = Get-DummyUploadSasUrl -Permissions 'cw'
        $result = Test-M365UploadSasUrl -SasUrl $url
        $result.Valid | Should -BeTrue
        $result.RedactedUrl | Should -Be 'https://example.blob.core.windows.net/m365-metric-uploads'
        $result.RedactedUrl.Contains('?') | Should -BeFalse
    }

    It 'accepts create, write and add together' {
        $result = Test-M365UploadSasUrl -SasUrl (Get-DummyUploadSasUrl -Permissions 'cwa')
        $result.Valid | Should -BeTrue
    }

    It 'accepts a sovereign-cloud blob host' {
        $result = Test-M365UploadSasUrl -SasUrl (Get-DummyUploadSasUrl -HostName 'example.blob.core.usgovcloudapi.net')
        $result.Valid | Should -BeTrue
    }

    It 'rejects read and list permissions' {
        $result = Test-M365UploadSasUrl -SasUrl (Get-DummyUploadSasUrl -Permissions 'rl')
        $result.Valid | Should -BeFalse
        $result.Error | Should -Match 'create, write and/or add'
        $result.Error | Should -Not -Match ([regex]::Escape((Get-DummyUploadSasUrl -Permissions 'rl')))
    }

    It 'rejects an expired expiry' {
        $result = Test-M365UploadSasUrl -SasUrl (Get-DummyUploadSasUrl -Expiry '2020-01-01T00:00:00Z')
        $result.Valid | Should -BeFalse
        $result.Error | Should -Match 'expired'
    }

    It 'rejects HTTP URLs' {
        $result = Test-M365UploadSasUrl -SasUrl (Get-DummyUploadSasUrl -Scheme 'http')
        $result.Valid | Should -BeFalse
        $result.Error | Should -Match 'HTTPS'
    }

    It 'rejects a URL that is not Azure Blob Storage' {
        $result = Test-M365UploadSasUrl -SasUrl (Get-DummyUploadSasUrl -HostName 'example.contoso.com')
        $result.Valid | Should -BeFalse
        $result.Error | Should -Match 'Azure Blob Storage'
    }

    It 'redacts the query string when reporting a validation error' {
        $url = Get-DummyUploadSasUrl -Scheme 'http'
        $result = Test-M365UploadSasUrl -SasUrl $url
        $result.Error | Should -Match 'http://example.blob.core.windows.net/m365-metric-uploads'
        $result.Error.Contains($script:signatureQueryLiteral) | Should -BeFalse
        $result.Error.Contains('?') | Should -BeFalse
        $result.RedactedUrl | Should -Be 'http://example.blob.core.windows.net/m365-metric-uploads'
    }
}

Describe 'Resolve-M365UploadSasUrl' {
    AfterEach {
        Remove-Item -Path 'Env:\M365_UPLOAD_SAS_URL_TEST' -ErrorAction SilentlyContinue
    }

    It 'returns a URL supplied with -UploadSasUrl' {
        $url = Get-DummyUploadSasUrl
        Resolve-M365UploadSasUrl -UploadSasUrl $url | Should -Be $url
    }

    It 'reads the URL from the named environment variable' {
        $url = Get-DummyUploadSasUrl
        $env:M365_UPLOAD_SAS_URL_TEST = $url
        Resolve-M365UploadSasUrl -UploadSasUrlEnvironmentVariable 'M365_UPLOAD_SAS_URL_TEST' | Should -Be $url
    }

    It 'does not fall back to a built-in URL' {
        { Resolve-M365UploadSasUrl } | Should -Throw '*does not contain a built-in upload URL*'
    }
}

Describe 'Send-AzureBlobFile validation' {
    It 'refuses to upload when the SAS URL is invalid and does not need the network' {
        $tempFile = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ('m365-upload-test-' + [guid]::NewGuid().ToString('N') + '.txt')
        Set-Content -LiteralPath $tempFile -Value 'offline-test' -Encoding utf8
        try {
            $result = Send-AzureBlobFile -FilePath $tempFile -SasUrl (Get-DummyUploadSasUrl -Permissions 'rl')
            $result.Success | Should -BeFalse
            $result.Error | Should -Match 'create, write and/or add'
        }
        finally {
            Remove-Item -LiteralPath $tempFile -Force -ErrorAction SilentlyContinue
        }
    }
}
