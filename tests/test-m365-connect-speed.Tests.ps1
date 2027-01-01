#requires -Version 5.1
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline Pester 5 tests for test-m365-connect-speed.ps1 (v2.2.0).
.DESCRIPTION
    Upload SAS handling is tested with mocks and without network access.
    Dummy override URLs are assembled at run time. The built-in default is
    read from the script and is never written to test output.
.EXAMPLE
    Invoke-Pester -Path ./tests/test-m365-connect-speed.Tests.ps1
#>

BeforeAll {
    $repoScript = Join-Path -Path (Split-Path -Parent $PSScriptRoot) -ChildPath 'test-m365-connect-speed.ps1'
    $localScript = Join-Path -Path $PSScriptRoot -ChildPath 'test-m365-connect-speed.ps1'
    $script:scriptPath = if (Test-Path -LiteralPath $repoScript) { $repoScript } else { $localScript }
    $script:wikiUrl = 'https://github.com/directorcia/Office365/wiki/Microsoft-365-Connection-Speed-Test'
    $script:signatureQueryName = -join @([char]115, [char]105, [char]103)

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

    . $script:scriptPath
    $script:builtInSasUrl = $AzureUploadConfig.SasUrl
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

    It 'includes the built-in CIAOPS upload configuration' {
        $script:fileText | Should -Match '\$AzureUploadConfig\s*=\s*@\{'
        $script:fileText | Should -Match 'm365testresults'
        $script:fileText | Should -Match 'm365-metric-uploads'
        [string]::IsNullOrWhiteSpace($script:builtInSasUrl) | Should -BeFalse
        (ConvertTo-RedactedUploadUrl -Url $script:builtInSasUrl) | Should -Be 'https://m365testresults.blob.core.windows.net/m365-metric-uploads'
    }

    It 'documents version 2.2.0 and the wiki link' {
        $script:fileText | Should -Match '2\.2\.0'
        $script:fileText | Should -Match ([regex]::Escape($script:wikiUrl))
        $script:fileText | Should -Match 'UploadSasUrlEnvironmentVariable'
        $script:fileText | Should -Match '2027-03-01'
    }

    It 'exposes the upload parameters through Get-Help' {
        $help = Get-Help -Name $script:scriptPath -Full
        $parameterNames = @($help.parameters.parameter | ForEach-Object { $_.name })
        $parameterNames | Should -Contain 'UploadResults'
        $parameterNames | Should -Contain 'UploadSasUrl'
        $parameterNames | Should -Contain 'UploadSasUrlEnvironmentVariable'
        ($help.parameters.parameter | Where-Object { $_.name -eq 'UploadResults' } | Out-String) | Should -Match 'CIAOPS secure Azure Blob Storage'
        ($help.Description | Out-String) | Should -Match 'built-in CIAOPS SAS expires 2027-03-01'
    }
}

Describe 'built-in default SAS' {
    It 'passes SAS validation' {
        $result = Test-M365UploadSasUrl -SasUrl $script:builtInSasUrl
        $result.Valid | Should -BeTrue
        $result.RedactedUrl | Should -Be 'https://m365testresults.blob.core.windows.net/m365-metric-uploads'
        $result.RedactedUrl.Contains('?') | Should -BeFalse
    }

    It 'is used when no override is supplied' {
        $resolved = Resolve-M365UploadSasUrl -DefaultSasUrl $script:builtInSasUrl
        [string]::Equals($resolved, $script:builtInSasUrl) | Should -BeTrue
        (ConvertTo-RedactedUploadUrl -Url $resolved) | Should -Be 'https://m365testresults.blob.core.windows.net/m365-metric-uploads'
    }

    It 'is accepted by Assert-M365UploadSasUrl without a network call' {
        $resolved = Assert-M365UploadSasUrl -DefaultSasUrl $script:builtInSasUrl
        [string]::Equals($resolved, $script:builtInSasUrl) | Should -BeTrue
    }
}

Describe 'upload SAS override precedence' {
    AfterEach {
        Remove-Item -Path 'Env:\M365_UPLOAD_SAS_URL_TEST' -ErrorAction SilentlyContinue
    }

    It 'prefers -UploadSasUrl over the environment variable and the built-in default' {
        $override = Get-DummyUploadSasUrl -Container 'override-container'
        $envUrl = Get-DummyUploadSasUrl -Container 'env-container'
        $env:M365_UPLOAD_SAS_URL_TEST = $envUrl
        $resolved = Resolve-M365UploadSasUrl -UploadSasUrl $override -UploadSasUrlEnvironmentVariable 'M365_UPLOAD_SAS_URL_TEST' -DefaultSasUrl $script:builtInSasUrl
        $resolved | Should -Be $override
    }

    It 'uses the environment variable when -UploadSasUrl is omitted' {
        $envUrl = Get-DummyUploadSasUrl -Container 'env-container'
        $env:M365_UPLOAD_SAS_URL_TEST = $envUrl
        $resolved = Resolve-M365UploadSasUrl -UploadSasUrlEnvironmentVariable 'M365_UPLOAD_SAS_URL_TEST' -DefaultSasUrl $script:builtInSasUrl
        $resolved | Should -Be $envUrl
    }

    It 'stops when the named environment variable is missing' {
        $missingName = 'M365_UPLOAD_SAS_URL_MISSING_TEST'
        Remove-Item -Path ("Env:\" + $missingName) -ErrorAction SilentlyContinue
        { Resolve-M365UploadSasUrl -UploadSasUrlEnvironmentVariable $missingName -DefaultSasUrl $script:builtInSasUrl } |
            Should -Throw '*not set or is empty*'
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
        $result.Error.Contains('?') | Should -BeFalse
        $result.RedactedUrl | Should -Be 'http://example.blob.core.windows.net/m365-metric-uploads'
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
