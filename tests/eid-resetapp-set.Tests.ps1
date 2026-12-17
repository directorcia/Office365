#Requires -Version 5.1

BeforeAll {
    $script:ScriptPath = if ($env:EID_RESETAPP_TEST_SCRIPT) {
        $env:EID_RESETAPP_TEST_SCRIPT
    }
    else {
        Join-Path (Split-Path -Parent $PSScriptRoot) 'eid-resetapp-set.ps1'
    }

    $script:Tokens = $null
    $script:ParseErrors = $null
    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile($script:ScriptPath, [ref]$script:Tokens, [ref]$script:ParseErrors)

    if ($script:ParseErrors.Count -eq 0) {
        . $script:ScriptPath
    }
}

Describe 'eid-resetapp-set.ps1 syntax, encoding, and help' {
    It 'parses with zero PowerShell AST errors (regression for line 108 $Path: bug)' {
        $script:ParseErrors.Count | Should -Be 0
    }

    It 'uses UTF-8 with BOM and LF line endings' {
        $bytes = [System.IO.File]::ReadAllBytes($script:ScriptPath)
        $bytes.Length | Should -BeGreaterThan 3
        $bytes[0] | Should -Be 0xEF
        $bytes[1] | Should -Be 0xBB
        $bytes[2] | Should -Be 0xBF
        $raw = [System.Text.Encoding]::UTF8.GetString($bytes)
        $raw.Contains("`r`n") | Should -BeFalse
    }

    It 'exposes comment-based help with the GitHub wiki URL as the first .LINK' {
        $help = Get-Help -Name $script:ScriptPath
        $help.Synopsis | Should -Not -BeNullOrEmpty
        $help.relatedLinks.navigationLink[0].uri | Should -Be 'https://github.com/directorcia/Office365/wiki/Entra-ID-application-for-reset-operations'
    }

    It 'declares SupportsShouldProcess and preserves backward-compatible parameters' {
        $cmd = Get-Command -Name $script:ScriptPath
        $cmd.Parameters.ContainsKey('WhatIf') | Should -BeTrue
        $cmd.Parameters.ContainsKey('AppName') | Should -BeTrue
        $cmd.Parameters.ContainsKey('Force') | Should -BeTrue
        $cmd.Parameters.ContainsKey('SkipConsentUrl') | Should -BeTrue
        $cmd.Parameters.ContainsKey('TenantId') | Should -BeTrue
        $cmd.Parameters.ContainsKey('ApplicationId') | Should -BeTrue
        $cmd.Parameters.ContainsKey('SecretLifetimeDays') | Should -BeTrue
        $cmd.Parameters.ContainsKey('SkipSecret') | Should -BeTrue
        $cmd.Parameters.ContainsKey('PassThru') | Should -BeTrue
    }
}

Describe 'OData filter encoding and URL helpers' {
    It 'URL-encodes special characters and escapes single quotes in Format-ODataFilterPath' {
        $path = Format-ODataFilterPath -ResourcePath '/applications' -PropertyName 'displayName' -PropertyValue "O'Brien & Co + Reset #1" -Top 5
        $path | Should -BeLike '/applications?$filter=*&$top=5'
        $path | Should -Not -Match "O'Brien"
        $path | Should -Not -Match ' & '
        $encodedPart = ($path -split '\$filter=')[1] -replace '&\$top=5$', ''
        $decoded = [uri]::UnescapeDataString($encodedPart)
        $decoded | Should -Be "displayName eq 'O''Brien & Co + Reset #1'"
    }

    It 'builds a modern Entra admin-consent URL without hardcoded state=12345' {
        $url = Format-AdminConsentUrl `
            -TenantIdValue '3e4b724c-4b60-45e6-a45f-3ee6d15c485b' `
            -ClientIdValue '5148721e-3f55-4863-89ce-0ff89847dbdc' `
            -RedirectUriValue 'https://portal.office.com/'
        $url | Should -Be 'https://login.microsoftonline.com/3e4b724c-4b60-45e6-a45f-3ee6d15c485b/adminconsent?client_id=5148721e-3f55-4863-89ce-0ff89847dbdc&redirect_uri=https%3A%2F%2Fportal.office.com%2F'
        $url | Should -Not -Match 'state=12345'
    }
}

Describe 'Non-destructive merge helpers' {
    It 'merges redirect URIs without removing existing URIs or creating duplicates' {
        $merged = Merge-RedirectUriList -ExistingUris @('https://app.contoso.com/callback', 'https://portal.office.com/') -RequiredUri 'https://portal.office.com/'
        $merged.Count | Should -Be 2
        $merged | Should -Contain 'https://app.contoso.com/callback'
        $merged | Should -Contain 'https://portal.office.com/'

        $merged2 = Merge-RedirectUriList -ExistingUris @('https://app.contoso.com/callback') -RequiredUri 'https://portal.office.com/'
        $merged2.Count | Should -Be 2
        $merged2[0] | Should -Be 'https://app.contoso.com/callback'
        $merged2[1] | Should -Be 'https://portal.office.com/'
    }

    It 'preserves non-Graph resource permissions and existing Graph permissions when merging' {
        $existing = @(
            [pscustomobject]@{
                resourceAppId  = '00000002-0000-0ff1-ce00-000000000000'
                resourceAccess = @([pscustomobject]@{ id = 'dc50a0fb-09a3-484d-be87-e023b12c6440'; type = 'Role' })
            },
            [pscustomobject]@{
                resourceAppId  = '00000003-0000-0000-c000-000000000000'
                resourceAccess = @(
                    [pscustomobject]@{ id = 'e1fe6dd8-ba31-4d61-89e7-88639da4683d'; type = 'Scope' },
                    [pscustomobject]@{ id = '741f803b-c850-494e-b5df-cde7c675a1ca'; type = 'Role' }
                )
            }
        )

        $merged = Merge-RequiredResourceAccess `
            -ExistingResources $existing `
            -ResourceAppId '00000003-0000-0000-c000-000000000000' `
            -RequiredPermissions $script:RequiredGraphPermissions

        $merged.Count | Should -Be 2
        $exo = $merged | Where-Object { $_.resourceAppId -eq '00000002-0000-0ff1-ce00-000000000000' }
        $exo.resourceAccess.Count | Should -Be 1

        $graph = $merged | Where-Object { $_.resourceAppId -eq '00000003-0000-0000-c000-000000000000' }
        $graph.resourceAccess.Count | Should -Be 4
        ($graph.resourceAccess | ForEach-Object { $_.id }) | Should -Contain 'e1fe6dd8-ba31-4d61-89e7-88639da4683d'
        ($graph.resourceAccess | ForEach-Object { $_.id }) | Should -Contain '3011c876-62b7-4ada-afa2-506cbbecc68c'
        ($graph.resourceAccess | ForEach-Object { $_.id }) | Should -Contain '19dbc75e-c2e2-444c-a770-ec69d8559fc7'
        ($graph.resourceAccess | ForEach-Object { $_.id }) | Should -Contain '741f803b-c850-494e-b5df-cde7c675a1ca'
    }
}

Describe 'Confirm-Action, Invoke-GraphRequest, and clipboard safety' {
    It 'returns true immediately when -ForceAction is specified' {
        Mock Read-Host { throw 'Should not prompt when -ForceAction is set' }
        Confirm-Action -Description 'Test action' -ForceAction | Should -BeTrue
    }

    It 'returns true for y/yes and false for n or empty response' {
        Mock Read-Host { 'yes' }
        Confirm-Action -Description 'Test action' | Should -BeTrue

        Mock Read-Host { '' }
        Confirm-Action -Description 'Test action' | Should -BeFalse

        Mock Read-Host { 'n' }
        Confirm-Action -Description 'Test action' | Should -BeFalse
    }

    It 'formats Graph request errors cleanly with method, path, and message' {
        Mock Invoke-RestMethod { throw 'Forbidden (403)' }
        { Invoke-GraphRequest -Method 'POST' -Path '/applications' -AccessToken 'fake-token' } |
            Should -Throw '*Graph request failed for POST /applications: Forbidden (403)*'
    }

    It 'throws when access token is missing' {
        { Invoke-GraphRequest -Method 'GET' -Path '/applications' -AccessToken '' } |
            Should -Throw '*access token is missing*'
    }

    It 'handles Set-Clipboard failure gracefully without throwing' {
        Mock Get-Command { [pscustomobject]@{ Name = 'Set-Clipboard' } } -ParameterFilter { $Name -eq 'Set-Clipboard' }
        Mock Set-Clipboard { throw 'No display available' }
        $copied = Copy-ConsentUrlToClipboard -ConsentUrl 'https://login.microsoftonline.com/test/adminconsent' -WarningAction SilentlyContinue
        $copied | Should -BeFalse
    }
}

Describe 'Invoke-EidResetAppSet mocked end-to-end workflows' {
    BeforeEach {
        Mock Get-GraphAccessToken { 'mock-graph-token' }
        Mock Get-AzureCliTenantId { '11111111-1111-1111-1111-111111111111' }
        Mock Write-ProgressMessage { }
        Mock Copy-ConsentUrlToClipboard { $true }
    }

    It 'fails fast on tenant mismatch before making any Graph request' {
        Mock Invoke-GraphRequest { throw 'Should not call Graph on tenant mismatch' }
        {
            Invoke-EidResetAppSet -AppName 'Reset' -ExpectedTenantId '22222222-2222-2222-2222-222222222222' -ForceAction -SkipConsentUrl
        } | Should -Throw '*tenant mismatch*'
        Should -Invoke Invoke-GraphRequest -Times 0
    }

    It 'refuses to guess when multiple apps share the same displayName' {
        Mock Invoke-GraphRequest {
            [pscustomobject]@{
                value = @(
                    [pscustomobject]@{ id = 'obj-1'; appId = 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'; displayName = 'Reset' },
                    [pscustomobject]@{ id = 'obj-2'; appId = 'bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb'; displayName = 'Reset' }
                )
            }
        }
        {
            Invoke-EidResetAppSet -AppName 'Reset' -ForceAction -SkipConsentUrl
        } | Should -Throw '*Multiple Entra ID applications share displayName*'
    }

    It 'performs zero write calls under -WhatIf' {
        Mock Invoke-GraphRequest {
            [pscustomobject]@{ value = @() }
        } -ParameterFilter { $Method -eq 'GET' }
        Mock Invoke-GraphRequest {
            throw 'Write should not execute under -WhatIf'
        } -ParameterFilter { $Method -ne 'GET' }

        Invoke-EidResetAppSet -AppName 'Reset' -WhatIf
        Should -Invoke Invoke-GraphRequest -Times 1 -ParameterFilter { $Method -eq 'GET' }
        Should -Invoke Invoke-GraphRequest -Times 0 -ParameterFilter { $Method -ne 'GET' }
    }

    It 'cancels cleanly with zero writes when confirmation is declined' {
        Mock Invoke-GraphRequest { [pscustomobject]@{ value = @() } } -ParameterFilter { $Method -eq 'GET' }
        Mock Confirm-Action { $false }

        Invoke-EidResetAppSet -AppName 'Reset' -SkipConsentUrl
        Should -Invoke Invoke-GraphRequest -Times 0 -ParameterFilter { $Method -ne 'GET' }
    }

    It 'creates a new application, adds secret with expiry, creates SP, returns PassThru object, and clears token' {
        $script:CapturedAddPasswordBody = $null
        Mock Invoke-GraphRequest { [pscustomobject]@{ value = @() } } -ParameterFilter { $Method -eq 'GET' -and $Path -like '/applications*' }
        Mock Invoke-GraphRequest {
            [pscustomobject]@{ id = 'obj-new'; appId = 'cccccccc-cccc-cccc-cccc-cccccccccccc'; displayName = 'Reset' }
        } -ParameterFilter { $Method -eq 'POST' -and $Path -eq '/applications' }
        Mock Invoke-GraphRequest {
            param($Body)
            $script:CapturedAddPasswordBody = $Body
            [pscustomobject]@{ secretText = 'mock-secret-value'; endDateTime = '2027-06-18T00:00:00Z' }
        } -ParameterFilter { $Method -eq 'POST' -and $Path -eq '/applications/obj-new/addPassword' }
        Mock Invoke-GraphRequest { [pscustomobject]@{ value = @() } } -ParameterFilter { $Method -eq 'GET' -and $Path -like '/servicePrincipals*' }
        Mock Invoke-GraphRequest { [pscustomobject]@{ id = 'sp-new' } } -ParameterFilter { $Method -eq 'POST' -and $Path -eq '/servicePrincipals' }

        $result = Invoke-EidResetAppSet `
            -AppName 'Reset' `
            -ExpectedTenantId '11111111-1111-1111-1111-111111111111' `
            -SecretLifetimeDays 180 `
            -ForceAction `
            -PassThru

        $result.Status | Should -Be 'Created'
        $result.ObjectId | Should -Be 'obj-new'
        $result.ApplicationId | Should -Be 'cccccccc-cccc-cccc-cccc-cccccccccccc'
        $result.SecretText | Should -Be 'mock-secret-value'
        $result.ServicePrincipalId | Should -Be 'sp-new'
        $result.ClipboardCopied | Should -BeTrue
        $script:CapturedAddPasswordBody.passwordCredential.endDateTime | Should -Not -BeNullOrEmpty
        $script:GraphToken | Should -BeNullOrEmpty
    }

    It 'updates an existing application non-destructively, honours -SkipSecret, and reuses existing SP' {
        $script:CapturedPatchBody = $null
        Mock Invoke-GraphRequest {
            [pscustomobject]@{
                value = @(
                    [pscustomobject]@{
                        id                     = 'obj-exist'
                        appId                  = 'dddddddd-dddd-dddd-dddd-dddddddddddd'
                        displayName            = 'Reset'
                        web                    = [pscustomobject]@{ redirectUris = @('https://existing.contoso.com/') }
                        requiredResourceAccess = @(
                            [pscustomobject]@{
                                resourceAppId  = '00000002-0000-0ff1-ce00-000000000000'
                                resourceAccess = @([pscustomobject]@{ id = 'dc50a0fb-09a3-484d-be87-e023b12c6440'; type = 'Role' })
                            }
                        )
                    }
                )
            }
        } -ParameterFilter { $Method -eq 'GET' -and $Path -like '/applications?*' }

        Mock Invoke-GraphRequest {
            param($Body)
            $script:CapturedPatchBody = $Body
            $null
        } -ParameterFilter { $Method -eq 'PATCH' -and $Path -eq '/applications/obj-exist' }

        Mock Invoke-GraphRequest {
            [pscustomobject]@{ id = 'obj-exist'; appId = 'dddddddd-dddd-dddd-dddd-dddddddddddd'; displayName = 'Reset' }
        } -ParameterFilter { $Method -eq 'GET' -and $Path -eq '/applications/obj-exist' }

        Mock Invoke-GraphRequest {
            [pscustomobject]@{ value = @([pscustomobject]@{ id = 'sp-exist' }) }
        } -ParameterFilter { $Method -eq 'GET' -and $Path -like '/servicePrincipals*' }

        $result = Invoke-EidResetAppSet `
            -AppName 'Reset' `
            -ApplicationId 'dddddddd-dddd-dddd-dddd-dddddddddddd' `
            -SkipSecret `
            -SkipConsentUrl `
            -ForceAction `
            -PassThru

        $result.Status | Should -Be 'Updated'
        $result.SecretText | Should -BeNullOrEmpty
        $result.ServicePrincipalId | Should -Be 'sp-exist'
        $result.ClipboardCopied | Should -BeFalse
        $script:CapturedPatchBody.web.redirectUris | Should -Contain 'https://existing.contoso.com/'
        $script:CapturedPatchBody.web.redirectUris | Should -Contain 'https://portal.office.com/'
        $script:CapturedPatchBody.requiredResourceAccess.Count | Should -Be 2
        Should -Invoke Invoke-GraphRequest -Times 0 -ParameterFilter { $Path -like '*/addPassword' }
        Should -Invoke Invoke-GraphRequest -Times 0 -ParameterFilter { $Method -eq 'POST' -and $Path -eq '/servicePrincipals' }
    }
}
