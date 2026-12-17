<#
.SYNOPSIS
    Creates or updates a Microsoft Entra ID application for reset-style operations via the Microsoft Graph REST API.

.DESCRIPTION
    Provisions or updates a Microsoft Entra ID application registration using an Azure CLI access token
    for Microsoft Graph (no Microsoft Graph PowerShell module required). On an existing application,
    existing redirect URIs and requiredResourceAccess entries are preserved and merged rather than
    overwritten. Adds a client secret (unless -SkipSecret is specified), ensures a service principal
    exists, applies the required Microsoft Graph application permissions, and builds a Microsoft Entra
    admin-consent URL.

    Required Microsoft Graph application permissions:
      - User.EnableDisableAccount.All (3011c876-62b7-4ada-afa2-506cbbecc68c)
      - Directory.ReadWrite.All       (19dbc75e-c2e2-444c-a770-ec69d8559fc7)
      - User.ReadWrite.All            (741f803b-c850-494e-b5df-cde7c675a1ca)

    Script provided as is. Use at own risk. No guarantees or warranty provided.

.PARAMETER AppName
    Display name of the Entra ID application to create or update. Defaults to 'Reset'.

.PARAMETER ApplicationId
    Optional Application (client) ID GUID to target a specific existing application. Useful when
    multiple applications share the same display name.

.PARAMETER TenantId
    Optional expected Entra ID tenant ID (GUID). If supplied, the script verifies that the active
    Azure CLI context matches this tenant before making any changes.

.PARAMETER RedirectUri
    Web redirect URI to ensure on the application and embed in the admin-consent URL.
    Defaults to 'https://portal.office.com/'.

.PARAMETER SecretLifetimeDays
    Optional client secret lifetime in days (1 to 730). When omitted, Microsoft Graph applies its
    default lifetime.

.PARAMETER SkipSecret
    Skips creating a new client secret (useful when only updating permissions or verifying an existing app).

.PARAMETER Force
    Skips the interactive confirmation prompt and proceeds immediately.

.PARAMETER SkipConsentUrl
    Skips copying the admin-consent URL to the clipboard.

.PARAMETER PassThru
    Returns a structured summary object to the pipeline in addition to status output.

.EXAMPLE
    ./eid-resetapp-set.ps1

    Prompts for confirmation and creates or updates the 'Reset' Entra ID application in the signed-in
    Azure CLI tenant.

.EXAMPLE
    ./eid-resetapp-set.ps1 -AppName 'CIAOPS-Reset' -TenantId '3e4b724c-4b60-45e6-a45f-3ee6d15c485b' -SecretLifetimeDays 180 -WhatIf

    Previews the changes that would be made against the specified tenant without modifying Entra ID.

.EXAMPLE
    ./eid-resetapp-set.ps1 -AppName 'CIAOPS-Reset' -Force -SkipConsentUrl -PassThru

    Runs unattended, skips clipboard copy (safe for Linux/headless hosts), and returns the summary object.

.LINK
    https://github.com/directorcia/Office365/wiki/Entra-ID-application-for-reset-operations

.LINK
    https://github.com/directorcia/Office365/blob/master/eid-resetapp-set.ps1
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$AppName = 'Reset',

    [Parameter()]
    [ValidatePattern('^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$')]
    [string]$ApplicationId,

    [Parameter()]
    [ValidatePattern('^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$')]
    [string]$TenantId,

    [Parameter()]
    [ValidatePattern('^https://.+')]
    [string]$RedirectUri = 'https://portal.office.com/',

    [Parameter()]
    [ValidateRange(1, 730)]
    [int]$SecretLifetimeDays,

    [Parameter()]
    [switch]$SkipSecret,

    [Parameter()]
    [switch]$Force,

    [Parameter()]
    [switch]$SkipConsentUrl,

    [Parameter()]
    [switch]$PassThru
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:GraphResourceAppId = '00000003-0000-0000-c000-000000000000'
$script:RequiredGraphPermissions = @(
    @{ id = '3011c876-62b7-4ada-afa2-506cbbecc68c'; type = 'Role' }, # User.EnableDisableAccount.All
    @{ id = '19dbc75e-c2e2-444c-a770-ec69d8559fc7'; type = 'Role' }, # Directory.ReadWrite.All
    @{ id = '741f803b-c850-494e-b5df-cde7c675a1ca'; type = 'Role' }  # User.ReadWrite.All
)

function Write-ProgressMessage {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Message
    )

    Write-Information -MessageData $Message -InformationAction Continue
}

function Confirm-Action {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory)]
        [string]$Description,

        [Parameter()]
        [switch]$ForceAction
    )

    if ($ForceAction) {
        return $true
    }

    Write-Information -MessageData "`n$Description" -InformationAction Continue
    $response = Read-Host 'Continue? [y/N]'
    if ([string]::IsNullOrWhiteSpace($response)) {
        return $false
    }

    return ($response.Trim() -match '^(y|yes)$')
}

function Invoke-AzCli {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string[]]$Arguments
    )

    if (-not (Get-Command -Name 'az' -ErrorAction SilentlyContinue)) {
        throw 'Azure CLI (az) is required. Install it (https://aka.ms/azure-cli) and sign in with az login.'
    }

    $output = & az @Arguments 2>$null
    if ($LASTEXITCODE -ne 0) {
        return $null
    }

    $text = (@($output) -join "`n").Trim()
    if ([string]::IsNullOrWhiteSpace($text)) {
        return $null
    }

    return $text
}

function Get-GraphAccessToken {
    [CmdletBinding()]
    param()

    $token = Invoke-AzCli -Arguments @('account', 'get-access-token', '--resource-type', 'ms-graph', '--query', 'accessToken', '-o', 'tsv')
    if ([string]::IsNullOrWhiteSpace($token)) {
        throw 'Unable to acquire a Microsoft Graph access token. Run az login and ensure your account has the required permissions.'
    }

    return $token
}

function Get-AzureCliTenantId {
    [CmdletBinding()]
    param()

    $resolvedTenantId = Invoke-AzCli -Arguments @('account', 'show', '--query', 'tenantId', '-o', 'tsv')
    if ([string]::IsNullOrWhiteSpace($resolvedTenantId)) {
        throw 'Unable to determine the current tenant from Azure CLI. Run az login first.'
    }

    return $resolvedTenantId
}

function Invoke-GraphRequest {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateSet('GET', 'POST', 'PATCH', 'PUT', 'DELETE')]
        [string]$Method,

        [Parameter(Mandatory)]
        [string]$Path,

        [Parameter()]
        [object]$Body,

        [Parameter()]
        [string]$AccessToken = $script:GraphToken
    )

    if ([string]::IsNullOrWhiteSpace($AccessToken)) {
        throw 'Microsoft Graph access token is missing.'
    }

    $headers = @{
        Authorization  = "Bearer $AccessToken"
        'Content-Type' = 'application/json'
    }

    $params = @{
        Method      = $Method
        Uri         = "https://graph.microsoft.com/v1.0$Path"
        Headers     = $headers
        ErrorAction = 'Stop'
    }

    if ($null -ne $Body) {
        $params.Body = ($Body | ConvertTo-Json -Depth 10 -Compress)
    }

    try {
        return Invoke-RestMethod @params
    }
    catch {
        $responseBody = $null
        if ($_.ErrorDetails -and $_.ErrorDetails.Message) {
            $responseBody = $_.ErrorDetails.Message
        }
        if ([string]::IsNullOrWhiteSpace($responseBody)) {
            $responseBody = $_.Exception.Message
        }
        throw "Graph request failed for $Method ${Path}: $responseBody"
    }
}

function Format-ODataFilterPath {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [string]$ResourcePath,

        [Parameter(Mandatory)]
        [string]$PropertyName,

        [Parameter(Mandatory)]
        [string]$PropertyValue,

        [Parameter()]
        [int]$Top = 5
    )

    $escapedValue = $PropertyValue -replace "'", "''"
    $filterExpr = "$PropertyName eq '$escapedValue'"
    $encodedFilter = [uri]::EscapeDataString($filterExpr)
    return "${ResourcePath}?`$filter=${encodedFilter}&`$top=${Top}"
}

function Merge-RedirectUriList {
    [CmdletBinding()]
    [OutputType([object[]])]
    param(
        [Parameter()]
        [AllowNull()]
        [AllowEmptyCollection()]
        [string[]]$ExistingUris,

        [Parameter(Mandatory)]
        [string]$RequiredUri
    )

    $merged = [System.Collections.Generic.List[string]]::new()
    foreach ($uri in @($ExistingUris)) {
        if (-not [string]::IsNullOrWhiteSpace($uri) -and -not ($merged -contains $uri)) {
            $merged.Add($uri)
        }
    }

    if (-not ($merged -contains $RequiredUri)) {
        $merged.Add($RequiredUri)
    }

    return ,$merged.ToArray()
}

function Merge-RequiredResourceAccess {
    [CmdletBinding()]
    [OutputType([object[]])]
    param(
        [Parameter()]
        [AllowNull()]
        [AllowEmptyCollection()]
        [object[]]$ExistingResources,

        [Parameter(Mandatory)]
        [string]$ResourceAppId,

        [Parameter(Mandatory)]
        [object[]]$RequiredPermissions
    )

    $result = [System.Collections.Generic.List[hashtable]]::new()
    $foundTarget = $false

    foreach ($entry in @($ExistingResources)) {
        if ($null -eq $entry) { continue }
        $entryAppId = [string]$entry.resourceAppId
        $entryAccess = [System.Collections.Generic.List[hashtable]]::new()

        foreach ($perm in @($entry.resourceAccess)) {
            if ($null -eq $perm) { continue }
            $entryAccess.Add(@{
                id   = [string]$perm.id
                type = [string]$perm.type
            })
        }

        if ($entryAppId -ieq $ResourceAppId) {
            $foundTarget = $true
            foreach ($req in @($RequiredPermissions)) {
                $exists = $false
                foreach ($cur in $entryAccess) {
                    if (($cur.id -ieq $req.id) -and ($cur.type -ieq $req.type)) {
                        $exists = $true
                        break
                    }
                }
                if (-not $exists) {
                    $entryAccess.Add(@{
                        id   = [string]$req.id
                        type = [string]$req.type
                    })
                }
            }
        }

        $result.Add(@{
            resourceAppId  = $entryAppId
            resourceAccess = $entryAccess.ToArray()
        })
    }

    if (-not $foundTarget) {
        $newAccess = [System.Collections.Generic.List[hashtable]]::new()
        foreach ($req in @($RequiredPermissions)) {
            $newAccess.Add(@{
                id   = [string]$req.id
                type = [string]$req.type
            })
        }
        $result.Add(@{
            resourceAppId  = $ResourceAppId
            resourceAccess = $newAccess.ToArray()
        })
    }

    return ,$result.ToArray()
}

function Format-AdminConsentUrl {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [string]$TenantIdValue,

        [Parameter(Mandatory)]
        [string]$ClientIdValue,

        [Parameter(Mandatory)]
        [string]$RedirectUriValue
    )

    $encodedRedirect = [uri]::EscapeDataString($RedirectUriValue)
    return "https://login.microsoftonline.com/${TenantIdValue}/adminconsent?client_id=${ClientIdValue}&redirect_uri=${encodedRedirect}"
}

function Copy-ConsentUrlToClipboard {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory)]
        [string]$ConsentUrl
    )

    if (-not (Get-Command -Name 'Set-Clipboard' -ErrorAction SilentlyContinue)) {
        Write-Warning 'Set-Clipboard is not available on this host. Copy the Consent URL from the output above.'
        return $false
    }

    try {
        Set-Clipboard -Value $ConsentUrl -ErrorAction Stop
        return $true
    }
    catch {
        Write-Warning "Unable to copy Consent URL to clipboard ($($_.Exception.Message)). Copy it from the output above."
        return $false
    }
}

function Invoke-EidResetAppSet {
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param(
        [Parameter()]
        [ValidateNotNullOrEmpty()]
        [string]$AppName = 'Reset',

        [Parameter()]
        [string]$ApplicationId,

        [Parameter()]
        [string]$ExpectedTenantId,

        [Parameter()]
        [string]$RedirectUri = 'https://portal.office.com/',

        [Parameter()]
        [int]$SecretLifetimeDays = 0,

        [Parameter()]
        [switch]$SkipSecret,

        [Parameter()]
        [switch]$ForceAction,

        [Parameter()]
        [switch]$SkipConsentUrl,

        [Parameter()]
        [switch]$PassThru
    )

    Write-ProgressMessage 'Connecting to Microsoft Graph via Azure CLI...'

    $script:GraphToken = $null
    try {
        $script:GraphToken = Get-GraphAccessToken
        $resolvedTenantId = Get-AzureCliTenantId

        if (-not [string]::IsNullOrWhiteSpace($ExpectedTenantId) -and ($resolvedTenantId -ine $ExpectedTenantId)) {
            throw "Azure CLI tenant mismatch: expected '$ExpectedTenantId' but current context is '$resolvedTenantId'. Run 'az login --tenant $ExpectedTenantId' and retry."
        }

        $existingApp = $null
        if (-not [string]::IsNullOrWhiteSpace($ApplicationId)) {
            $lookupPath = Format-ODataFilterPath -ResourcePath '/applications' -PropertyName 'appId' -PropertyValue $ApplicationId -Top 2
            $appsResponse = Invoke-GraphRequest -Method 'GET' -Path $lookupPath
            $matchedApps = @($appsResponse.value | Where-Object { $null -ne $_ })
            if ($matchedApps.Count -eq 0) {
                throw "No Entra ID application found with Application (client) ID '$ApplicationId' in tenant $resolvedTenantId."
            }
            $existingApp = $matchedApps[0]
        }
        else {
            $lookupPath = Format-ODataFilterPath -ResourcePath '/applications' -PropertyName 'displayName' -PropertyValue $AppName -Top 5
            $appsResponse = Invoke-GraphRequest -Method 'GET' -Path $lookupPath
            $matchedApps = @($appsResponse.value | Where-Object { $null -ne $_ })
            if ($matchedApps.Count -gt 1) {
                $appIds = ($matchedApps | ForEach-Object { $_.appId }) -join ', '
                throw "Multiple Entra ID applications share displayName '$AppName' (AppIds: $appIds). Re-run with -ApplicationId to target the intended application."
            }
            if ($matchedApps.Count -eq 1) {
                $existingApp = $matchedApps[0]
            }
        }

        $actionVerb = if ($existingApp) { "Update existing Entra ID application '$($existingApp.displayName)' ($($existingApp.appId))" } else { "Create new Entra ID application '$AppName'" }
        $actionDescription = "This will $($actionVerb.ToLowerInvariant()) in tenant $resolvedTenantId."

        if ($WhatIfPreference) {
            [void]$PSCmdlet.ShouldProcess("Tenant $resolvedTenantId", $actionVerb)
            return
        }

        if (-not (Confirm-Action -Description $actionDescription -ForceAction:$ForceAction)) {
            Write-ProgressMessage 'Operation cancelled.'
            return
        }

        if (-not $PSCmdlet.ShouldProcess("Tenant $resolvedTenantId", $actionVerb)) {
            Write-ProgressMessage 'Operation cancelled.'
            return
        }

        $createdNew = $false
        $app = $null

        if ($existingApp) {
            Write-ProgressMessage "Updating existing application '$($existingApp.displayName)'..."
            $existingUris = @()
            if ($existingApp.PSObject.Properties['web'] -and $existingApp.web -and $existingApp.web.PSObject.Properties['redirectUris']) {
                $existingUris = @($existingApp.web.redirectUris)
            }
            $mergedUris = Merge-RedirectUriList -ExistingUris $existingUris -RequiredUri $RedirectUri

            $existingRra = @()
            if ($existingApp.PSObject.Properties['requiredResourceAccess'] -and $existingApp.requiredResourceAccess) {
                $existingRra = @($existingApp.requiredResourceAccess)
            }
            $mergedRra = Merge-RequiredResourceAccess `
                -ExistingResources $existingRra `
                -ResourceAppId $script:GraphResourceAppId `
                -RequiredPermissions $script:RequiredGraphPermissions

            $null = Invoke-GraphRequest -Method 'PATCH' -Path "/applications/$($existingApp.id)" -Body @{
                displayName            = $AppName
                web                    = @{ redirectUris = $mergedUris }
                requiredResourceAccess = $mergedRra
            }
            $app = Invoke-GraphRequest -Method 'GET' -Path "/applications/$($existingApp.id)"
            $createdNew = $false
        }
        else {
            Write-ProgressMessage "Creating a new application named '$AppName'..."
            $initialRra = Merge-RequiredResourceAccess `
                -ExistingResources @() `
                -ResourceAppId $script:GraphResourceAppId `
                -RequiredPermissions $script:RequiredGraphPermissions

            $app = Invoke-GraphRequest -Method 'POST' -Path '/applications' -Body @{
                displayName            = $AppName
                web                    = @{ redirectUris = @($RedirectUri) }
                requiredResourceAccess = $initialRra
            }
            $createdNew = $true
        }

        $secretText = $null
        $secretEndDateTime = $null
        if (-not $SkipSecret) {
            Write-ProgressMessage 'Adding an application client secret...'
            $passwordCredential = @{
                displayName = "Created by $AppName script"
            }
            if ($SecretLifetimeDays -gt 0) {
                $passwordCredential.endDateTime = [DateTime]::UtcNow.AddDays($SecretLifetimeDays).ToString('o')
            }

            $passwordResponse = Invoke-GraphRequest -Method 'POST' -Path "/applications/$($app.id)/addPassword" -Body @{
                passwordCredential = $passwordCredential
            }
            if ($passwordResponse.PSObject.Properties['secretText']) {
                $secretText = $passwordResponse.secretText
            }
            if ($passwordResponse.PSObject.Properties['endDateTime']) {
                $secretEndDateTime = $passwordResponse.endDateTime
            }
        }
        else {
            Write-ProgressMessage 'Skipping client secret creation (-SkipSecret).'
        }

        Write-ProgressMessage 'Ensuring a service principal exists...'
        $spLookupPath = Format-ODataFilterPath -ResourcePath '/servicePrincipals' -PropertyName 'appId' -PropertyValue $app.appId -Top 1
        $servicePrincipalsResponse = Invoke-GraphRequest -Method 'GET' -Path $spLookupPath
        $servicePrincipal = @($servicePrincipalsResponse.value | Where-Object { $null -ne $_ }) | Select-Object -First 1

        if (-not $servicePrincipal) {
            $servicePrincipal = Invoke-GraphRequest -Method 'POST' -Path '/servicePrincipals' -Body @{
                appId = $app.appId
            }
        }

        $appClientId = $app.appId
        $objectId = $app.id
        $consentUrl = Format-AdminConsentUrl -TenantIdValue $resolvedTenantId -ClientIdValue $appClientId -RedirectUriValue $RedirectUri
        $status = if ($createdNew) { 'Created' } else { 'Updated' }

        $clipboardCopied = $false
        if (-not $SkipConsentUrl) {
            $clipboardCopied = Copy-ConsentUrlToClipboard -ConsentUrl $consentUrl
        }

        Write-ProgressMessage "`nApplication summary:"
        Write-ProgressMessage "  Status: $status"
        Write-ProgressMessage "  Tenant ID: $resolvedTenantId"
        Write-ProgressMessage "  Object ID: $objectId"
        Write-ProgressMessage "  Application (client) ID: $appClientId"
        if ($SkipSecret) {
            Write-ProgressMessage '  App Secret: (skipped)'
        }
        else {
            Write-ProgressMessage "  App Secret: $secretText"
            if ($secretEndDateTime) {
                Write-ProgressMessage "  Secret Expires (UTC): $secretEndDateTime"
            }
        }
        Write-ProgressMessage "  Service Principal ID: $($servicePrincipal.id)"
        Write-ProgressMessage "  Consent URL: $consentUrl"

        if ($clipboardCopied) {
            Write-ProgressMessage "`nConsent URL copied to the clipboard."
            Write-ProgressMessage 'Open it in a browser and grant admin consent for the application.'
        }

        if ($PassThru) {
            return [pscustomobject]@{
                Status             = $status
                TenantId           = $resolvedTenantId
                ObjectId           = $objectId
                ApplicationId      = $appClientId
                AppName            = $app.displayName
                SecretText         = $secretText
                SecretEndDateTime  = $secretEndDateTime
                ServicePrincipalId = $servicePrincipal.id
                ConsentUrl         = $consentUrl
                ClipboardCopied    = $clipboardCopied
            }
        }
    }
    finally {
        $script:GraphToken = $null
    }
}

if ($MyInvocation.InvocationName -ne '.') {
    $invokeParams = @{
        AppName            = $AppName
        RedirectUri        = $RedirectUri
        SecretLifetimeDays = if ($PSBoundParameters.ContainsKey('SecretLifetimeDays')) { $SecretLifetimeDays } else { 0 }
        SkipSecret         = $SkipSecret
        ForceAction        = $Force
        SkipConsentUrl     = $SkipConsentUrl
        PassThru           = $PassThru
    }
    if ($PSBoundParameters.ContainsKey('ApplicationId')) {
        $invokeParams.ApplicationId = $ApplicationId
    }
    if ($PSBoundParameters.ContainsKey('TenantId')) {
        $invokeParams.ExpectedTenantId = $TenantId
    }

    Invoke-EidResetAppSet @invokeParams
}
