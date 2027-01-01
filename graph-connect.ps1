<#
.SYNOPSIS
    Connect to Microsoft Graph and list Microsoft 365 Defender alerts.

.DESCRIPTION
    Connects to Microsoft Graph with Microsoft.Graph.Authentication (Connect-MgGraph)
    and reads alerts from GET /v1.0/security/alerts_v2. The script is read-only: it
    issues GET requests only and follows @odata.nextLink so every page is returned.

    Version 2.0.0 replaces the previous hard-coded application credentials and the
    raw OAuth token request. Secrets, client IDs and tenant IDs are never stored in
    this script. Supply them at runtime.

    Authentication, in preferred order:
      1. Certificate (app-only): -TenantId and -ClientId with -CertificateThumbprint
         (Windows certificate store) or -CertificatePath (PFX file). This is the
         default and preferred unattended method.
      2. Client secret (app-only): -TenantId and -ClientId with -ClientSecret
         (SecureString) or -ClientSecretEnvironmentVariable (name of an environment
         variable). A client secret must never be written into this file.
      3. Interactive delegated sign-in: Connect-MgGraph -Scopes when no application
         credentials are supplied, so existing interactive users can still connect.

    Required permission: SecurityAlert.Read.All (application or delegated).
    Delegated sign-in also needs a supported Microsoft Entra role such as
    Security Reader, Global Reader, Security Operator or Security Administrator.

    Requires the Microsoft.Graph.Authentication module:
      Install-Module Microsoft.Graph.Authentication -Scope CurrentUser

    Runs on Windows PowerShell 5.1 and on PowerShell 7 (Windows, Linux, macOS),
    including headless pwsh sessions. On Linux, prefer -CertificatePath over
    -CertificateThumbprint because the Windows certificate store is not used.

    Documentation: https://github.com/directorcia/Office365/wiki/Graph-Connect

.PARAMETER TenantId
    Microsoft Entra tenant ID or verified domain. Required for certificate and
    client-secret sign-in. Optional for interactive sign-in.

.PARAMETER ClientId
    Application (client) ID of the Entra app registration. Alias: AppId.
    Required for certificate and client-secret sign-in.

.PARAMETER CertificateThumbprint
    Thumbprint of a certificate in the current user or local machine store.
    Use with -TenantId and -ClientId. Preferred on Windows.

.PARAMETER CertificatePath
    Path to a PFX file that contains the private key. Alias: CertificateFilePath.
    Use with -TenantId and -ClientId. Preferred on Linux and for unattended runs.

.PARAMETER CertificatePassword
    Password of the PFX in -CertificatePath, as a SecureString. Omit when the PFX
    has no password.

.PARAMETER CertificatePasswordEnvironmentVariable
    Name of an environment variable that holds the PFX password. Used when
    -CertificatePassword is omitted. The value is never printed or saved.

.PARAMETER ClientSecret
    Client secret as a SecureString. Requires -TenantId and -ClientId.
    Prefer certificate authentication. Never pass a plain-text secret.

.PARAMETER ClientSecretEnvironmentVariable
    Name of an environment variable that holds the client secret. Requires
    -TenantId and -ClientId. The value is never printed or saved.

.PARAMETER Scopes
    Delegated Microsoft Graph scopes for interactive sign-in. Defaults to
    SecurityAlert.Read.All. Ignored for app-only certificate or secret sign-in.

.PARAMETER UseDeviceCode
    Use device-code sign-in for interactive authentication. Useful on headless
    Linux consoles. Alias: UseDeviceAuthentication.

.PARAMETER SkipConnect
    Reuse the current Microsoft Graph session and do not call Connect-MgGraph.
    Fails when no session is present.

.PARAMETER noupdate
    Accepted for compatibility with c.ps1, which passes -noupdate to connection
    scripts. This script does not check the PowerShell Gallery for module updates.

.PARAMETER noprompt
    Run without interactive prompts. Alias: Headless. Requires an existing
    Microsoft Graph session or non-interactive authentication (certificate or
    client secret from a SecureString or environment variable).

.EXAMPLE
    .\graph-connect.ps1
    Interactive delegated sign-in, then lists alerts_v2 records.

.EXAMPLE
    .\graph-connect.ps1 -TenantId contoso.onmicrosoft.com -ClientId '<client-id>' -CertificateThumbprint '<thumbprint>'
    App-only certificate sign-in using a certificate in the Windows store.

.EXAMPLE
    $env:GRAPH_PFX_PASSWORD = '<from vault>'
    pwsh -NoProfile -File ./graph-connect.ps1 -TenantId contoso.onmicrosoft.com -ClientId '<client-id>' -CertificatePath ./graph-auth.pfx -CertificatePasswordEnvironmentVariable GRAPH_PFX_PASSWORD -noprompt
    Unattended certificate sign-in on Linux using a PFX password from the environment.

.EXAMPLE
    $env:GRAPH_APP_SECRET = '<from vault>'
    .\graph-connect.ps1 -TenantId contoso.onmicrosoft.com -ClientId '<client-id>' -ClientSecretEnvironmentVariable GRAPH_APP_SECRET
    App-only sign-in with a client secret read from an environment variable.
    Prefer a certificate when you can.

.EXAMPLE
    .\graph-connect.ps1 -TenantId contoso.onmicrosoft.com -UseDeviceCode
    Interactive device-code sign-in for a headless or remote session.

.INPUTS
    None. This script does not accept pipeline input.

.OUTPUTS
    PSCustomObject. One object per alerts_v2 record with Id, Title, Severity,
    Status, ServiceSource, CreatedDateTime, LastUpdateDateTime, Classification,
    Determination, AssignedTo, IncidentId, AlertWebUrl and Description.

.NOTES
    Version: 2.0.1
    Change log:
      2.0.1 - Add wiki documentation link in comment-based help.
      2.0.0 - Remove hard-coded tenant, client ID and secret. Authenticate with
              Connect-MgGraph (certificate preferred; secret only from a
              SecureString or environment variable; interactive fallback).
              Replace deprecated /security/alerts with /security/alerts_v2.
              Add paging, comment-based help, and cross-platform support.
    CIAOPS - Script provided as is. Use at own risk. No guarantees or warranty provided.
    Never store client secrets, certificate passwords or tokens in this script.
    Documentation: https://github.com/directorcia/Office365/wiki/Graph-Connect

.LINK
    https://github.com/directorcia/Office365/blob/master/graph-connect.ps1

.LINK
    https://github.com/directorcia/Office365/wiki/Graph-Connect

.LINK
    https://learn.microsoft.com/graph/api/security-list-alerts_v2

.LINK
    https://learn.microsoft.com/powershell/module/microsoft.graph.authentication/connect-mggraph
#>
#requires -Version 5.1
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', '', Justification = 'CertificatePasswordEnvironmentVariable and ClientSecretEnvironmentVariable are environment variable names, not secrets.')]
[CmdletBinding(DefaultParameterSetName = 'Interactive')]
[OutputType([pscustomobject])]
param(
    [Parameter(ParameterSetName = 'Interactive')]
    [Parameter(ParameterSetName = 'CertificateThumbprint')]
    [Parameter(ParameterSetName = 'CertificatePath')]
    [Parameter(ParameterSetName = 'ClientSecret')]
    [Parameter(ParameterSetName = 'ClientSecretEnvironmentVariable')]
    [string]$TenantId,

    [Parameter(ParameterSetName = 'Interactive')]
    [Parameter(ParameterSetName = 'CertificateThumbprint')]
    [Parameter(ParameterSetName = 'CertificatePath')]
    [Parameter(ParameterSetName = 'ClientSecret')]
    [Parameter(ParameterSetName = 'ClientSecretEnvironmentVariable')]
    [Alias('AppId')]
    [string]$ClientId,

    [Parameter(ParameterSetName = 'CertificateThumbprint', Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$CertificateThumbprint,

    [Parameter(ParameterSetName = 'CertificatePath', Mandatory = $true)]
    [Alias('CertificateFilePath')]
    [ValidateNotNullOrEmpty()]
    [string]$CertificatePath,

    [Parameter(ParameterSetName = 'CertificatePath')]
    [securestring]$CertificatePassword,

    [Parameter(ParameterSetName = 'CertificatePath')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', 'CertificatePasswordEnvironmentVariable', Justification = 'This is the name of an environment variable, not a password.')]
    [string]$CertificatePasswordEnvironmentVariable,

    [Parameter(ParameterSetName = 'ClientSecret', Mandatory = $true)]
    [securestring]$ClientSecret,

    [Parameter(ParameterSetName = 'ClientSecretEnvironmentVariable', Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$ClientSecretEnvironmentVariable,

    [Parameter(ParameterSetName = 'Interactive')]
    [string[]]$Scopes = @('SecurityAlert.Read.All'),

    [Parameter(ParameterSetName = 'Interactive')]
    [Alias('UseDeviceAuthentication')]
    [switch]$UseDeviceCode,

    [switch]$SkipConnect,

    [switch]$noupdate,

    [Alias('Headless')]
    [switch]$noprompt
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:ScriptVersion = '2.0.1'
$script:AlertsUri = 'https://graph.microsoft.com/v1.0/security/alerts_v2'
$script:RequiredScope = 'SecurityAlert.Read.All'
$script:LoadedCertificate = $null
$script:ParameterSetName = $PSCmdlet.ParameterSetName
$script:BoundParameters = $PSBoundParameters
# Helper functions read these script parameters; reference them here so the
# values are clearly consumed at script scope as well.
$null = @(
    $TenantId,
    $ClientId,
    $CertificateThumbprint,
    $CertificatePath,
    $CertificatePassword,
    $CertificatePasswordEnvironmentVariable,
    $ClientSecret,
    $ClientSecretEnvironmentVariable,
    $Scopes,
    $UseDeviceCode,
    $SkipConnect,
    $noupdate,
    $noprompt
)

function Write-GraphConnectMessage {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'CIAOPS scripts write coloured status text to the host.')]
    param(
        [Parameter(Mandatory)][string]$Message,
        [string]$Color = 'Cyan'
    )
    Write-Host -ForegroundColor $Color $Message
}

function Test-GraphConnectIsWindows {
    if ($PSVersionTable.PSVersion.Major -lt 6) {
        return $true
    }
    return [bool]$IsWindows
}

function ConvertFrom-GraphConnectSecureString {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', '', Justification = 'The plaintext value is used only to build an in-memory credential and is cleared immediately.')]
    param([Parameter(Mandatory)][securestring]$SecureValue)

    if ($PSVersionTable.PSVersion.Major -ge 7) {
        return ConvertFrom-SecureString -SecureString $SecureValue -AsPlainText
    }

    $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($SecureValue)
    try {
        return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
    }
    finally {
        [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
    }
}

function ConvertTo-GraphConnectSecureString {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', '', Justification = 'Environment-variable secrets are converted immediately to a SecureString.')]
    param([Parameter(Mandatory)][string]$PlainValue)

    $secure = New-Object System.Security.SecureString
    foreach ($char in $PlainValue.ToCharArray()) {
        $secure.AppendChar($char)
    }
    $secure.MakeReadOnly()
    return $secure
}

function Get-GraphConnectEnvironmentSecret {
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$Purpose
    )

    $value = [Environment]::GetEnvironmentVariable($Name, 'Process')
    if ([string]::IsNullOrEmpty($value)) {
        $value = [Environment]::GetEnvironmentVariable($Name)
    }
    if ([string]::IsNullOrEmpty($value)) {
        throw "$Purpose environment variable '$Name' is missing or empty."
    }
    return $value
}

function Import-GraphConnectCertificate {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', '', Justification = 'The PFX password is accepted as a SecureString or from a named environment variable, never as a script literal.')]
    param(
        [Parameter(Mandatory)][string]$Path,
        [securestring]$Password,
        [string]$PasswordEnvironmentVariable
    )

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw "Certificate file '$Path' was not found."
    }

    $resolvedPath = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).ProviderPath
    $plainPassword = $null
    try {
        if ($null -eq $Password -and -not [string]::IsNullOrWhiteSpace($PasswordEnvironmentVariable)) {
            $plainPassword = Get-GraphConnectEnvironmentSecret -Name $PasswordEnvironmentVariable -Purpose 'PFX password'
            $Password = ConvertTo-GraphConnectSecureString -PlainValue $plainPassword
        }

        $flags = [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable
        if (-not (Test-GraphConnectIsWindows)) {
            $flags = [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::EphemeralKeySet
        }

        if ($null -ne $Password) {
            $certificate = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($resolvedPath, $Password, $flags)
        }
        else {
            $certificate = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($resolvedPath, [string]$null, $flags)
        }

        if (-not $certificate.HasPrivateKey) {
            $certificate.Dispose()
            throw "Certificate '$resolvedPath' has no private key. Supply a PFX, not a public CER."
        }
        return $certificate
    }
    finally {
        $plainPassword = $null
    }
}

function Get-GraphConnectProperty {
    param(
        [AllowNull()][object]$InputObject,
        [Parameter(Mandatory)][string]$Name
    )

    if ($null -eq $InputObject) {
        return $null
    }
    if ($InputObject -is [System.Collections.IDictionary]) {
        if ($InputObject.Contains($Name)) {
            return $InputObject[$Name]
        }
        foreach ($key in $InputObject.Keys) {
            if ([string]::Equals([string]$key, $Name, [System.StringComparison]::OrdinalIgnoreCase)) {
                return $InputObject[$key]
            }
        }
        return $null
    }
    $property = $InputObject.PSObject.Properties[$Name]
    if ($null -ne $property) {
        return $property.Value
    }
    return $null
}

function Import-GraphConnectModule {
    $requiredCommands = @('Connect-MgGraph', 'Invoke-MgGraphRequest', 'Get-MgContext')
    $available = Get-Module -ListAvailable -Name 'Microsoft.Graph.Authentication' |
        Sort-Object Version -Descending |
        Select-Object -First 1

    if ($null -eq $available) {
        $commandsReady = $true
        foreach ($commandName in $requiredCommands) {
            if (-not (Get-Command -Name $commandName -ErrorAction SilentlyContinue)) {
                $commandsReady = $false
                break
            }
        }
        if (-not $commandsReady) {
            throw "Microsoft.Graph.Authentication is not installed. Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser"
        }
        return
    }

    Import-Module -Name 'Microsoft.Graph.Authentication' -ErrorAction Stop
    foreach ($commandName in $requiredCommands) {
        if (-not (Get-Command -Name $commandName -ErrorAction SilentlyContinue)) {
            throw "Microsoft.Graph.Authentication loaded but $commandName is unavailable. Reinstall the module with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser -Force"
        }
    }
}

function Test-GraphConnectParameterSet {
    $hasThumbprint = $script:BoundParameters.ContainsKey('CertificateThumbprint')
    $hasPath = $script:BoundParameters.ContainsKey('CertificatePath')
    $hasSecret = $script:BoundParameters.ContainsKey('ClientSecret')
    $hasSecretEnv = $script:BoundParameters.ContainsKey('ClientSecretEnvironmentVariable')
    $appOnly = $hasThumbprint -or $hasPath -or $hasSecret -or $hasSecretEnv

    if ($hasThumbprint -and -not (Test-GraphConnectIsWindows)) {
        Write-Warning 'CertificateThumbprint uses a certificate store. On Linux and macOS, prefer -CertificatePath with a PFX file.'
    }

    if ($appOnly) {
        if ([string]::IsNullOrWhiteSpace($TenantId) -or [string]::IsNullOrWhiteSpace($ClientId)) {
            throw 'Certificate and client-secret sign-in require both -TenantId and -ClientId.'
        }
    }

    if ($noprompt -and -not $SkipConnect -and -not $appOnly -and -not $UseDeviceCode) {
        throw 'Headless mode requires -SkipConnect, device-code sign-in, or non-interactive authentication (-CertificateThumbprint, -CertificatePath, -ClientSecret or -ClientSecretEnvironmentVariable).'
    }
}

function Connect-GraphConnectSession {
    if ($SkipConnect) {
        $existing = Get-MgContext -ErrorAction SilentlyContinue
        if ($null -eq $existing -or [string]::IsNullOrWhiteSpace([string](Get-GraphConnectProperty -InputObject $existing -Name 'TenantId'))) {
            throw 'SkipConnect requires an existing Microsoft Graph session. Run Connect-MgGraph first.'
        }
        return $existing
    }

    $connectParams = @{
        NoWelcome   = $true
        ErrorAction = 'Stop'
    }

    switch ($script:ParameterSetName) {
        'CertificateThumbprint' {
            $connectParams.TenantId = $TenantId
            $connectParams.ClientId = $ClientId
            $connectParams.CertificateThumbprint = ($CertificateThumbprint -replace '\s', '')
        }
        'CertificatePath' {
            $connectParams.TenantId = $TenantId
            $connectParams.ClientId = $ClientId
            $script:LoadedCertificate = Import-GraphConnectCertificate -Path $CertificatePath -Password $CertificatePassword -PasswordEnvironmentVariable $CertificatePasswordEnvironmentVariable
            $connectParams.Certificate = $script:LoadedCertificate
        }
        'ClientSecret' {
            $connectParams.TenantId = $TenantId
            $connectParams.ClientSecretCredential = New-Object System.Management.Automation.PSCredential($ClientId, $ClientSecret)
        }
        'ClientSecretEnvironmentVariable' {
            $plainSecret = $null
            try {
                $plainSecret = Get-GraphConnectEnvironmentSecret -Name $ClientSecretEnvironmentVariable -Purpose 'Client secret'
                $secureSecret = ConvertTo-GraphConnectSecureString -PlainValue $plainSecret
                $connectParams.TenantId = $TenantId
                $connectParams.ClientSecretCredential = New-Object System.Management.Automation.PSCredential($ClientId, $secureSecret)
            }
            finally {
                $plainSecret = $null
            }
        }
        default {
            $connectParams.Scopes = @($Scopes)
            if (-not [string]::IsNullOrWhiteSpace($TenantId)) {
                $connectParams.TenantId = $TenantId
            }
            if (-not [string]::IsNullOrWhiteSpace($ClientId)) {
                $connectParams.ClientId = $ClientId
            }
            if ($UseDeviceCode) {
                $connectParams.UseDeviceCode = $true
            }
        }
    }

    Connect-MgGraph @connectParams | Out-Null
    $context = Get-MgContext -ErrorAction Stop
    if ($null -eq $context -or [string]::IsNullOrWhiteSpace([string](Get-GraphConnectProperty -InputObject $context -Name 'TenantId'))) {
        throw 'Microsoft Graph authentication completed without an active tenant context.'
    }
    return $context
}

function Get-GraphConnectAlertPage {
    param([Parameter(Mandatory)][string]$Uri)

    if ($Uri -notmatch '^https://') {
        throw "Refusing to request a non-HTTPS Graph URI."
    }
    return Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject -ErrorAction Stop
}

function Get-GraphConnectAlertList {
    $uri = $script:AlertsUri
    $records = New-Object System.Collections.Generic.List[object]

    while (-not [string]::IsNullOrWhiteSpace($uri)) {
        $page = Get-GraphConnectAlertPage -Uri $uri
        $values = @(Get-GraphConnectProperty -InputObject $page -Name 'value')
        foreach ($alert in $values) {
            if ($null -eq $alert) {
                continue
            }
            $records.Add([pscustomobject]@{
                    Id                 = Get-GraphConnectProperty -InputObject $alert -Name 'id'
                    Title              = Get-GraphConnectProperty -InputObject $alert -Name 'title'
                    Severity           = Get-GraphConnectProperty -InputObject $alert -Name 'severity'
                    Status             = Get-GraphConnectProperty -InputObject $alert -Name 'status'
                    ServiceSource      = Get-GraphConnectProperty -InputObject $alert -Name 'serviceSource'
                    CreatedDateTime    = Get-GraphConnectProperty -InputObject $alert -Name 'createdDateTime'
                    LastUpdateDateTime = Get-GraphConnectProperty -InputObject $alert -Name 'lastUpdateDateTime'
                    Classification     = Get-GraphConnectProperty -InputObject $alert -Name 'classification'
                    Determination      = Get-GraphConnectProperty -InputObject $alert -Name 'determination'
                    AssignedTo         = Get-GraphConnectProperty -InputObject $alert -Name 'assignedTo'
                    IncidentId         = Get-GraphConnectProperty -InputObject $alert -Name 'incidentId'
                    AlertWebUrl        = Get-GraphConnectProperty -InputObject $alert -Name 'alertWebUrl'
                    Description        = Get-GraphConnectProperty -InputObject $alert -Name 'description'
                })
        }
        $uri = [string](Get-GraphConnectProperty -InputObject $page -Name '@odata.nextLink')
    }

    return $records
}

try {
    Write-GraphConnectMessage -Message "Microsoft Graph connect script started (v$($script:ScriptVersion))"
    Test-GraphConnectParameterSet
    Import-GraphConnectModule
    if ($noupdate) {
        Write-Verbose 'Skipping module update checks because -noupdate was specified.'
    }

    $context = Connect-GraphConnectSession
    $authType = [string](Get-GraphConnectProperty -InputObject $context -Name 'AuthType')
    $account = [string](Get-GraphConnectProperty -InputObject $context -Name 'Account')
    $tenant = [string](Get-GraphConnectProperty -InputObject $context -Name 'TenantId')
    $connectedMessage = "Connected to tenant '$tenant'"
    if (-not [string]::IsNullOrWhiteSpace($authType)) {
        $connectedMessage += " ($authType)"
    }
    if (-not [string]::IsNullOrWhiteSpace($account)) {
        $connectedMessage += " $account"
    }
    Write-GraphConnectMessage -Color Green -Message $connectedMessage

    $alerts = @(Get-GraphConnectAlertList)
    Write-GraphConnectMessage -Color Green -Message ("Retrieved {0} alert(s) from /security/alerts_v2." -f $alerts.Count)
    $alerts
    Write-GraphConnectMessage -Message 'Microsoft Graph connect script finished'
}
catch {
    Write-GraphConnectMessage -Color Red -Message $_.Exception.Message
    throw
}
finally {
    if ($null -ne $script:LoadedCertificate) {
        $script:LoadedCertificate.Dispose()
        $script:LoadedCertificate = $null
    }
}
