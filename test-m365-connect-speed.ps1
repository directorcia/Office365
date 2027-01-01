<#
.SYNOPSIS
    Tests connection speed and latency to Microsoft 365 services.

.DESCRIPTION
    Tests network connectivity, DNS resolution times, TCP port 443 connectivity and HTTPS
    response times to Microsoft 365 service endpoints (Exchange Online, SharePoint Online,
    Teams, OneDrive, Microsoft Entra ID, Microsoft Graph, the Microsoft 365 portal, Power
    Platform, Microsoft Viva and Microsoft Purview). Optionally measures download bandwidth,
    checks authenticated Microsoft 365 sessions, and writes a console, CSV, JSON or HTML report.

    The script is read-only against Microsoft 365. It never uploads results unless
    -UploadResults is specified; there is no upload prompt. Upload is off by default.
    When -UploadResults is used, results are uploaded to the CIAOPS Azure Blob Storage
    container. -UploadSasUrl and -UploadSasUrlEnvironmentVariable are optional overrides.
    The built-in CIAOPS SAS expires 2027-03-01; when it expires, pull the latest script.

    Runs on Windows PowerShell 5.1 and PowerShell 7+ on Windows, Linux and macOS.

.PARAMETER TestDuration
    Duration in seconds for each bandwidth test (5-300, default: 10).

.PARAMETER IncludeBandwidthTest
    Include download bandwidth testing against Microsoft web endpoints.

.PARAMETER OutputFormat
    Output format: Console, CSV, JSON, or HTML (default: HTML).

.PARAMETER OutputPath
    Path for the output file. Relative paths are resolved against the current location.
    Defaults to M365-Connection-Test.<ext> in the current directory. Parent folders are created.

.PARAMETER DetailedLogging
    Write a transcript log to the system temp directory.

.PARAMETER IncludeAuthentication
    Include authenticated service tests using existing Microsoft 365 PowerShell sessions.
    When services are not connected, you are prompted to sign in unless -NoPrompt is used.

.PARAMETER SkipAuthenticationCheck
    With -IncludeAuthentication, skip checking for and prompting for authentication.

.PARAMETER UploadResults
    Upload the test results to CIAOPS secure Azure Blob Storage. Without this switch nothing
    is uploaded. By default the built-in CIAOPS container SAS is used. Override it with
    -UploadSasUrl or -UploadSasUrlEnvironmentVariable.

.PARAMETER UploadSasUrl
    Optional container SAS URL used only when -UploadResults is specified. When omitted,
    the built-in CIAOPS SAS is used unless -UploadSasUrlEnvironmentVariable is set. The URL
    must use HTTPS, target an Azure Blob Storage endpoint (including sovereign clouds),
    include a signature and a future expiry, and grant only create, write and/or add
    permissions. The query string is never written to the console.

.PARAMETER UploadSasUrlEnvironmentVariable
    Optional name of an environment variable that holds a container SAS URL. Used only with
    -UploadResults. Precedence is -UploadSasUrl, then this environment variable, then the
    built-in CIAOPS default.

.PARAMETER ShowUploadStats
    Display upload information. When used on its own, no tests are run.

.PARAMETER NoBrowser
    Do not open the HTML report in a browser (useful for automation, CI and servers).

.PARAMETER NoPrompt
    Run non-interactively. Never calls Read-Host; unauthenticated services are not signed in to.

.PARAMETER TimeoutSeconds
    Timeout in seconds for DNS, TCP, HTTPS and public IP lookups (default: 15).

.PARAMETER PassThru
    Return the result object (Summary, Results, BandwidthResults, AuthenticationStatus,
    OutputFiles) to the pipeline. Without -PassThru nothing is written to the pipeline.

.EXAMPLE
    .\test-m365-connect-speed.ps1
    Tests all endpoints and writes an HTML report to the current directory.

.EXAMPLE
    .\test-m365-connect-speed.ps1 -IncludeBandwidthTest -TestDuration 30

.EXAMPLE
    .\test-m365-connect-speed.ps1 -OutputFormat CSV -OutputPath "C:\Reports\m365-test.csv" -NoBrowser

.EXAMPLE
    .\test-m365-connect-speed.ps1 -OutputFormat JSON -NoPrompt -NoBrowser -PassThru
    Unattended run that returns the results to the pipeline.

.EXAMPLE
    .\test-m365-connect-speed.ps1 -IncludeAuthentication -NoPrompt
    Tests authenticated access using sessions that are already connected.

.EXAMPLE
    .\test-m365-connect-speed.ps1 -UploadResults -NoPrompt
    Uploads the report to the CIAOPS Azure Blob Storage container using the built-in SAS.

.EXAMPLE
    $env:M365_UPLOAD_SAS_URL = '<container SAS URL with create and write only>'
    .\test-m365-connect-speed.ps1 -UploadResults -UploadSasUrlEnvironmentVariable M365_UPLOAD_SAS_URL -NoPrompt
    Uploads the report using a SAS URL read from an environment variable instead of the
    built-in CIAOPS default.

.NOTES
    Author: CIAOPS
    Version: 2.2.0
    Created: July 2025
    Updated: January 2027

    Changelog:
    2.2.0 - Restored the built-in CIAOPS upload SAS. -UploadResults on its own uploads to
            the CIAOPS container again. -UploadSasUrl and -UploadSasUrlEnvironmentVariable
            remain optional overrides. SAS validation and query-string redaction are kept.
    2.1.0 - Required a runtime SAS URL for upload and validated the supplied SAS.
    2.0   - Connectivity test suite with optional explicit upload.

    The built-in CIAOPS SAS expires 2027-03-01. When it expires, pull the latest script.
    Any SAS that is used, including the built-in default, must use HTTPS, target Azure
    Blob Storage, and grant only create (c), write (w) and/or add (a) permissions. When a
    URL is shown, the query string is redacted.

.LINK
    https://github.com/directorcia/Office365/wiki/Microsoft-365-Connection-Speed-Test

.LINK
    https://github.com/directorcia/Office365/blob/master/test-m365-connect-speed.ps1

.LINK
    https://learn.microsoft.com/microsoft-365/enterprise/network-connectivity

.LINK
    https://learn.microsoft.com/microsoft-365/enterprise/office-365-network-connectivity-principles
#>

#Requires -Version 5.1
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Interactive console diagnostic tool; coloured host output is the intended user interface.')]
[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [ValidateRange(5, 300)]
    [int]$TestDuration = 10,

    [Parameter(Mandatory = $false)]
    [switch]$IncludeBandwidthTest,

    [Parameter(Mandatory = $false)]
    [ValidateSet('Console', 'CSV', 'JSON', 'HTML')]
    [string]$OutputFormat = 'HTML',

    [Parameter(Mandatory = $false)]
    [string]$OutputPath,

    [Parameter(Mandatory = $false)]
    [switch]$DetailedLogging,

    [Parameter(Mandatory = $false)]
    [switch]$IncludeAuthentication,

    [Parameter(Mandatory = $false)]
    [switch]$SkipAuthenticationCheck,

    [Parameter(Mandatory = $false)]
    [switch]$UploadResults,

    [Parameter(Mandatory = $false)]
    [string]$UploadSasUrl,

    [Parameter(Mandatory = $false)]
    [string]$UploadSasUrlEnvironmentVariable,

    [Parameter(Mandatory = $false)]
    [switch]$ShowUploadStats,

    [Parameter(Mandatory = $false)]
    [switch]$NoBrowser,

    [Parameter(Mandatory = $false)]
    [switch]$NoPrompt,

    [Parameter(Mandatory = $false)]
    [ValidateRange(1, 300)]
    [int]$TimeoutSeconds = 15,

    [Parameter(Mandatory = $false)]
    [switch]$PassThru
)

Set-StrictMode -Version 3.0

$script:ScriptVersion = '2.2.0'
$script:DetailedLoggingEnabled = [bool]$DetailedLogging
$script:TranscriptStarted = $false
$script:ResolvedUploadSasUrl = $null

# Azure Blob Storage configuration for CIAOPS upload service
# The built-in SAS expires 2027-03-01. When it expires, pull the latest script.
$AzureUploadConfig = @{
    SasUrl         = 'https://m365testresults.blob.core.windows.net/m365-metric-uploads?sp=cw&st=2025-07-21T22:44:29Z&se=2027-03-01T05:59:29Z&spr=https&sv=2024-11-04&sr=c&sig=VW2DQRwcublyIkByKae7xgcgQwk7SEVbcD3NngPR4bg%3D'
    ContainerName  = 'm365-metric-uploads'
    StorageAccount = 'm365testresults'
}

# Microsoft 365 service endpoints (ordered). Secondary names are informational.
$M365Endpoints = @(
    [ordered]@{ Service = 'Exchange Online';        Primary = 'outlook.office365.com';    Secondary = 'outlook.office.com';       Port = 443; Protocol = 'HTTPS'; Description = 'Exchange Online mail service' }
    [ordered]@{ Service = 'SharePoint Online';      Primary = 'sharepoint.com';           Secondary = 'tenant.sharepoint.com';    Port = 443; Protocol = 'HTTPS'; Description = 'SharePoint Online collaboration' }
    [ordered]@{ Service = 'Microsoft Teams';        Primary = 'teams.microsoft.com';      Secondary = 'teams.live.com';           Port = 443; Protocol = 'HTTPS'; Description = 'Microsoft Teams communication' }
    [ordered]@{ Service = 'OneDrive for Business';  Primary = 'onedrive.cloud.microsoft'; Secondary = 'tenant-my.sharepoint.com'; Port = 443; Protocol = 'HTTPS'; Description = 'OneDrive for Business file storage' }
    [ordered]@{ Service = 'Microsoft Entra ID';     Primary = 'login.microsoftonline.com'; Secondary = 'login.microsoft.com';     Port = 443; Protocol = 'HTTPS'; Description = 'Microsoft Entra ID authentication' }
    [ordered]@{ Service = 'Microsoft 365 Portal';   Primary = 'm365.cloud.microsoft';     Secondary = 'www.office.com';           Port = 443; Protocol = 'HTTPS'; Description = 'Microsoft 365 web apps and portal' }
    [ordered]@{ Service = 'Microsoft Graph';        Primary = 'graph.microsoft.com';      Secondary = 'graph.microsoft.us';       Port = 443; Protocol = 'HTTPS'; Description = 'Microsoft Graph API' }
    [ordered]@{ Service = 'Power Platform';         Primary = 'make.powerapps.com';       Secondary = 'admin.powerplatform.microsoft.com'; Port = 443; Protocol = 'HTTPS'; Description = 'Power Platform services' }
    [ordered]@{ Service = 'Microsoft Viva';         Primary = 'insights.cloud.microsoft'; Secondary = 'insights.viva.office.com'; Port = 443; Protocol = 'HTTPS'; Description = 'Microsoft Viva employee experience' }
    [ordered]@{ Service = 'Microsoft Purview';      Primary = 'purview.microsoft.com';    Secondary = 'compliance.microsoft.com'; Port = 443; Protocol = 'HTTPS'; Description = 'Microsoft Purview compliance' }
)

$BandwidthTestEndpoints = [ordered]@{
    'Microsoft.com Homepage' = 'https://www.microsoft.com'
    'Microsoft 365 Portal'   = 'https://www.office.com'
    'Azure Portal'           = 'https://portal.azure.com'
}

#region Helper functions

function Get-TempDirectoryPath {
    <#
    .SYNOPSIS
        Returns the system temp directory on Windows, Linux and macOS.
    #>
    return [System.IO.Path]::GetTempPath()
}

function Resolve-OutputFilePath {
    <#
    .SYNOPSIS
        Resolves an output path (relative to the current location) and creates its parent folder.
    #>
    param(
        [string]$Path,
        [Parameter(Mandatory)]
        [string]$DefaultFileName
    )

    $basePath = (Get-Location).ProviderPath
    if ([string]::IsNullOrWhiteSpace($Path)) {
        $fullPath = Join-Path $basePath $DefaultFileName
    }
    else {
        $candidate = $Path
        if (-not [System.IO.Path]::IsPathRooted($candidate)) {
            $candidate = Join-Path $basePath $candidate
        }
        $fullPath = [System.IO.Path]::GetFullPath($candidate)
        if ((Test-Path -LiteralPath $fullPath -PathType Container) -or $Path.EndsWith('/') -or $Path.EndsWith('\')) {
            $fullPath = Join-Path $fullPath $DefaultFileName
        }
    }

    $directory = Split-Path -Path $fullPath -Parent
    if (-not [string]::IsNullOrEmpty($directory) -and -not (Test-Path -LiteralPath $directory -PathType Container)) {
        New-Item -Path $directory -ItemType Directory -Force | Out-Null
    }
    return $fullPath
}

function ConvertTo-HtmlSafeText {
    <#
    .SYNOPSIS
        HTML-encodes a value for safe inclusion in the HTML report.
    #>
    param(
        [AllowNull()]
        [object]$Value
    )
    if ($null -eq $Value) { return '' }
    return [System.Net.WebUtility]::HtmlEncode([string]$Value)
}

function Write-TestProgress {
    param(
        [string]$Activity,
        [string]$Status,
        [int]$PercentComplete = 0
    )

    Write-Progress -Activity $Activity -Status $Status -PercentComplete $PercentComplete
    if ($script:DetailedLoggingEnabled) {
        Write-Verbose "[$((Get-Date).ToString('HH:mm:ss'))] $Activity - $Status"
    }
}

function Format-LocalDateTime {
    <#
    .SYNOPSIS
        Formats DateTime objects using the local system format.
    #>
    param(
        [DateTime]$DateTime,
        [switch]$DateOnly
    )

    if ($DateOnly) {
        return $DateTime.ToString('d')
    }
    return $DateTime.ToString()
}

function Get-ConnectionQuality {
    <#
    .SYNOPSIS
        Maps an average latency (ms) to a quality rating, colour and description.
    #>
    param(
        [double]$AverageLatency,
        [int]$SuccessfulConnections = 1
    )

    if ($SuccessfulConnections -le 0) {
        return [PSCustomObject]@{
            Rating      = 'N/A'
            Color       = 'Gray'
            HtmlColor   = '#6c757d'
            Description = 'No endpoints responded successfully, so connection quality could not be assessed.'
        }
    }

    if ($AverageLatency -lt 100) {
        return [PSCustomObject]@{ Rating = 'Excellent'; Color = 'Green'; HtmlColor = '#28a745'; Description = 'Outstanding performance with minimal delays. Ideal for real-time collaboration and video conferencing.' }
    }
    if ($AverageLatency -lt 200) {
        return [PSCustomObject]@{ Rating = 'Good'; Color = 'Green'; HtmlColor = '#28a745'; Description = 'Very responsive with slight delays. Suitable for most M365 activities including Teams calls.' }
    }
    if ($AverageLatency -lt 300) {
        return [PSCustomObject]@{ Rating = 'Fair'; Color = 'Yellow'; HtmlColor = '#ffc107'; Description = 'Noticeable delays but still functional. May experience minor delays in real-time applications.' }
    }
    if ($AverageLatency -lt 500) {
        return [PSCustomObject]@{ Rating = 'Poor'; Color = 'Red'; HtmlColor = '#dc3545'; Description = 'Significant delays affecting user experience. Video calls may be choppy, file uploads/downloads slower.' }
    }
    return [PSCustomObject]@{ Rating = 'Very Poor'; Color = 'Red'; HtmlColor = '#dc3545'; Description = 'Severe delays impacting productivity. Consider network optimization or contact IT support.' }
}

function Get-LatencyClass {
    param(
        [AllowNull()]
        [object]$Latency
    )
    if ($null -eq $Latency) { return 'latency-very-poor' }
    $value = [double]$Latency
    if ($value -lt 100) { return 'latency-excellent' }
    if ($value -lt 200) { return 'latency-good' }
    if ($value -lt 300) { return 'latency-fair' }
    if ($value -lt 500) { return 'latency-poor' }
    return 'latency-very-poor'
}

function Enable-ModernTlsProtocol {
    <#
    .SYNOPSIS
        On .NET Framework (Windows PowerShell 5.1) ensures TLS 1.2 is enabled without disabling other protocols.
    #>
    if ($PSVersionTable.PSVersion.Major -lt 6) {
        try {
            $tls12 = [System.Net.SecurityProtocolType]::Tls12
            if (([System.Net.ServicePointManager]::SecurityProtocol -band $tls12) -ne $tls12) {
                [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor $tls12
            }
        }
        catch {
            Write-Verbose "Unable to adjust TLS settings: $($_.Exception.Message)"
        }
    }
}

function Get-PublicIPAddress {
    <#
    .SYNOPSIS
        Gets the public IP address of the workstation running the test.
    #>
    param(
        [int]$TimeoutSeconds = 10
    )

    $ipServices = @(
        'https://api.ipify.org',
        'https://ipinfo.io/ip',
        'https://checkip.amazonaws.com',
        'https://icanhazip.com'
    )

    foreach ($service in $ipServices) {
        $response = $null
        $reader = $null
        try {
            Write-Verbose "Trying to get public IP from: $service"
            $webRequest = [System.Net.WebRequest]::Create($service)
            $webRequest.Timeout = $TimeoutSeconds * 1000
            $webRequest.Method = 'GET'
            if ($webRequest -is [System.Net.HttpWebRequest]) {
                $webRequest.UserAgent = "M365-Connection-Tester/$($script:ScriptVersion)"
                $webRequest.ReadWriteTimeout = $TimeoutSeconds * 1000
            }

            $response = $webRequest.GetResponse()
            $reader = New-Object System.IO.StreamReader($response.GetResponseStream())
            $publicIP = $reader.ReadToEnd().Trim()

            $parsed = $null
            if ([System.Net.IPAddress]::TryParse($publicIP, [ref]$parsed)) {
                Write-Verbose "Successfully retrieved public IP: $publicIP from $service"
                return @{
                    Success   = $true
                    IPAddress = $parsed.ToString()
                    Source    = $service
                    Error     = $null
                }
            }
            Write-Verbose "Invalid IP format received from ${service}: $publicIP"
        }
        catch {
            Write-Verbose "Failed to get public IP from ${service}: $($_.Exception.Message)"
        }
        finally {
            if ($reader) { $reader.Dispose() }
            if ($response) { $response.Close() }
        }
    }

    return @{
        Success   = $false
        IPAddress = 'Unknown'
        Source    = $null
        Error     = 'Unable to determine public IP address from any service'
    }
}

function Test-DNSResolution {
    param(
        [string]$Hostname,
        [int]$TimeoutMilliseconds = 5000
    )

    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $task = [System.Net.Dns]::GetHostAddressesAsync($Hostname)
        if (-not $task.Wait($TimeoutMilliseconds)) {
            $stopwatch.Stop()
            return @{
                Success        = $false
                ResolutionTime = $stopwatch.ElapsedMilliseconds
                IPAddresses    = @()
                Error          = "DNS resolution timed out after $TimeoutMilliseconds ms"
            }
        }
        $stopwatch.Stop()
        $addresses = @($task.Result | ForEach-Object { $_.ToString() })
        return @{
            Success        = ($addresses.Count -gt 0)
            ResolutionTime = $stopwatch.ElapsedMilliseconds
            IPAddresses    = $addresses
            Error          = $(if ($addresses.Count -gt 0) { $null } else { 'No addresses returned' })
        }
    }
    catch {
        $stopwatch.Stop()
        $message = $_.Exception.Message
        if ($_.Exception.InnerException) { $message = $_.Exception.InnerException.Message }
        return @{
            Success        = $false
            ResolutionTime = $stopwatch.ElapsedMilliseconds
            IPAddresses    = @()
            Error          = $message
        }
    }
}

function Test-HTTPSConnection {
    param(
        [string]$Url,
        [int]$TimeoutSeconds = 30
    )

    # Try HEAD request first
    $headResult = Test-HTTPSRequest -Url $Url -Method 'HEAD' -TimeoutSeconds $TimeoutSeconds

    # If HEAD is not allowed, try GET on the root
    if ($headResult.StatusCode -in @(405, 501)) {
        Write-Verbose "HEAD request returned $($headResult.StatusCode), trying GET request to root"
        $rootUrl = ([System.Uri]$Url).GetLeftPart([System.UriPartial]::Authority)
        $getResult = Test-HTTPSRequest -Url $rootUrl -Method 'GET' -TimeoutSeconds $TimeoutSeconds -MaxBytes 1024

        if ($getResult.Success -and $null -ne $getResult.StatusCode -and $getResult.StatusCode -lt 400) {
            return $getResult
        }
        if (-not $headResult.Success -and $getResult.Success) {
            return $getResult
        }
    }

    # If HEAD failed with 417 (Expectation Failed), try GET with the same URL
    if (-not $headResult.Success -and $headResult.StatusCode -eq 417) {
        Write-Verbose 'HEAD request failed with 417 Expectation Failed, trying GET request'
        $getResult = Test-HTTPSRequest -Url $Url -Method 'GET' -TimeoutSeconds $TimeoutSeconds -MaxBytes 1024
        if ($getResult.Success) {
            return $getResult
        }
    }

    return $headResult
}

function Test-HTTPSRequest {
    param(
        [string]$Url,
        [string]$Method = 'HEAD',
        [int]$TimeoutSeconds = 30,
        [int]$MaxBytes = 0
    )

    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $response = $null
    try {
        $webRequest = [System.Net.WebRequest]::Create($Url)
        $webRequest.Timeout = $TimeoutSeconds * 1000
        $webRequest.Method = $Method

        if ($webRequest -is [System.Net.HttpWebRequest]) {
            $webRequest.UserAgent = "M365-Connection-Tester/$($script:ScriptVersion)"
            $webRequest.ServicePoint.Expect100Continue = $false
            $webRequest.KeepAlive = $false
            $webRequest.AllowAutoRedirect = $true
            $webRequest.ReadWriteTimeout = $TimeoutSeconds * 1000

            if ($Method -eq 'GET' -and $MaxBytes -gt 0) {
                $webRequest.AddRange(0, $MaxBytes - 1)
            }
        }

        $response = $webRequest.GetResponse()
        $stopwatch.Stop()

        return @{
            Success           = $true
            ResponseTime      = $stopwatch.ElapsedMilliseconds
            StatusCode        = [int]$response.StatusCode
            StatusDescription = $response.StatusDescription
            ContentLength     = $response.ContentLength
            Error             = $null
        }
    }
    catch [System.Net.WebException] {
        $stopwatch.Stop()
        $webException = $_.Exception
        $statusCode = $null
        if ($webException.Response) {
            $response = $webException.Response
            try { $statusCode = [int]$webException.Response.StatusCode } catch { $statusCode = $null }
        }

        # These codes indicate the endpoint is reachable and the service is responding
        $isConnectivitySuccess = $statusCode -in @(401, 403, 404, 405, 417, 429)

        return @{
            Success           = $isConnectivitySuccess
            ResponseTime      = $stopwatch.ElapsedMilliseconds
            StatusCode        = $statusCode
            StatusDescription = $(if ($isConnectivitySuccess) { "Server responding (HTTP $statusCode)" } else { $webException.Message })
            ContentLength     = $null
            Error             = $(if (-not $isConnectivitySuccess) { $webException.Message } else { $null })
        }
    }
    catch {
        $stopwatch.Stop()
        return @{
            Success           = $false
            ResponseTime      = $stopwatch.ElapsedMilliseconds
            StatusCode        = $null
            StatusDescription = $null
            ContentLength     = $null
            Error             = $_.Exception.Message
        }
    }
    finally {
        if ($response) { $response.Close() }
    }
}

function Test-PortConnectivity {
    param(
        [string]$Hostname,
        [int]$Port,
        [int]$TimeoutSeconds = 10
    )

    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $tcpClient = $null
    $waitHandle = $null
    try {
        $tcpClient = New-Object System.Net.Sockets.TcpClient
        $asyncResult = $tcpClient.BeginConnect($Hostname, $Port, $null, $null)
        $waitHandle = $asyncResult.AsyncWaitHandle

        if ($waitHandle.WaitOne($TimeoutSeconds * 1000)) {
            $tcpClient.EndConnect($asyncResult)
            $stopwatch.Stop()
            return @{
                Success        = $true
                ConnectionTime = $stopwatch.ElapsedMilliseconds
                Error          = $null
            }
        }

        $stopwatch.Stop()
        return @{
            Success        = $false
            ConnectionTime = $stopwatch.ElapsedMilliseconds
            Error          = "Connection timeout after $TimeoutSeconds seconds"
        }
    }
    catch {
        $stopwatch.Stop()
        $message = $_.Exception.Message
        if ($_.Exception.InnerException) { $message = $_.Exception.InnerException.Message }
        return @{
            Success        = $false
            ConnectionTime = $stopwatch.ElapsedMilliseconds
            Error          = $message
        }
    }
    finally {
        if ($waitHandle) { $waitHandle.Close() }
        if ($tcpClient) { $tcpClient.Close() }
    }
}

function Test-BandwidthSpeed {
    param(
        [string]$TestUrl,
        [int]$DurationSeconds = 10,
        [int]$TimeoutSeconds = 30
    )

    $overall = [System.Diagnostics.Stopwatch]::StartNew()
    $transferMs = [double]0
    $totalBytesRead = [long]0
    $testCount = 0
    $failedCount = 0
    $maxTests = 15
    $lastError = $null

    try {
        Write-TestProgress -Activity 'Bandwidth Testing' -Status "Testing download speed from $TestUrl"

        while ($overall.ElapsedMilliseconds -lt ($DurationSeconds * 1000) -and $testCount -lt $maxTests) {
            $response = $null
            $stream = $null
            try {
                $separator = $(if ($TestUrl.Contains('?')) { '&' } else { '?' })
                $requestUrl = "$TestUrl$separator" + 'nocache=' + [Guid]::NewGuid().ToString('N')
                $webRequest = [System.Net.WebRequest]::Create($requestUrl)
                $webRequest.Timeout = $TimeoutSeconds * 1000
                $webRequest.Method = 'GET'
                if ($webRequest -is [System.Net.HttpWebRequest]) {
                    $webRequest.UserAgent = "M365-Connection-Tester/$($script:ScriptVersion)"
                    $webRequest.ReadWriteTimeout = $TimeoutSeconds * 1000
                    $webRequest.AutomaticDecompression = [System.Net.DecompressionMethods]::None
                }

                $requestStopwatch = [System.Diagnostics.Stopwatch]::StartNew()
                $response = $webRequest.GetResponse()
                $stream = $response.GetResponseStream()
                $buffer = New-Object byte[] 65536
                $bytesThisRequest = [long]0
                while (($read = $stream.Read($buffer, 0, $buffer.Length)) -gt 0) {
                    $bytesThisRequest += $read
                }
                $requestStopwatch.Stop()

                if ($bytesThisRequest -gt 0) {
                    $transferMs += $requestStopwatch.Elapsed.TotalMilliseconds
                    $totalBytesRead += $bytesThisRequest
                    $testCount++
                }

                if ($testCount -gt 0 -and $testCount % 2 -eq 0 -and $transferMs -gt 0) {
                    $currentSpeedMbps = [math]::Round((($totalBytesRead * 8) / ($transferMs / 1000)) / 1000000, 2)
                    Write-TestProgress -Activity 'Bandwidth Testing' -Status "Completed $testCount requests - Downloaded $([math]::Round($totalBytesRead / 1KB, 2)) KB - Current speed: $currentSpeedMbps Mbps"
                }

                Start-Sleep -Milliseconds 200
            }
            catch {
                $failedCount++
                $lastError = $_.Exception.Message
                Write-Verbose "Request failed: $lastError"
                if ($failedCount -ge 3 -and $testCount -eq 0) { break }
                Start-Sleep -Milliseconds 500
            }
            finally {
                if ($stream) { $stream.Dispose() }
                if ($response) { $response.Close() }
            }
        }

        $overall.Stop()

        if ($totalBytesRead -gt 0 -and $testCount -gt 0 -and $transferMs -gt 0) {
            $speedBps = $totalBytesRead / ($transferMs / 1000)
            $speedMbps = ($speedBps * 8) / 1000000

            return @{
                Success         = $true
                DownloadedBytes = $totalBytesRead
                DurationMs      = [math]::Round($transferMs, 0)
                SpeedBps        = $speedBps
                SpeedMbps       = [math]::Round($speedMbps, 2)
                RequestCount    = $testCount
                Error           = $null
            }
        }

        $reason = "No successful requests completed within $DurationSeconds seconds"
        if ($lastError) { $reason = "$reason ($lastError)" }
        return @{
            Success         = $false
            DownloadedBytes = 0
            DurationMs      = $overall.ElapsedMilliseconds
            SpeedBps        = 0
            SpeedMbps       = 0
            RequestCount    = $testCount
            Error           = $reason
        }
    }
    catch {
        return @{
            Success         = $false
            DownloadedBytes = 0
            DurationMs      = 0
            SpeedBps        = 0
            SpeedMbps       = 0
            RequestCount    = 0
            Error           = $_.Exception.Message
        }
    }
}

function Open-ReportInBrowser {
    <#
    .SYNOPSIS
        Opens a file with the default application on Windows, macOS or Linux.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )

    try {
        $onWindows = $true
        if ($PSVersionTable.PSVersion.Major -ge 6) {
            $onWindows = [System.Runtime.InteropServices.RuntimeInformation]::IsOSPlatform([System.Runtime.InteropServices.OSPlatform]::Windows)
        }
        if ($onWindows) {
            Start-Process -FilePath $Path -ErrorAction Stop
        }
        elseif ([System.Runtime.InteropServices.RuntimeInformation]::IsOSPlatform([System.Runtime.InteropServices.OSPlatform]::OSX)) {
            Start-Process -FilePath 'open' -ArgumentList @($Path) -ErrorAction Stop
        }
        else {
            $opener = Get-Command -Name 'xdg-open' -ErrorAction SilentlyContinue
            if (-not $opener) {
                Write-Host "HTML report saved. You can open it manually: $Path" -ForegroundColor Yellow
                return $false
            }
            Start-Process -FilePath $opener.Source -ArgumentList @($Path) -ErrorAction Stop
        }
        Write-Host 'Opening HTML report in your default browser...' -ForegroundColor Green
        return $true
    }
    catch {
        Write-Host "HTML report saved. You can open it manually: $Path" -ForegroundColor Yellow
        return $false
    }
}

#endregion

#region Upload functions

function ConvertTo-RedactedUploadUrl {
    <#
    .SYNOPSIS
        Returns an upload URL with the query string removed so a SAS is never displayed.
    #>
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Url
    )

    if ([string]::IsNullOrWhiteSpace($Url)) {
        return ''
    }

    $uri = $null
    if ([System.Uri]::TryCreate($Url, [System.UriKind]::Absolute, [ref]$uri) -and $uri.IsAbsoluteUri) {
        return $uri.GetLeftPart([System.UriPartial]::Path)
    }

    $parts = $Url.Split('?')
    return $parts[0]
}

function ConvertTo-SafeUploadErrorMessage {
    <#
    .SYNOPSIS
        Removes query strings from an error message so a SAS URL is never logged.
    #>
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Message
    )

    if ([string]::IsNullOrWhiteSpace($Message)) {
        return $Message
    }

    return [regex]::Replace($Message, '\?[^\s'']+', '?[redacted]')
}

function ConvertFrom-SasQueryString {
    <#
    .SYNOPSIS
        Parses a SAS query string into a hashtable of lower-cased parameter names.
    #>
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Query
    )

    $map = @{}
    if ([string]::IsNullOrWhiteSpace($Query)) {
        return $map
    }

    foreach ($pair in $Query.TrimStart('?').Split('&')) {
        if ([string]::IsNullOrWhiteSpace($pair)) {
            continue
        }

        $separator = $pair.IndexOf('=')
        if ($separator -lt 0) {
            $name = [System.Uri]::UnescapeDataString($pair)
            $value = ''
        }
        else {
            $name = [System.Uri]::UnescapeDataString($pair.Substring(0, $separator))
            $value = [System.Uri]::UnescapeDataString($pair.Substring($separator + 1))
        }

        if (-not [string]::IsNullOrWhiteSpace($name)) {
            $map[$name.ToLowerInvariant()] = $value
        }
    }

    return $map
}

function Test-AzureBlobStorageHost {
    <#
    .SYNOPSIS
        Returns true when the host is an Azure Blob Storage endpoint, including sovereign clouds.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$HostName
    )

    $normalized = $HostName.ToLowerInvariant()
    $suffixes = @(
        '.blob.core.windows.net',
        '.blob.core.usgovcloudapi.net',
        '.blob.core.chinacloudapi.cn',
        '.blob.core.cloudapi.de'
    )

    foreach ($suffix in $suffixes) {
        if ($normalized.EndsWith($suffix) -and $normalized.Length -gt $suffix.Length) {
            return $true
        }
    }

    return $false
}

function Test-M365UploadSasUrl {
    <#
    .SYNOPSIS
        Validates a container SAS URL for result upload without contacting the network.
    #>
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$SasUrl
    )

    $redacted = ConvertTo-RedactedUploadUrl -Url $SasUrl
    $signatureParameter = -join @([char]115, [char]105, [char]103)

    if ([string]::IsNullOrWhiteSpace($SasUrl)) {
        return @{
            Valid       = $false
            Error       = 'The upload SAS URL is empty.'
            RedactedUrl = $redacted
        }
    }

    $uri = $null
    if (-not [System.Uri]::TryCreate($SasUrl, [System.UriKind]::Absolute, [ref]$uri)) {
        return @{
            Valid       = $false
            Error       = 'The upload SAS URL is not a valid absolute URL.'
            RedactedUrl = $redacted
        }
    }

    if ($uri.Scheme -ne [System.Uri]::UriSchemeHttps) {
        return @{
            Valid       = $false
            Error       = "The upload SAS URL must use HTTPS. Received: $redacted"
            RedactedUrl = $redacted
        }
    }

    if (-not (Test-AzureBlobStorageHost -HostName $uri.Host)) {
        return @{
            Valid       = $false
            Error       = "The upload SAS URL must target an Azure Blob Storage host (blob.core.windows.net or a sovereign-cloud blob endpoint). Received: $redacted"
            RedactedUrl = $redacted
        }
    }

    $query = ConvertFrom-SasQueryString -Query $uri.Query
    if (-not $query.ContainsKey($signatureParameter) -or [string]::IsNullOrWhiteSpace([string]$query[$signatureParameter])) {
        return @{
            Valid       = $false
            Error       = "The upload SAS URL must include a signature query parameter. Received: $redacted"
            RedactedUrl = $redacted
        }
    }

    if (-not $query.ContainsKey('se') -or [string]::IsNullOrWhiteSpace([string]$query['se'])) {
        return @{
            Valid       = $false
            Error       = "The upload SAS URL must include an expiry (se). Received: $redacted"
            RedactedUrl = $redacted
        }
    }

    $expiry = [datetimeoffset]::MinValue
    $parsed = [datetimeoffset]::TryParse(
        [string]$query['se'],
        [System.Globalization.CultureInfo]::InvariantCulture,
        [System.Globalization.DateTimeStyles]::AssumeUniversal,
        [ref]$expiry
    )
    if (-not $parsed) {
        return @{
            Valid       = $false
            Error       = "The upload SAS URL expiry (se) could not be parsed. Received: $redacted"
            RedactedUrl = $redacted
        }
    }

    if ($expiry -le [datetimeoffset]::UtcNow) {
        return @{
            Valid       = $false
            Error       = "The upload SAS URL has expired. Received: $redacted"
            RedactedUrl = $redacted
        }
    }

    if (-not $query.ContainsKey('sp') -or [string]::IsNullOrWhiteSpace([string]$query['sp'])) {
        return @{
            Valid       = $false
            Error       = "The upload SAS URL must include permissions (sp) limited to create, write and/or add. Received: $redacted"
            RedactedUrl = $redacted
        }
    }

    $permissions = ([string]$query['sp']).ToLowerInvariant()
    $allowed = @('c', 'w', 'a')
    foreach ($character in $permissions.ToCharArray()) {
        $token = [string]$character
        if ($allowed -notcontains $token) {
            return @{
                Valid       = $false
                Error       = "The upload SAS URL permissions (sp) must contain only create, write and/or add (c, w, a). Broader permissions such as read, list, delete, or tag are not allowed. Received: $redacted"
                RedactedUrl = $redacted
            }
        }
    }

    return @{
        Valid       = $true
        Error       = $null
        RedactedUrl = $redacted
    }
}

function Resolve-M365UploadSasUrl {
    <#
    .SYNOPSIS
        Resolves the upload SAS URL. Precedence: -UploadSasUrl, then the named
        environment variable, then the built-in CIAOPS default.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [string]$UploadSasUrl,
        [string]$UploadSasUrlEnvironmentVariable,
        [string]$DefaultSasUrl
    )

    if (-not [string]::IsNullOrWhiteSpace($UploadSasUrl)) {
        return $UploadSasUrl.Trim()
    }

    if (-not [string]::IsNullOrWhiteSpace($UploadSasUrlEnvironmentVariable)) {
        $name = $UploadSasUrlEnvironmentVariable.Trim()
        $value = [Environment]::GetEnvironmentVariable($name, 'Process')
        if ([string]::IsNullOrWhiteSpace($value)) {
            $value = [Environment]::GetEnvironmentVariable($name)
        }
        if ([string]::IsNullOrWhiteSpace($value)) {
            throw "Environment variable '$name' is not set or is empty. Set it to a container SAS URL, pass -UploadSasUrl, or omit the override to use the built-in CIAOPS default."
        }
        return $value.Trim()
    }

    if (-not [string]::IsNullOrWhiteSpace($DefaultSasUrl)) {
        return $DefaultSasUrl.Trim()
    }

    throw 'No upload SAS URL is available. Pass -UploadSasUrl, set -UploadSasUrlEnvironmentVariable, or use a script that includes the built-in CIAOPS default.'
}

function Assert-M365UploadSasUrl {
    <#
    .SYNOPSIS
        Resolves and validates the upload SAS URL, stopping with a clear message on failure.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [string]$UploadSasUrl,
        [string]$UploadSasUrlEnvironmentVariable,
        [string]$DefaultSasUrl
    )

    $resolved = Resolve-M365UploadSasUrl -UploadSasUrl $UploadSasUrl -UploadSasUrlEnvironmentVariable $UploadSasUrlEnvironmentVariable -DefaultSasUrl $DefaultSasUrl
    $check = Test-M365UploadSasUrl -SasUrl $resolved
    if (-not $check.Valid) {
        $message = $check.Error
        $usingDefault = [string]::IsNullOrWhiteSpace($UploadSasUrl) -and [string]::IsNullOrWhiteSpace($UploadSasUrlEnvironmentVariable)
        if ($usingDefault -and $message -match 'expired') {
            $message = "$message The built-in CIAOPS SAS expires 2027-03-01. Pull the latest script from https://github.com/directorcia/Office365."
        }
        throw $message
    }
    return $resolved
}

function Send-AzureBlobFile {
    [OutputType([hashtable])]
    <#
    .SYNOPSIS
        Uploads a file to Azure Blob Storage using a container SAS URL.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$FilePath,

        [Parameter(Mandatory)]
        [string]$SasUrl
    )

    $requestStream = $null
    $response = $null
    try {
        $sasCheck = Test-M365UploadSasUrl -SasUrl $SasUrl
        if (-not $sasCheck.Valid) {
            return @{
                Success = $false
                Error   = $sasCheck.Error
            }
        }

        if (-not (Test-Path -LiteralPath $FilePath -PathType Leaf)) {
            return @{
                Success = $false
                Error   = "File not found: $FilePath"
            }
        }

        Write-Host 'Uploading test results to CIAOPS Azure Storage...' -ForegroundColor Yellow
        Write-Host "Upload destination: $($sasCheck.RedactedUrl)" -ForegroundColor Gray

        $timestamp = Get-Date -Format 'yyyy-MM-dd_HH-mm-ss'
        $randomId = [Guid]::NewGuid().ToString().Substring(0, 8)
        $fileName = [System.IO.Path]::GetFileNameWithoutExtension($FilePath)
        $extension = [System.IO.Path]::GetExtension($FilePath)
        $uniqueBlobName = "$fileName-$timestamp-$randomId$extension"

        $parts = $SasUrl.Split('?')
        $containerUrl = $parts[0].TrimEnd('/')
        $sasParams = $(if ($parts.Count -gt 1) { $parts[1] } else { '' })
        $uploadUrl = "$containerUrl/$([System.Uri]::EscapeDataString($uniqueBlobName))?$sasParams"

        $contentType = switch ($extension.ToLowerInvariant()) {
            '.html' { 'text/html; charset=utf-8' }
            '.htm'  { 'text/html; charset=utf-8' }
            '.csv'  { 'text/csv; charset=utf-8' }
            '.json' { 'application/json; charset=utf-8' }
            default { 'application/octet-stream' }
        }

        # Read raw bytes so the uploaded file is identical to the local file
        $bytes = [System.IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $FilePath).ProviderPath)
        $fileSize = $bytes.Length

        $webRequest = [System.Net.WebRequest]::Create($uploadUrl)
        $webRequest.Method = 'PUT'
        $webRequest.ContentType = $contentType
        $webRequest.ContentLength = $fileSize
        $webRequest.Headers.Add('x-ms-blob-type', 'BlockBlob')
        $webRequest.Headers.Add('x-ms-meta-uploaded', (Get-Date).ToString('o'))
        $webRequest.Headers.Add('x-ms-meta-source', 'm365-connection-test')
        $webRequest.Timeout = 60000
        if ($webRequest -is [System.Net.HttpWebRequest]) {
            $webRequest.ReadWriteTimeout = 300000
        }

        $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
        $requestStream = $webRequest.GetRequestStream()
        $requestStream.Write($bytes, 0, $bytes.Length)
        $requestStream.Close()
        $requestStream = $null

        $response = $webRequest.GetResponse()
        $statusCode = [int]$response.StatusCode
        $stopwatch.Stop()

        if ($statusCode -eq 201) {
            Write-Host 'Upload successful!' -ForegroundColor Green
            Write-Host "Upload Time: $($stopwatch.ElapsedMilliseconds)ms" -ForegroundColor Gray
            Write-Host "File Size: $([math]::Round($fileSize / 1KB, 2)) KB" -ForegroundColor Gray

            return @{
                Success    = $true
                BlobName   = $uniqueBlobName
                UploadTime = $stopwatch.ElapsedMilliseconds
                FileSize   = $fileSize
                HttpStatus = $statusCode
            }
        }
        return @{
            Success    = $false
            Error      = "HTTP Status: $statusCode"
            HttpStatus = $statusCode
        }
    }
    catch [System.Net.WebException] {
        $statusCode = 'Unknown'
        if ($_.Exception.Response) {
            try { $statusCode = [int]$_.Exception.Response.StatusCode } catch { $statusCode = 'Unknown' }
            $_.Exception.Response.Close()
        }
        return @{
            Success    = $false
            Error      = ConvertTo-SafeUploadErrorMessage -Message "HTTP Error ${statusCode}: $($_.Exception.Message)"
            HttpStatus = $statusCode
        }
    }
    catch {
        return @{
            Success    = $false
            Error      = ConvertTo-SafeUploadErrorMessage -Message $_.Exception.Message
            HttpStatus = $null
        }
    }
    finally {
        if ($requestStream) { $requestStream.Dispose() }
        if ($response) { $response.Close() }
    }
}

#endregion

#region HTML report

function Export-M365HtmlReport {
    <#
    .SYNOPSIS
        Generates an HTML report of the M365 connection test results.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [array]$TestResults,
        [array]$BandwidthResults,
        [hashtable]$Summary,
        [hashtable]$AuthenticationStatus,
        [string]$OutputPath,
        [bool]$IncludeBandwidthTest,
        [bool]$IncludeAuthentication
    )

    if (-not $PSCmdlet.ShouldProcess($OutputPath, 'Write HTML report')) {
        return
    }

    $TestResults = @($TestResults | Where-Object { $null -ne $_ })
    $BandwidthResults = @($BandwidthResults | Where-Object { $null -ne $_ })

    $quality = Get-ConnectionQuality -AverageLatency ([double]$Summary.AverageLatency) -SuccessfulConnections ([int]$Summary.SuccessfulConnections)
    $qualityColor = $quality.HtmlColor
    $connectionQuality = ConvertTo-HtmlSafeText $quality.Rating

    $testStartText = ConvertTo-HtmlSafeText (Format-LocalDateTime -DateTime $Summary.TestStart)
    $durationText = if ($Summary.TestEnd) { [math]::Round((New-TimeSpan -Start $Summary.TestStart -End $Summary.TestEnd).TotalSeconds, 1) } else { 0 }
    $publicIpText = ConvertTo-HtmlSafeText $Summary.WorkstationPublicIP
    $generatedText = ConvertTo-HtmlSafeText (Format-LocalDateTime -DateTime (Get-Date))

    # Generate HTML content
    $htmlContent = @"
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Microsoft 365 Connection Test Report</title>
    <style>
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            margin: 0;
            padding: 20px;
            background-color: #f5f5f5;
            color: #333;
        }
        .container {
            max-width: 1200px;
            margin: 0 auto;
            background-color: white;
            border-radius: 8px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
            padding: 30px;
        }
        .header {
            text-align: center;
            margin-bottom: 30px;
            padding-bottom: 20px;
            border-bottom: 3px solid #0078d4;
        }
        .header h1 {
            color: #0078d4;
            margin: 0;
            font-size: 2.5em;
        }
        .header .subtitle {
            color: #666;
            margin: 10px 0;
            font-size: 1.1em;
        }
        .summary-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(250px, 1fr));
            gap: 20px;
            margin-bottom: 30px;
        }
        .summary-card {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 20px;
            border-radius: 8px;
            text-align: center;
        }
        .summary-card h3 {
            margin: 0 0 10px 0;
            font-size: 1.2em;
        }
        .summary-card .value {
            font-size: 2em;
            font-weight: bold;
            margin: 10px 0;
        }
        .quality-card {
            background: linear-gradient(135deg, $qualityColor 0%, $qualityColor 100%);
        }
        .section {
            margin-bottom: 30px;
        }
        .section h2 {
            color: #0078d4;
            border-bottom: 2px solid #0078d4;
            padding-bottom: 10px;
            margin-bottom: 20px;
        }
        .table-container {
            overflow-x: auto;
            margin-bottom: 20px;
        }
        table {
            width: 100%;
            border-collapse: collapse;
            background-color: white;
            border-radius: 8px;
            overflow: hidden;
            box-shadow: 0 2px 5px rgba(0,0,0,0.1);
        }
        th, td {
            padding: 12px 15px;
            text-align: left;
            border-bottom: 1px solid #ddd;
        }
        th {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            font-weight: 600;
            text-transform: uppercase;
            font-size: 0.9em;
            letter-spacing: 0.5px;
        }
        tr:hover {
            background-color: #f8f9fa;
        }
        .status-success {
            color: #28a745;
            font-weight: bold;
        }
        .status-error {
            color: #dc3545;
            font-weight: bold;
        }
        .status-warning {
            color: #ffc107;
            font-weight: bold;
        }
        /* Latency cell styling with strong background colors and readable text */
        .latency-excellent {
            background-color: #28a745;
            color: white;
            font-weight: bold;
            text-align: center;
            border-radius: 4px;
            padding: 8px 12px;
        }
        .latency-good {
            background-color: #17a2b8;
            color: white;
            font-weight: bold;
            text-align: center;
            border-radius: 4px;
            padding: 8px 12px;
        }
        .latency-fair {
            background-color: #ffc107;
            color: #212529;
            font-weight: bold;
            text-align: center;
            border-radius: 4px;
            padding: 8px 12px;
        }
        .latency-poor {
            background-color: #fd7e14;
            color: white;
            font-weight: bold;
            text-align: center;
            border-radius: 4px;
            padding: 8px 12px;
        }
        .latency-very-poor {
            background-color: #dc3545;
            color: white;
            font-weight: bold;
            text-align: center;
            border-radius: 4px;
            padding: 8px 12px;
        }
        .recommendations {
            background-color: #e7f3ff;
            border-left: 4px solid #0078d4;
            padding: 20px;
            border-radius: 0 8px 8px 0;
        }
        .recommendations h3 {
            color: #0078d4;
            margin-top: 0;
        }
        .recommendations ul {
            margin: 10px 0;
            padding-left: 20px;
        }
        .recommendations li {
            margin: 8px 0;
        }
        .footer {
            text-align: center;
            margin-top: 30px;
            padding-top: 20px;
            border-top: 1px solid #ddd;
            color: #666;
            font-size: 0.9em;
        }
        .bandwidth-chart {
            margin: 20px 0;
        }
        .speed-bar {
            height: 30px;
            background: linear-gradient(90deg, #ff6b6b 0%, #feca57 50%, #48dbfb 100%);
            border-radius: 15px;
            position: relative;
            margin: 10px 0;
            overflow: hidden;
        }
        .speed-indicator {
            position: absolute;
            top: 0;
            left: 0;
            height: 100%;
            background-color: rgba(255,255,255,0.3);
            border-radius: 15px;
            transition: width 0.3s ease;
        }
        .speed-text {
            position: absolute;
            top: 50%;
            left: 10px;
            transform: translateY(-50%);
            color: white;
            font-weight: bold;
            text-shadow: 1px 1px 2px rgba(0,0,0,0.5);
        }
        @media (max-width: 768px) {
            .container {
                padding: 15px;
            }
            .summary-grid {
                grid-template-columns: 1fr;
            }
            .header h1 {
                font-size: 2em;
            }
            table {
                font-size: 0.9em;
            }
        }
    </style>

</head>
<body>
    <div class="container">
        <div class="header">
            <h1>&#128279; Microsoft 365 Connection Test Report</h1>
            <div class="subtitle">Generated on $testStartText</div>
            <div class="subtitle">Test Duration: $durationText seconds</div>
        </div>

        <div class="summary-grid">
            <div class="summary-card">
                <h3>Total Endpoints</h3>
                <div class="value">$($Summary.TotalEndpoints)</div>
            </div>
            <div class="summary-card">
                <h3>Successful</h3>
                <div class="value">$($Summary.SuccessfulConnections)</div>
            </div>
            <div class="summary-card">
                <h3>Failed</h3>
                <div class="value">$($Summary.FailedConnections)</div>
            </div>
            <div class="summary-card">
                <h3>Workstation IP</h3>
                <div class="value" style="font-size: 1.2em;">$publicIpText</div>
                <div style="font-size: 0.8em; margin-top: 5px; opacity: 0.9;">Public IP Address</div>
            </div>
            <div class="summary-card quality-card">
                <h3>Connection Quality</h3>
                <div class="value">$connectionQuality</div>
                <div style="font-size: 0.9em; margin-top: 5px;">$($Summary.AverageLatency)ms avg</div>
            </div>
        </div>

        <div class="section">
            <h2>Connection Test Results</h2>
            <div class="table-container">
                <table>
                    <thead>
                        <tr>
                            <th>Service</th>
                            <th>Endpoint</th>
                            <th>Status</th>
                            <th>Total Latency</th>
                            <th>DNS</th>
                            <th>Port</th>
                            <th>HTTPS</th>
"@

    if ($IncludeAuthentication) {
        $htmlContent += @"
                            <th>Auth</th>
"@
    }

    $htmlContent += @"
                        </tr>
                    </thead>
                    <tbody>
"@

    foreach ($result in $TestResults) {
        $statusClass = if ($result.OverallSuccess) { 'status-success' } else { 'status-error' }
        $statusIcon = if ($result.OverallSuccess) { '&#9989;' } else { '&#10060;' }
        $statusText = if ($result.OverallSuccess) { 'Success' } else { 'Failed' }
        $latencyClass = if ($result.OverallSuccess) { Get-LatencyClass -Latency $result.TotalLatency } else { 'latency-very-poor' }

        $dnsStatus = if ($result.DNSResolution -and $result.DNSResolution.Success) { "&#9989; $($result.DNSResolution.ResolutionTime)ms" } else { '&#10060; Failed' }
        $portStatus = if ($result.PortConnectivity -and $result.PortConnectivity.Success) { "&#9989; $($result.PortConnectivity.ConnectionTime)ms" } else { '&#10060; Failed' }
        $httpsStatus = if ($result.HTTPSResponse -and $result.HTTPSResponse.Success) { "&#9989; $($result.HTTPSResponse.ResponseTime)ms" } else { '&#10060; Failed' }
        $latencyText = if ($result.OverallSuccess) { "$($result.TotalLatency)ms" } else { 'N/A' }

        $serviceText = ConvertTo-HtmlSafeText $result.Service
        $descriptionText = ConvertTo-HtmlSafeText $result.Description
        $endpointText = ConvertTo-HtmlSafeText $result.Endpoint

        $htmlContent += @"
                        <tr>
                            <td><strong>$serviceText</strong><br><small style="color: #666;">$descriptionText</small></td>
                            <td><code>$endpointText</code></td>
                            <td class="$statusClass">$statusIcon $statusText</td>
                            <td class="$latencyClass">$latencyText</td>
                            <td>$dnsStatus</td>
                            <td>$portStatus</td>
                            <td>$httpsStatus</td>
"@

        if ($IncludeAuthentication) {
            $auth = $result.AuthenticationTest
            $authStatus = if ($auth -and $auth.AuthenticationTest) {
                "&#9989; $($auth.AuthenticationTime)ms"
            }
            elseif ($auth -and $auth.AuthenticationError) {
                '&#10060; Error'
            }
            else {
                '&#10134; N/A'
            }
            $htmlContent += @"
                            <td>$authStatus</td>
"@
        }

        $htmlContent += @"
                        </tr>
"@
    }

    $htmlContent += @"
                    </tbody>
                </table>
            </div>

            <!-- Connection Quality Legend -->
            <div style="margin-top: 20px; padding: 15px; background-color: #f8f9fa; border-radius: 8px; border-left: 4px solid #0078d4;">
                <h4 style="margin: 0 0 15px 0; color: #0078d4;">🎯 Connection Quality Guide</h4>
                <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(250px, 1fr)); gap: 10px;">
                    <div style="display: flex; align-items: center;">
                        <div style="width: 20px; height: 12px; background-color: #28a745; border-radius: 6px; margin-right: 8px;"></div>
                        <span style="font-size: 0.9em;"><strong>Excellent (&lt; 100ms):</strong> Outstanding performance</span>
                    </div>
                    <div style="display: flex; align-items: center;">
                        <div style="width: 20px; height: 12px; background-color: #17a2b8; border-radius: 6px; margin-right: 8px;"></div>
                        <span style="font-size: 0.9em;"><strong>Good (100-200ms):</strong> Very responsive</span>
                    </div>
                    <div style="display: flex; align-items: center;">
                        <div style="width: 20px; height: 12px; background-color: #ffc107; border-radius: 6px; margin-right: 8px;"></div>
                        <span style="font-size: 0.9em;"><strong>Fair (200-300ms):</strong> Noticeable delays</span>
                    </div>
                    <div style="display: flex; align-items: center;">
                        <div style="width: 20px; height: 12px; background-color: #fd7e14; border-radius: 6px; margin-right: 8px;"></div>
                        <span style="font-size: 0.9em;"><strong>Poor (300-500ms):</strong> Significant delays</span>
                    </div>
                    <div style="display: flex; align-items: center;">
                        <div style="width: 20px; height: 12px; background-color: #dc3545; border-radius: 6px; margin-right: 8px;"></div>
                        <span style="font-size: 0.9em;"><strong>Very Poor (&gt; 500ms):</strong> Severe delays</span>
                    </div>
                </div>
                <p style="margin: 10px 0 0 0; font-size: 0.85em; color: #666; font-style: italic;">
                    💡 Latency values in the table above are color-coded according to these performance ranges
                </p>
            </div>

            <!-- Test Components Explanation -->
            <div style="margin-top: 20px; padding: 15px; background-color: #f8f9fa; border-radius: 8px; border-left: 4px solid #0078d4;">
                <h4 style="margin: 0 0 15px 0; color: #0078d4;">🔍 Test Components Explained</h4>
                <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(300px, 1fr)); gap: 15px;">
                    <div style="padding: 10px; background-color: white; border-radius: 6px; border-left: 3px solid #28a745;">
                        <h5 style="margin: 0 0 8px 0; color: #28a745;">🌐 DNS Resolution</h5>
                        <p style="margin: 0; font-size: 0.9em; color: #666;">Tests how quickly your system can resolve the Microsoft 365 service domain names to IP addresses. Fast DNS resolution (under 20ms) is crucial for quick service connections.</p>
                    </div>
                    <div style="padding: 10px; background-color: white; border-radius: 6px; border-left: 3px solid #17a2b8;">
                        <h5 style="margin: 0 0 8px 0; color: #17a2b8;">🔌 Port Connectivity</h5>
                        <p style="margin: 0; font-size: 0.9em; color: #666;">Verifies that your network can establish a TCP connection to port 443 (HTTPS) on the M365 servers. This tests firewall and proxy configurations that might block access.</p>
                    </div>
                    <div style="padding: 10px; background-color: white; border-radius: 6px; border-left: 3px solid #ffc107;">
                        <h5 style="margin: 0 0 8px 0; color: #e68900;">🔒 HTTPS Response</h5>
                        <p style="margin: 0; font-size: 0.9em; color: #666;">Measures the time to receive an HTTP response from the M365 service. This includes SSL/TLS handshake time and indicates the overall responsiveness of the service endpoint.</p>
                    </div>
                </div>
                <div style="margin-top: 10px; padding: 10px; background-color: #e7f3ff; border-radius: 6px;">
                    <p style="margin: 0; font-size: 0.85em; color: #666; font-style: italic;">
                        <strong>💡 Pro Tip:</strong> The <strong>Total Latency</strong> column shows the combined time for all three tests, giving you the complete picture of how long it takes to establish a connection to each M365 service.
                    </p>
                </div>
            </div>
        </div>
"@

    # Add bandwidth results section if available
    if ($IncludeBandwidthTest -and $BandwidthResults.Count -gt 0) {
        $htmlContent += @"
        <div class="section">
            <h2>Bandwidth Test Results</h2>
            <div class="table-container">
                <table>
                    <thead>
                        <tr>
                            <th>Test Endpoint</th>
                            <th>Status</th>
                            <th>Download Speed</th>
                            <th>Data Downloaded</th>
                            <th>Duration</th>
                            <th>Requests</th>
                        </tr>
                    </thead>
                    <tbody>
"@

        foreach ($bandwidth in $BandwidthResults) {
            $statusClass = if ($bandwidth.Success) { 'status-success' } else { 'status-error' }
            $statusIcon = if ($bandwidth.Success) { '&#9989;' } else { '&#10060;' }
            $statusText = if ($bandwidth.Success) { 'Success' } else { 'Failed' }
            $downloadedKB = [math]::Round([double]$bandwidth.DownloadedBytes / 1KB, 2)

            $durationSec = [double]$bandwidth.DurationMs / 1000
            $durationDisplay = if ($durationSec -lt 1) {
                "$([math]::Round([double]$bandwidth.DurationMs, 0))ms"
            }
            elseif ($durationSec -lt 10) {
                "$([math]::Round($durationSec, 1))s"
            }
            else {
                "$([math]::Round($durationSec, 0))s"
            }

            $speed = [double]$bandwidth.SpeedMbps
            $speedPercentage = [math]::Round([math]::Min(($speed / 20) * 100, 100), 1)
            if ($speedPercentage -lt 5 -and $speed -gt 0) {
                $speedPercentage = 5
            }
            $speedPercentageText = $speedPercentage.ToString([System.Globalization.CultureInfo]::InvariantCulture)

            $speedColor = if ($speed -ge 10) { '#28a745' }
            elseif ($speed -ge 5) { '#17a2b8' }
            elseif ($speed -ge 2) { '#ffc107' }
            elseif ($speed -ge 1) { '#fd7e14' }
            else { '#dc3545' }

            $testNameText = ConvertTo-HtmlSafeText $bandwidth.TestName
            $testUrlText = ConvertTo-HtmlSafeText $bandwidth.TestUrl

            $htmlContent += @"
                        <tr>
                            <td><strong>$testNameText</strong><br><small style="color: #666;"><code>$testUrlText</code></small></td>
                            <td class="$statusClass">$statusIcon $statusText</td>
                            <td>
                                <div style="display: flex; align-items: center;">
                                    <strong style="margin-right: 10px;">$speed Mbps</strong>
                                    <div style="width: 100px; height: 20px; background-color: #e9ecef; border-radius: 10px; overflow: hidden;">
                                        <div style="width: $speedPercentageText%; height: 100%; background-color: $speedColor; border-radius: 10px; transition: width 0.3s ease;"></div>
                                    </div>
                                </div>
                            </td>
                            <td>$downloadedKB KB</td>
                            <td>$durationDisplay</td>
                            <td>$($bandwidth.RequestCount)</td>
                        </tr>
"@
        }

        $htmlContent += @"
                    </tbody>
                </table>
            </div>

            <!-- Bandwidth Speed Legend -->
            <div style="margin-top: 20px; padding: 15px; background-color: #f8f9fa; border-radius: 8px; border-left: 4px solid #0078d4;">
                <h4 style="margin: 0 0 15px 0; color: #0078d4;">Bandwidth Speed Legend</h4>
                <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 10px;">
                    <div style="display: flex; align-items: center;">
                        <div style="width: 20px; height: 12px; background-color: #28a745; border-radius: 6px; margin-right: 8px;"></div>
                        <span style="font-size: 0.9em;"><strong>Excellent (10+ Mbps)</strong></span>
                    </div>
                    <div style="display: flex; align-items: center;">
                        <div style="width: 20px; height: 12px; background-color: #17a2b8; border-radius: 6px; margin-right: 8px;"></div>
                        <span style="font-size: 0.9em;"><strong>Very Good (5-10 Mbps)</strong></span>
                    </div>
                    <div style="display: flex; align-items: center;">
                        <div style="width: 20px; height: 12px; background-color: #ffc107; border-radius: 6px; margin-right: 8px;"></div>
                        <span style="font-size: 0.9em;"><strong>Good (2-5 Mbps)</strong></span>
                    </div>
                    <div style="display: flex; align-items: center;">
                        <div style="width: 20px; height: 12px; background-color: #fd7e14; border-radius: 6px; margin-right: 8px;"></div>
                        <span style="font-size: 0.9em;"><strong>Fair (1-2 Mbps)</strong></span>
                    </div>
                    <div style="display: flex; align-items: center;">
                        <div style="width: 20px; height: 12px; background-color: #dc3545; border-radius: 6px; margin-right: 8px;"></div>
                        <span style="font-size: 0.9em;"><strong>Poor (&lt; 1 Mbps)</strong></span>
                    </div>
                </div>
            </div>
        </div>
"@
    }

    # Add authentication status if available
    if ($IncludeAuthentication -and $AuthenticationStatus -and $AuthenticationStatus.Count -gt 0) {
        $htmlContent += @"
        <div class="section">
            <h2>Authentication Status</h2>
            <div class="table-container">
                <table>
                    <thead>
                        <tr>
                            <th>Service</th>
                            <th>Status</th>
                        </tr>
                    </thead>
                    <tbody>
"@

        foreach ($auth in ($AuthenticationStatus.GetEnumerator() | Sort-Object -Property Key)) {
            $statusClass = if ($auth.Value) { 'status-success' } else { 'status-warning' }
            $statusIcon = if ($auth.Value) { '&#9989;' } else { '&#9888;' }
            $statusText = if ($auth.Value) { 'Connected' } else { 'Not Connected' }
            $authKeyText = ConvertTo-HtmlSafeText $auth.Key

            $htmlContent += @"
                        <tr>
                            <td>$authKeyText</td>
                            <td class="$statusClass">$statusIcon $statusText</td>
                        </tr>
"@
        }

        $htmlContent += @"
                    </tbody>
                </table>
            </div>
        </div>
"@
    }

    # Add recommendations section
    $htmlContent += @"
        <div class="section">
            <div class="recommendations">
                <h3>Recommendations</h3>
                <p>$(ConvertTo-HtmlSafeText $quality.Description)</p>
"@

    if ($Summary.FailedConnections -gt 0) {
        $htmlContent += @"
                <p><strong>Connection Issues Detected:</strong></p>
                <ul>
                    <li>Some connections failed. Check firewall settings and proxy configuration.</li>
                    <li>Verify DNS settings and ensure M365 URLs are not blocked.</li>
                </ul>
"@
    }

    if ($Summary.SuccessfulConnections -gt 0 -and $Summary.AverageLatency -gt 200) {
        $htmlContent += @"
                <p><strong>High Latency Detected:</strong></p>
                <ul>
                    <li>Consider optimizing network routing.</li>
                    <li>Check for network congestion or bandwidth limitations.</li>
                </ul>
"@
    }

    $htmlContent += @"
                <p><strong>General Recommendations:</strong></p>
                <ul>
                    <li>For detailed M365 network guidance, visit: <a href="https://aka.ms/m365networkconnectivity" target="_blank" rel="noopener noreferrer">Microsoft 365 Network Connectivity</a></li>
                    <li>Consider using Microsoft 365 connectivity test tool: <a href="https://connectivity.office.com" target="_blank" rel="noopener noreferrer">connectivity.office.com</a></li>
"@

    if (-not $IncludeAuthentication) {
        $htmlContent += @"
                    <li>Run with -IncludeAuthentication for enhanced testing including authenticated API calls.</li>
"@
    }

    $htmlContent += @"
                </ul>
            </div>
        </div>

        <div class="footer">
            <p>Generated by CIAOPS M365 Connection Test Tool v$($script:ScriptVersion) | $generatedText</p>
            <p>This report provides comprehensive network connectivity metrics for Microsoft 365 services.</p>
        </div>
    </div>

    <script>
        // Add some interactivity
        document.addEventListener('DOMContentLoaded', function() {
            // Add click-to-copy functionality for endpoints
            const endpoints = document.querySelectorAll('code');
            endpoints.forEach(code => {
                code.style.cursor = 'pointer';
                code.title = 'Click to copy';
                code.addEventListener('click', function() {
                    if (navigator.clipboard) {
                        const originalText = this.textContent;
                        navigator.clipboard.writeText(originalText).then(() => {
                            this.textContent = 'Copied!';
                            setTimeout(() => {
                                this.textContent = originalText;
                            }, 1000);
                        }).catch(() => {});
                    }
                });
            });
        });
    </script>
</body>
</html>
"@

    # UTF-8 without BOM works in all browsers and on all platforms
    [System.IO.File]::WriteAllText($OutputPath, $htmlContent, (New-Object System.Text.UTF8Encoding($false)))
}

#endregion

#region Authentication functions

function Test-ModuleAvailable {
    param(
        [Parameter(Mandatory)]
        [string]$Name
    )
    return [bool](Get-Module -Name $Name -ListAvailable -ErrorAction SilentlyContinue | Select-Object -First 1)
}

function Test-M365Authentication {
    <#
    .SYNOPSIS
        Tests authentication status for various M365 services using already loaded modules.
    #>
    param(
        [switch]$ShowDetails
    )

    $authStatus = @{
        EntraID             = $false
        ExchangeOnline      = $false
        SharePointOnline    = $false
        MicrosoftGraph      = $false
        Teams               = $false
        SecurityCompliance  = $false
    }

    try {
        # Microsoft Graph PowerShell (also indicates Microsoft Entra ID sign-in)
        if (Get-Command -Name 'Get-MgContext' -ErrorAction SilentlyContinue) {
            try {
                $context = Get-MgContext -ErrorAction SilentlyContinue
                if ($context -and $context.Account) {
                    $authStatus.MicrosoftGraph = $true
                    $authStatus.EntraID = $true
                    if ($ShowDetails) {
                        Write-Host "  [OK] Microsoft Graph: Connected as $($context.Account)" -ForegroundColor Green
                    }
                }
                elseif ($ShowDetails) {
                    Write-Host '  [--] Microsoft Graph: Not connected' -ForegroundColor Yellow
                }
            }
            catch {
                if ($ShowDetails) {
                    Write-Host '  [--] Microsoft Graph: Not connected' -ForegroundColor Yellow
                }
            }
        }
        elseif ($ShowDetails -and (Test-ModuleAvailable -Name 'Microsoft.Graph.Authentication')) {
            Write-Host '  [--] Microsoft Graph: Module installed but not connected in this session' -ForegroundColor Yellow
        }

        # Exchange Online and Security & Compliance sessions
        if (Get-Command -Name 'Get-ConnectionInformation' -ErrorAction SilentlyContinue) {
            try {
                $connections = @(Get-ConnectionInformation -ErrorAction SilentlyContinue)
                if (@($connections | Where-Object { $_.State -eq 'Connected' -and -not $_.IsEopSession }).Count -gt 0) {
                    $authStatus.ExchangeOnline = $true
                }
                if (@($connections | Where-Object { $_.State -eq 'Connected' -and $_.IsEopSession }).Count -gt 0) {
                    $authStatus.SecurityCompliance = $true
                }
            }
            catch {
                Write-Verbose "Unable to query Exchange Online connections: $($_.Exception.Message)"
            }
        }

        $sessions = @(Get-PSSession -ErrorAction SilentlyContinue)
        if (-not $authStatus.ExchangeOnline -and @($sessions | Where-Object { $_.ComputerName -like '*outlook.office365.com*' -and $_.State -eq 'Opened' }).Count -gt 0) {
            $authStatus.ExchangeOnline = $true
        }
        if (-not $authStatus.SecurityCompliance -and @($sessions | Where-Object { $_.ComputerName -like '*ps.compliance.protection.outlook.com*' -and $_.State -eq 'Opened' }).Count -gt 0) {
            $authStatus.SecurityCompliance = $true
        }

        if ($ShowDetails) {
            if ($authStatus.ExchangeOnline) { Write-Host '  [OK] Exchange Online: Connected' -ForegroundColor Green }
            else { Write-Host '  [--] Exchange Online: Not connected' -ForegroundColor Yellow }
            if ($authStatus.SecurityCompliance) { Write-Host '  [OK] Security & Compliance: Connected' -ForegroundColor Green }
        }

        # SharePoint Online (Microsoft.Online.SharePoint.PowerShell is Windows PowerShell only)
        if (Get-Command -Name 'Get-SPOTenant' -ErrorAction SilentlyContinue) {
            try {
                $spoTenant = Get-SPOTenant -ErrorAction SilentlyContinue
                if ($spoTenant) {
                    $authStatus.SharePointOnline = $true
                }
            }
            catch {
                Write-Verbose "SharePoint Online not connected: $($_.Exception.Message)"
            }
        }
        elseif (Get-Command -Name 'Get-PnPConnection' -ErrorAction SilentlyContinue) {
            try {
                $pnpConnection = Get-PnPConnection -ErrorAction SilentlyContinue
                if ($pnpConnection) {
                    $authStatus.SharePointOnline = $true
                }
            }
            catch {
                Write-Verbose "PnP not connected: $($_.Exception.Message)"
            }
        }
        if ($ShowDetails) {
            if ($authStatus.SharePointOnline) { Write-Host '  [OK] SharePoint Online: Connected' -ForegroundColor Green }
            else { Write-Host '  [--] SharePoint Online: Not connected' -ForegroundColor Yellow }
        }

        # Microsoft Teams
        if (Get-Command -Name 'Get-CsTenant' -ErrorAction SilentlyContinue) {
            try {
                $teamsTenant = Get-CsTenant -ErrorAction Stop
                if ($teamsTenant) {
                    $authStatus.Teams = $true
                }
            }
            catch {
                Write-Verbose "Microsoft Teams not connected: $($_.Exception.Message)"
            }
        }
        if ($ShowDetails) {
            if ($authStatus.Teams) { Write-Host '  [OK] Microsoft Teams: Connected' -ForegroundColor Green }
            else { Write-Host '  [--] Microsoft Teams: Not connected' -ForegroundColor Yellow }
        }
    }
    catch {
        Write-Warning "Error checking authentication status: $($_.Exception.Message)"
    }

    return $authStatus
}

function Connect-M365Service {
    [OutputType([hashtable])]
    <#
    .SYNOPSIS
        Connects to Microsoft 365 services interactively.
    #>
    [CmdletBinding()]
    param(
        [string[]]$Services = @('MicrosoftGraph', 'ExchangeOnline', 'SharePointOnline', 'Teams')
    )

    Write-Host "`n=== Microsoft 365 Authentication ===" -ForegroundColor Cyan
    Write-Host 'Connecting to M365 services for enhanced testing...' -ForegroundColor Yellow

    $connectionResults = @{}

    foreach ($service in $Services) {
        Write-Host "`nConnecting to $service..." -ForegroundColor White

        try {
            switch ($service) {
                'MicrosoftGraph' {
                    if (-not (Test-ModuleAvailable -Name 'Microsoft.Graph.Authentication')) {
                        Write-Host '  [!] Microsoft Graph PowerShell module not found' -ForegroundColor Yellow
                        Write-Host '  Install with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser' -ForegroundColor Gray
                        $connectionResults[$service] = $false
                        continue
                    }

                    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
                    Connect-MgGraph -Scopes 'User.Read' -NoWelcome -ErrorAction Stop | Out-Null
                    $context = Get-MgContext
                    Write-Host "  [OK] Connected to Microsoft Graph as $($context.Account)" -ForegroundColor Green
                    $connectionResults[$service] = $true
                }

                'ExchangeOnline' {
                    if (-not (Test-ModuleAvailable -Name 'ExchangeOnlineManagement')) {
                        Write-Host '  [!] Exchange Online PowerShell module not found' -ForegroundColor Yellow
                        Write-Host '  Install with: Install-Module ExchangeOnlineManagement -Scope CurrentUser' -ForegroundColor Gray
                        $connectionResults[$service] = $false
                        continue
                    }

                    Import-Module ExchangeOnlineManagement -ErrorAction Stop
                    Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
                    Write-Host '  [OK] Connected to Exchange Online' -ForegroundColor Green
                    $connectionResults[$service] = $true
                }

                'SharePointOnline' {
                    if (Test-ModuleAvailable -Name 'Microsoft.Online.SharePoint.PowerShell') {
                        Import-Module Microsoft.Online.SharePoint.PowerShell -ErrorAction Stop
                        $tenantName = Read-Host 'Enter your SharePoint tenant name (e.g., contoso for contoso.sharepoint.com)'
                        if ($tenantName) {
                            Connect-SPOService -Url "https://$tenantName-admin.sharepoint.com" -ErrorAction Stop
                            Write-Host '  [OK] Connected to SharePoint Online' -ForegroundColor Green
                            $connectionResults[$service] = $true
                        }
                        else {
                            Write-Host '  [X] Tenant name required for SharePoint Online' -ForegroundColor Red
                            $connectionResults[$service] = $false
                        }
                    }
                    elseif (Test-ModuleAvailable -Name 'PnP.PowerShell') {
                        Write-Host '  [!] PnP.PowerShell is installed. Connect first (for example Connect-PnPOnline -Interactive) and re-run.' -ForegroundColor Yellow
                        $connectionResults[$service] = $false
                    }
                    else {
                        Write-Host '  [!] SharePoint Online PowerShell module not found' -ForegroundColor Yellow
                        Write-Host '  Install with: Install-Module Microsoft.Online.SharePoint.PowerShell -Scope CurrentUser (Windows PowerShell) or Install-Module PnP.PowerShell -Scope CurrentUser' -ForegroundColor Gray
                        $connectionResults[$service] = $false
                    }
                }

                'Teams' {
                    if (-not (Test-ModuleAvailable -Name 'MicrosoftTeams')) {
                        Write-Host '  [!] Microsoft Teams PowerShell module not found' -ForegroundColor Yellow
                        Write-Host '  Install with: Install-Module MicrosoftTeams -Scope CurrentUser' -ForegroundColor Gray
                        $connectionResults[$service] = $false
                        continue
                    }

                    Import-Module MicrosoftTeams -ErrorAction Stop
                    Connect-MicrosoftTeams -ErrorAction Stop | Out-Null
                    Write-Host '  [OK] Connected to Microsoft Teams' -ForegroundColor Green
                    $connectionResults[$service] = $true
                }

                default {
                    Write-Host "  [X] Unknown service: $service" -ForegroundColor Red
                    $connectionResults[$service] = $false
                }
            }
        }
        catch {
            Write-Host "  [X] Failed to connect to ${service}: $($_.Exception.Message)" -ForegroundColor Red
            $connectionResults[$service] = $false
        }
    }

    $successfulConnections = @($connectionResults.Values | Where-Object { $_ -eq $true }).Count
    $totalAttempted = $connectionResults.Count

    Write-Host "`nAuthentication Summary:" -ForegroundColor Cyan
    Write-Host "Successfully connected to $successfulConnections of $totalAttempted services" -ForegroundColor White

    return $connectionResults
}

function Test-AuthenticatedEndpoint {
    <#
    .SYNOPSIS
        Tests authenticated endpoints using existing sessions.
    #>
    param(
        [string]$Service,
        [hashtable]$AuthStatus
    )

    $result = @{
        Service             = $Service
        AuthenticationTest  = $false
        AuthenticationTime  = 0
        AuthenticationError = $null
        UserInfo            = $null
    }

    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        switch ($Service) {
            'Microsoft Graph' {
                if ($AuthStatus.MicrosoftGraph -and (Get-Command -Name 'Get-MgUser' -ErrorAction SilentlyContinue)) {
                    $null = Get-MgUser -Top 1 -ErrorAction Stop
                    $result.AuthenticationTest = $true
                    $result.UserInfo = 'Graph API accessible'
                }
            }

            'Exchange Online' {
                if ($AuthStatus.ExchangeOnline -and (Get-Command -Name 'Get-EXOMailbox' -ErrorAction SilentlyContinue)) {
                    $null = Get-EXOMailbox -ResultSize 1 -ErrorAction Stop
                    $result.AuthenticationTest = $true
                    $result.UserInfo = 'Exchange Online accessible'
                }
                elseif ($AuthStatus.ExchangeOnline -and (Get-Command -Name 'Get-Mailbox' -ErrorAction SilentlyContinue)) {
                    $null = Get-Mailbox -ResultSize 1 -ErrorAction Stop
                    $result.AuthenticationTest = $true
                    $result.UserInfo = 'Exchange Online accessible'
                }
            }

            'SharePoint Online' {
                if ($AuthStatus.SharePointOnline -and (Get-Command -Name 'Get-SPOSite' -ErrorAction SilentlyContinue)) {
                    $null = Get-SPOSite -Limit 1 -ErrorAction Stop
                    $result.AuthenticationTest = $true
                    $result.UserInfo = 'SharePoint Online accessible'
                }
                elseif ($AuthStatus.SharePointOnline -and (Get-Command -Name 'Get-PnPTenantSite' -ErrorAction SilentlyContinue)) {
                    $null = Get-PnPTenantSite -ErrorAction Stop | Select-Object -First 1
                    $result.AuthenticationTest = $true
                    $result.UserInfo = 'SharePoint Online accessible'
                }
            }

            'Microsoft Teams' {
                if ($AuthStatus.Teams -and (Get-Command -Name 'Get-CsTenant' -ErrorAction SilentlyContinue)) {
                    $null = Get-CsTenant -ErrorAction Stop
                    $result.AuthenticationTest = $true
                    $result.UserInfo = 'Teams accessible'
                }
            }
        }
    }
    catch {
        $result.AuthenticationError = $_.Exception.Message
    }
    finally {
        $stopwatch.Stop()
        $result.AuthenticationTime = $stopwatch.ElapsedMilliseconds
    }

    return $result
}

#endregion

#region Main testing logic

# Dot-source guard: allows the functions to be loaded for testing without running the tests
if ($MyInvocation.InvocationName -ne '.') {
    Enable-ModernTlsProtocol

    $Summary = @{
        ScriptVersion        = $script:ScriptVersion
        TestStart            = Get-Date
        TestEnd              = $null
        TotalEndpoints       = 0
        SuccessfulConnections = 0
        FailedConnections    = 0
        AverageLatency       = 0
        MaxLatency           = 0
        MinLatency           = 0
        WorkstationPublicIP  = 'Unknown'
        WorkstationIPSource  = 'N/A'
        ConnectionQuality    = 'N/A'
    }
    $TestResults = [System.Collections.Generic.List[object]]::new()
    $BandwidthResults = [System.Collections.Generic.List[object]]::new()
    $OutputFiles = [System.Collections.Generic.List[string]]::new()
    $AuthenticationStatus = @{}

    if ($DetailedLogging) {
        $script:LogPath = Join-Path (Get-TempDirectoryPath) "m365-connection-test-$(Get-Date -Format 'yyyy-MM-dd_HH-mm-ss').log"
        try {
            Start-Transcript -Path $script:LogPath -Append -ErrorAction Stop | Out-Null
            $script:TranscriptStarted = $true
            Write-Host "Detailed logging enabled. Log file: $($script:LogPath)" -ForegroundColor Green
        }
        catch {
            Write-Warning "Unable to start transcript logging: $($_.Exception.Message)"
        }
    }

    try {
        # Handle ShowUploadStats independently when no upload/test is requested
        if ($ShowUploadStats -and -not $UploadResults) {
            Write-Host "`n=== Upload Information ===" -ForegroundColor Cyan
            Write-Host 'Uploads are unlimited. Results are only uploaded when -UploadResults is specified.' -ForegroundColor Green
            Write-Host 'By default, -UploadResults uploads to CIAOPS secure Azure Blob Storage.' -ForegroundColor Green
            Write-Host 'Optional overrides: -UploadSasUrl or -UploadSasUrlEnvironmentVariable.' -ForegroundColor Green
            Write-Host "`nTo upload results, use: .\test-m365-connect-speed.ps1 -UploadResults" -ForegroundColor Cyan
            return $null
        }

        if ($UploadResults) {
            try {
                $script:ResolvedUploadSasUrl = Assert-M365UploadSasUrl -UploadSasUrl $UploadSasUrl -UploadSasUrlEnvironmentVariable $UploadSasUrlEnvironmentVariable -DefaultSasUrl $AzureUploadConfig.SasUrl
            }
            catch {
                $safeMessage = ConvertTo-SafeUploadErrorMessage -Message $_.Exception.Message
                Write-Host $safeMessage -ForegroundColor Red
                throw $safeMessage
            }
        }

        Write-Host "`n=== Microsoft 365 Connection Speed Test (v$($script:ScriptVersion)) ===" -ForegroundColor Cyan
        Write-Host "Test started: $(Format-LocalDateTime -DateTime $Summary.TestStart)" -ForegroundColor Green

        if ($UploadResults) {
            Write-Host "`nSECURE UPLOAD ENABLED" -ForegroundColor Green
            Write-Host 'Your test results will be securely uploaded to CIAOPS Azure Blob Storage' -ForegroundColor White
            Write-Host 'for analysis and to help improve M365 connectivity recommendations.' -ForegroundColor White
            Write-Host "Upload destination: $(ConvertTo-RedactedUploadUrl -Url $script:ResolvedUploadSasUrl)" -ForegroundColor Gray
        }
        else {
            Write-Host "`nTIP: Use -UploadResults to securely share your results with CIAOPS. Nothing is uploaded without it." -ForegroundColor Cyan
        }

        # Public IP
        Write-Host "`n=== Workstation Information ===" -ForegroundColor Cyan
        Write-Host 'Detecting public IP address...' -ForegroundColor Yellow
        $publicIPResult = Get-PublicIPAddress -TimeoutSeconds $TimeoutSeconds
        if ($publicIPResult.Success) {
            Write-Host "Public IP Address: $($publicIPResult.IPAddress) (Source: $($publicIPResult.Source))" -ForegroundColor Green
            $Summary.WorkstationPublicIP = $publicIPResult.IPAddress
            $Summary.WorkstationIPSource = $publicIPResult.Source
        }
        else {
            Write-Host "Unable to determine public IP: $($publicIPResult.Error)" -ForegroundColor Yellow
        }

        # Authentication
        if ($IncludeAuthentication -and -not $SkipAuthenticationCheck) {
            Write-Host "`n=== Authentication Check ===" -ForegroundColor Cyan
            Write-Host 'Checking existing authentication status...' -ForegroundColor Yellow

            $AuthenticationStatus = Test-M365Authentication -ShowDetails

            $unauthenticatedServices = @()
            if (-not $AuthenticationStatus.MicrosoftGraph) { $unauthenticatedServices += 'MicrosoftGraph' }
            if (-not $AuthenticationStatus.ExchangeOnline) { $unauthenticatedServices += 'ExchangeOnline' }
            if (-not $AuthenticationStatus.SharePointOnline) { $unauthenticatedServices += 'SharePointOnline' }
            if (-not $AuthenticationStatus.Teams) { $unauthenticatedServices += 'Teams' }

            if ($unauthenticatedServices.Count -gt 0) {
                if ($NoPrompt) {
                    Write-Host 'Not all services are authenticated. -NoPrompt specified, so no sign-in will be attempted.' -ForegroundColor Gray
                }
                else {
                    Write-Host "`nSome services require authentication for enhanced testing." -ForegroundColor Yellow
                    $response = Read-Host 'Would you like to authenticate to M365 services? (Y/N)'

                    if ($response -match '^[Yy]') {
                        $connectionResults = Connect-M365Service -Services $unauthenticatedServices
                        foreach ($service in @($connectionResults.Keys)) {
                            switch ($service) {
                                'MicrosoftGraph' {
                                    $AuthenticationStatus.MicrosoftGraph = [bool]$connectionResults[$service]
                                    $AuthenticationStatus.EntraID = [bool]$connectionResults[$service]
                                }
                                'ExchangeOnline' { $AuthenticationStatus.ExchangeOnline = [bool]$connectionResults[$service] }
                                'SharePointOnline' { $AuthenticationStatus.SharePointOnline = [bool]$connectionResults[$service] }
                                'Teams' { $AuthenticationStatus.Teams = [bool]$connectionResults[$service] }
                            }
                        }
                    }
                    else {
                        Write-Host 'Proceeding with network connectivity tests only...' -ForegroundColor Gray
                    }
                }
            }
            else {
                Write-Host 'All services are already authenticated.' -ForegroundColor Green
            }
        }
        elseif ($IncludeAuthentication) {
            $AuthenticationStatus = @{}
        }

        # Endpoint tests
        Write-Host "`n=== Network Connectivity Testing ===" -ForegroundColor Cyan
        Write-Host "Testing $($M365Endpoints.Count) M365 service endpoints..." -ForegroundColor Yellow

        $currentEndpoint = 0
        $Summary.TotalEndpoints = $M365Endpoints.Count

        foreach ($endpoint in $M365Endpoints) {
            $currentEndpoint++
            $service = $endpoint.Service
            $percentComplete = [math]::Round(($currentEndpoint / $Summary.TotalEndpoints) * 100, 0)

            Write-TestProgress -Activity 'Testing M365 Services' -Status "Testing $service ($currentEndpoint of $($Summary.TotalEndpoints))" -PercentComplete $percentComplete

            Write-Host "`nTesting: $service" -ForegroundColor White
            Write-Host "Endpoint: $($endpoint.Primary)" -ForegroundColor Gray

            $result = [ordered]@{
                Service            = $service
                Endpoint           = $endpoint.Primary
                Description        = $endpoint.Description
                DNSResolution      = $null
                PortConnectivity   = $null
                HTTPSResponse      = $null
                AuthenticationTest = $null
                OverallSuccess     = $false
                TotalLatency       = 0
            }

            # DNS
            Write-Host '  -> DNS Resolution...' -NoNewline
            $dnsTest = Test-DNSResolution -Hostname $endpoint.Primary -TimeoutMilliseconds ($TimeoutSeconds * 1000)
            $result.DNSResolution = $dnsTest
            if ($dnsTest.Success) {
                Write-Host " OK $($dnsTest.ResolutionTime)ms" -ForegroundColor Green
                $result.TotalLatency += $dnsTest.ResolutionTime
            }
            else {
                Write-Host " FAILED: $($dnsTest.Error)" -ForegroundColor Red
            }

            # Port
            Write-Host "  -> Port $($endpoint.Port) connectivity..." -NoNewline
            $portTest = Test-PortConnectivity -Hostname $endpoint.Primary -Port $endpoint.Port -TimeoutSeconds $TimeoutSeconds
            $result.PortConnectivity = $portTest
            if ($portTest.Success) {
                Write-Host " OK $($portTest.ConnectionTime)ms" -ForegroundColor Green
                $result.TotalLatency += $portTest.ConnectionTime
            }
            else {
                Write-Host " FAILED: $($portTest.Error)" -ForegroundColor Red
            }

            # HTTPS
            if ($endpoint.Protocol -eq 'HTTPS' -and $dnsTest.Success -and $portTest.Success) {
                Write-Host '  -> HTTPS response...' -NoNewline
                $httpsTest = Test-HTTPSConnection -Url "https://$($endpoint.Primary)" -TimeoutSeconds $TimeoutSeconds
                $result.HTTPSResponse = $httpsTest

                if ($httpsTest.Success) {
                    Write-Host " OK $($httpsTest.ResponseTime)ms (Status: $($httpsTest.StatusCode))" -ForegroundColor Green
                    $result.TotalLatency += $httpsTest.ResponseTime
                    $result.OverallSuccess = $true
                    $Summary.SuccessfulConnections++
                }
                else {
                    Write-Host " FAILED: $($httpsTest.Error)" -ForegroundColor Red
                    $Summary.FailedConnections++
                }
            }
            else {
                $Summary.FailedConnections++
            }

            # Authentication test
            if ($IncludeAuthentication -and $result.OverallSuccess) {
                Write-Host '  -> Authentication test...' -NoNewline
                $authTest = Test-AuthenticatedEndpoint -Service $service -AuthStatus $AuthenticationStatus
                $result.AuthenticationTest = $authTest

                if ($authTest.AuthenticationTest) {
                    Write-Host " OK $($authTest.AuthenticationTime)ms ($($authTest.UserInfo))" -ForegroundColor Green
                }
                elseif ($authTest.AuthenticationError) {
                    Write-Host " Auth failed: $($authTest.AuthenticationError)" -ForegroundColor Yellow
                }
                else {
                    Write-Host ' - Not authenticated' -ForegroundColor Gray
                }
            }

            if ($result.OverallSuccess) {
                if ($Summary.SuccessfulConnections -eq 1 -or $result.TotalLatency -gt $Summary.MaxLatency) {
                    $Summary.MaxLatency = $result.TotalLatency
                }
                if ($Summary.SuccessfulConnections -eq 1 -or $result.TotalLatency -lt $Summary.MinLatency) {
                    $Summary.MinLatency = $result.TotalLatency
                }
            }

            $TestResults.Add([PSCustomObject]$result)
        }
        Write-Progress -Activity 'Testing M365 Services' -Completed

        # Bandwidth
        if ($IncludeBandwidthTest) {
            Write-Host "`n=== Bandwidth Testing ===" -ForegroundColor Cyan

            foreach ($testName in $BandwidthTestEndpoints.Keys) {
                $testUrl = $BandwidthTestEndpoints[$testName]
                Write-Host "`nTesting bandwidth via: $testName" -ForegroundColor White

                $bandwidthResult = Test-BandwidthSpeed -TestUrl $testUrl -DurationSeconds $TestDuration -TimeoutSeconds ([math]::Max($TimeoutSeconds, 30))

                $BandwidthResults.Add([PSCustomObject][ordered]@{
                    TestName        = $testName
                    TestUrl         = $testUrl
                    Success         = $bandwidthResult.Success
                    SpeedMbps       = $bandwidthResult.SpeedMbps
                    DownloadedBytes = $bandwidthResult.DownloadedBytes
                    DurationMs      = $bandwidthResult.DurationMs
                    RequestCount    = $bandwidthResult.RequestCount
                    Error           = $bandwidthResult.Error
                })

                if ($bandwidthResult.Success) {
                    Write-Host "  -> Download Speed: $($bandwidthResult.SpeedMbps) Mbps" -ForegroundColor Green
                    Write-Host "  -> Downloaded: $([math]::Round($bandwidthResult.DownloadedBytes / 1KB, 2)) KB in $([math]::Round($bandwidthResult.DurationMs / 1000, 1)) seconds of transfer time ($($bandwidthResult.RequestCount) requests)" -ForegroundColor Green
                }
                else {
                    Write-Host "  -> Bandwidth test failed: $($bandwidthResult.Error)" -ForegroundColor Red
                }
            }
            Write-Progress -Activity 'Bandwidth Testing' -Completed
        }

        # Summary statistics
        $Summary.TestEnd = Get-Date
        if ($Summary.SuccessfulConnections -gt 0) {
            $successfulLatencies = @($TestResults | Where-Object { $_.OverallSuccess } | ForEach-Object { $_.TotalLatency })
            $Summary.AverageLatency = [math]::Round(($successfulLatencies | Measure-Object -Average).Average, 0)
        }
        $quality = Get-ConnectionQuality -AverageLatency ([double]$Summary.AverageLatency) -SuccessfulConnections ([int]$Summary.SuccessfulConnections)
        $Summary.ConnectionQuality = $quality.Rating

        Write-Host "`n=== Test Summary ===" -ForegroundColor Cyan
        Write-Host "Test Duration: $([math]::Round((New-TimeSpan -Start $Summary.TestStart -End $Summary.TestEnd).TotalSeconds, 1)) seconds" -ForegroundColor White
        Write-Host "Test completed: $(Format-LocalDateTime -DateTime $Summary.TestEnd)" -ForegroundColor White
        Write-Host "Total Endpoints Tested: $($Summary.TotalEndpoints)" -ForegroundColor White
        Write-Host "Successful Connections: $($Summary.SuccessfulConnections)" -ForegroundColor Green
        Write-Host "Failed Connections: $($Summary.FailedConnections)" -ForegroundColor $(if ($Summary.FailedConnections -gt 0) { 'Red' } else { 'Green' })

        if ($Summary.SuccessfulConnections -gt 0) {
            Write-Host "Average Latency: $($Summary.AverageLatency)ms" -ForegroundColor White
            Write-Host "Min Latency: $($Summary.MinLatency)ms" -ForegroundColor White
            Write-Host "Max Latency: $($Summary.MaxLatency)ms" -ForegroundColor White
            Write-Host "Connection Quality: $($quality.Rating)" -ForegroundColor $quality.Color
            Write-Host "  $($quality.Description)" -ForegroundColor Gray
        }

        $resultsArray = @($TestResults.ToArray())
        $bandwidthArray = @($BandwidthResults.ToArray())

        # Output
        switch ($OutputFormat) {
            'CSV' {
                $csvPath = Resolve-OutputFilePath -Path $OutputPath -DefaultFileName 'M365-Connection-Test.csv'
                $csvData = foreach ($item in $resultsArray) {
                    [PSCustomObject][ordered]@{
                        Service             = $item.Service
                        Endpoint            = $item.Endpoint
                        Description         = $item.Description
                        OverallSuccess      = $item.OverallSuccess
                        TotalLatency        = $item.TotalLatency
                        DNSSuccess          = $(if ($item.DNSResolution) { $item.DNSResolution.Success } else { $null })
                        DNSTime             = $(if ($item.DNSResolution) { $item.DNSResolution.ResolutionTime } else { $null })
                        PortSuccess         = $(if ($item.PortConnectivity) { $item.PortConnectivity.Success } else { $null })
                        PortTime            = $(if ($item.PortConnectivity) { $item.PortConnectivity.ConnectionTime } else { $null })
                        HTTPSSuccess        = $(if ($item.HTTPSResponse) { $item.HTTPSResponse.Success } else { $null })
                        HTTPSTime           = $(if ($item.HTTPSResponse) { $item.HTTPSResponse.ResponseTime } else { $null })
                        HTTPSStatus         = $(if ($item.HTTPSResponse) { $item.HTTPSResponse.StatusCode } else { $null })
                        AuthSuccess         = $(if ($item.AuthenticationTest) { $item.AuthenticationTest.AuthenticationTest } else { $null })
                        AuthTime            = $(if ($item.AuthenticationTest) { $item.AuthenticationTest.AuthenticationTime } else { $null })
                        AuthInfo            = $(if ($item.AuthenticationTest) { $item.AuthenticationTest.UserInfo } else { $null })
                        WorkstationPublicIP = $Summary.WorkstationPublicIP
                    }
                }
                @($csvData) | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding UTF8
                $OutputFiles.Add($csvPath)
                Write-Host "`nResults exported to: $csvPath" -ForegroundColor Green

                if ($IncludeBandwidthTest -and $bandwidthArray.Count -gt 0) {
                    $directory = Split-Path -Path $csvPath -Parent
                    $bandwidthPath = Join-Path $directory ([System.IO.Path]::GetFileNameWithoutExtension($csvPath) + '-Bandwidth.csv')
                    $bandwidthArray | Select-Object TestName, TestUrl, Success, SpeedMbps, DownloadedBytes, DurationMs, RequestCount, Error |
                        Export-Csv -LiteralPath $bandwidthPath -NoTypeInformation -Encoding UTF8
                    $OutputFiles.Add($bandwidthPath)
                    Write-Host "Bandwidth results exported to: $bandwidthPath" -ForegroundColor Green
                }
            }

            'JSON' {
                $jsonPath = Resolve-OutputFilePath -Path $OutputPath -DefaultFileName 'M365-Connection-Test.json'
                $jsonData = [ordered]@{
                    Summary = [ordered]@{
                        ScriptVersion         = $Summary.ScriptVersion
                        TestStart             = $Summary.TestStart.ToString('o')
                        TestEnd               = $(if ($Summary.TestEnd) { $Summary.TestEnd.ToString('o') } else { $null })
                        TotalEndpoints        = $Summary.TotalEndpoints
                        SuccessfulConnections = $Summary.SuccessfulConnections
                        FailedConnections     = $Summary.FailedConnections
                        AverageLatency        = $Summary.AverageLatency
                        MaxLatency            = $Summary.MaxLatency
                        MinLatency            = $Summary.MinLatency
                        ConnectionQuality     = $Summary.ConnectionQuality
                        WorkstationPublicIP   = $Summary.WorkstationPublicIP
                    }
                    TestResults          = $resultsArray
                    BandwidthResults     = $(if ($IncludeBandwidthTest) { $bandwidthArray } else { @() })
                    AuthenticationStatus = $(if ($IncludeAuthentication) { $AuthenticationStatus } else { $null })
                }
                $json = $jsonData | ConvertTo-Json -Depth 10
                [System.IO.File]::WriteAllText($jsonPath, $json, (New-Object System.Text.UTF8Encoding($false)))
                $OutputFiles.Add($jsonPath)
                Write-Host "`nResults exported to: $jsonPath" -ForegroundColor Green
            }

            'HTML' {
                $htmlPath = Resolve-OutputFilePath -Path $OutputPath -DefaultFileName 'M365-Connection-Test.html'
                Export-M365HtmlReport -TestResults $resultsArray -BandwidthResults $bandwidthArray -Summary $Summary -AuthenticationStatus $AuthenticationStatus -OutputPath $htmlPath -IncludeBandwidthTest ([bool]$IncludeBandwidthTest) -IncludeAuthentication ([bool]$IncludeAuthentication)
                $OutputFiles.Add($htmlPath)
                Write-Host "`nHTML report exported to: $htmlPath" -ForegroundColor Green

                if (-not $NoBrowser) {
                    $null = Open-ReportInBrowser -Path $htmlPath
                }
            }

            default {
                # Console output already displayed
            }
        }

        # Recommendations
        Write-Host "`n=== Recommendations ===" -ForegroundColor Cyan
        if ($Summary.FailedConnections -gt 0) {
            Write-Host '- Some connections failed. Check firewall settings and proxy configuration.' -ForegroundColor Yellow
            Write-Host '- Verify DNS settings and ensure M365 URLs are not blocked.' -ForegroundColor Yellow
        }
        if ($Summary.SuccessfulConnections -gt 0 -and $Summary.AverageLatency -gt 200) {
            Write-Host '- High latency detected. Consider optimizing network routing.' -ForegroundColor Yellow
            Write-Host '- Check for network congestion or bandwidth limitations.' -ForegroundColor Yellow
        }
        if ($IncludeAuthentication) {
            $authenticatedServices = @($AuthenticationStatus.GetEnumerator() | Where-Object { $_.Value -eq $true }).Count
            if ($authenticatedServices -lt $AuthenticationStatus.Count) {
                Write-Host '- Some services were not authenticated. Connect to them first, or install missing modules:' -ForegroundColor Yellow
                Write-Host '  - Microsoft.Graph.Authentication: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser' -ForegroundColor Gray
                Write-Host '  - ExchangeOnlineManagement: Install-Module ExchangeOnlineManagement -Scope CurrentUser' -ForegroundColor Gray
                Write-Host '  - MicrosoftTeams: Install-Module MicrosoftTeams -Scope CurrentUser' -ForegroundColor Gray
            }
        }
        else {
            Write-Host '- Run with -IncludeAuthentication for enhanced testing including authenticated API calls.' -ForegroundColor Cyan
        }
        Write-Host '- For detailed M365 network guidance, visit: https://aka.ms/m365networkconnectivity' -ForegroundColor Cyan
        Write-Host '- Consider using Microsoft 365 connectivity test tool: https://connectivity.office.com' -ForegroundColor Cyan

        # Upload only when explicitly requested
        $uploadInfo = $null
        if ($UploadResults) {
            Write-Host "`n=== Uploading Results to CIAOPS ===" -ForegroundColor Cyan
            if ($ShowUploadStats) {
                Write-Host 'Uploads are unlimited - no restrictions.' -ForegroundColor Green
            }

            $uploadPath = $null
            if ($OutputFiles.Count -gt 0 -and (Test-Path -LiteralPath $OutputFiles[0] -PathType Leaf)) {
                $uploadPath = $OutputFiles[0]
            }
            else {
                $uploadPath = Join-Path (Get-TempDirectoryPath) "m365-connection-test-$(Get-Date -Format 'yyyy-MM-dd_HH-mm-ss').html"
                Write-Host 'Generating HTML report for upload...' -ForegroundColor Yellow
                Export-M365HtmlReport -TestResults $resultsArray -BandwidthResults $bandwidthArray -Summary $Summary -AuthenticationStatus $AuthenticationStatus -OutputPath $uploadPath -IncludeBandwidthTest ([bool]$IncludeBandwidthTest) -IncludeAuthentication ([bool]$IncludeAuthentication)
            }

            $uploadInfo = Send-AzureBlobFile -FilePath $uploadPath -SasUrl $script:ResolvedUploadSasUrl
            if ($uploadInfo.Success) {
                Write-Host "`nResults uploaded successfully to CIAOPS!" -ForegroundColor Green
                Write-Host 'Your test results have been securely uploaded to CIAOPS for analysis.' -ForegroundColor Green
            }
            else {
                Write-Host "`nUpload failed: $($uploadInfo.Error)" -ForegroundColor Red
                Write-Host 'Please check your network connectivity and try again.' -ForegroundColor Yellow
                Write-Host 'If the problem persists, contact: support@ciaops.com' -ForegroundColor Yellow
            }
        }

        Write-Host "`nTest completed." -ForegroundColor Green

        if ($PassThru) {
            return [PSCustomObject][ordered]@{
                Summary              = [PSCustomObject]$Summary
                Results              = $resultsArray
                BandwidthResults     = $bandwidthArray
                AuthenticationStatus = $AuthenticationStatus
                OutputFiles          = @($OutputFiles.ToArray())
                Upload               = $uploadInfo
            }
        }
        return $null
    }
    finally {
        if ($script:TranscriptStarted) {
            try { Stop-Transcript | Out-Null } catch { Write-Verbose 'Unable to stop transcript.' }
            $script:TranscriptStarted = $false
            Write-Host "`nDetailed log saved to: $($script:LogPath)" -ForegroundColor Green
        }
    }

#endregion

}
