<#
.SYNOPSIS
    Report, and optionally remove, delegated permissions (OAuth2 permission grants) of Microsoft Entra ID enterprise applications.

.DESCRIPTION
    Lists the delegated permissions (OAuth2 permission grants) that client applications (enterprise
    applications / service principals) hold in the tenant, for admin consent (AllPrincipals) and
    user consent (Principal). By default the script only reports and changes nothing.

    With -Remove it deletes the matching grants. When -Scope is also given, only the named scopes
    are removed: the grant is updated (PATCH) to keep its other scopes, and deleted only when no
    scope would remain. Every change is guarded by ShouldProcess, so -WhatIf shows what would
    change and -Confirm asks before each change. -Remove needs an explicit target (-DisplayName,
    -AppId, -ServicePrincipalId, -GrantId, a selection made with -UseGridView, or -All), so a
    mistyped command cannot remove every grant in the tenant. Grants that no longer exist are
    reported as AlreadyRemoved, so running -Remove again makes no further changes.

    The retired AzureAD module used by v1.0 is replaced by Microsoft Graph REST calls through
    Invoke-MgGraphRequest (Microsoft.Graph.Authentication module):
      GET    /v1.0/servicePrincipals
      GET    /v1.0/servicePrincipals/{id}/oauth2PermissionGrants
      GET    /v1.0/oauth2PermissionGrants/{id}
      DELETE /v1.0/oauth2PermissionGrants/{id}
      PATCH  /v1.0/oauth2PermissionGrants/{id}
    Every list call follows @odata.nextLink, so tenants with more than one page of results are
    read completely. Some permissions (for example Application.Read.All) can read the grants of
    a service principal but not /v1.0/oauth2PermissionGrants or /v1.0/oauth2PermissionGrants/{id}.
    When those calls return HTTP 403, the script falls back to reading the grants of every
    service principal, so reporting still works with Application.Read.All. Application permissions (app role assignments) are not handled, matching v1.0.

    The mandatory Out-GridView selection of v1.0 is replaced by parameters, so the script runs on
    Linux, macOS, PowerShell 7 and in scheduled or headless sessions. -UseGridView restores the
    interactive selection on Windows PowerShell, where Out-GridView is available.

    Sessions: an existing Microsoft Graph session is reused and left connected. The script connects
    only when no session exists, and disconnects only a session it opened itself (unless
    -KeepConnected is used).

    One result object per grant is written to the pipeline (or to a CSV file with -CsvPath).
    Progress and summary messages use the information stream; hide them with
    -InformationAction SilentlyContinue.

.PARAMETER DisplayName
    One or more enterprise application display names (the client application). Wildcards (* and ?)
    are supported. Case-insensitive.

.PARAMETER AppId
    One or more application (client) IDs of the enterprise applications.

.PARAMETER ServicePrincipalId
    One or more object IDs of the enterprise applications (service principals).

.PARAMETER GrantId
    One or more OAuth2 permission grant IDs, as shown in the GrantId column of the report.

.PARAMETER Scope
    One or more delegated permission scopes, for example Mail.Read. Without -Remove, only grants
    that contain at least one of these scopes are reported. With -Remove, only these scopes are
    removed from each matching grant; the other scopes of the grant are kept.

.PARAMETER ConsentType
    All (default), Admin (admin consent, consentType AllPrincipals) or User (user consent,
    consentType Principal).

.PARAMETER UserPrincipalName
    One or more users. Only user consent grants for these users are included.

.PARAMETER PrincipalId
    One or more user object IDs. Only user consent grants for these users are included.

.PARAMETER ResourceId
    One or more object IDs of resource service principals (the API), for example the Microsoft
    Graph service principal. Only grants for these resources are included.

.PARAMETER Remove
    Remove the matching grants (or the scopes named with -Scope). Requires a target:
    -DisplayName, -AppId, -ServicePrincipalId, -GrantId, -UseGridView, or -All.

.PARAMETER All
    Allow -Remove to act on every grant that matches the other filters, including every grant in
    the tenant when no filter is given. Without -Remove, all grants are reported anyway.

.PARAMETER UseGridView
    Show the matching grants in Out-GridView and act only on the selected rows (report the
    selection, or remove it with -Remove). Requires Windows PowerShell with Out-GridView.
    Cancelling the grid selects nothing and changes nothing.

.PARAMETER CsvPath
    Write the result objects to this CSV file (UTF-8). The parent directory must already exist.
    The file is not written when -WhatIf is used.

.PARAMETER NoConnect
    Never sign in. Use only an existing Microsoft Graph session and stop with exit code 1 if
    there is none.

.PARAMETER KeepConnected
    Leave a Microsoft Graph session that this script opened connected when it finishes.

.EXAMPLE
    .\graph-adappperm-del.ps1
    Reports every delegated permission grant in the tenant. Nothing is changed.

.EXAMPLE
    .\graph-adappperm-del.ps1 -DisplayName 'Contoso App' -ConsentType Admin
    Reports the admin-consented delegated permissions of Contoso App.

.EXAMPLE
    .\graph-adappperm-del.ps1 -AppId 11111111-2222-3333-4444-555555555555 -Remove -WhatIf
    Shows which grants of the application would be deleted. Nothing is changed.

.EXAMPLE
    .\graph-adappperm-del.ps1 -DisplayName 'Contoso App' -Scope Mail.Read -Remove -Confirm:$false
    Removes only the Mail.Read scope from the grants of Contoso App, without prompting. Grants
    that contain only Mail.Read are deleted.

.EXAMPLE
    .\graph-adappperm-del.ps1 -GrantId 'abc123' -Remove
    Deletes one grant, asking for confirmation first.

.EXAMPLE
    .\graph-adappperm-del.ps1 -UseGridView -Remove
    Shows the grants in a grid (Windows PowerShell) and deletes the selected grants after confirmation.

.EXAMPLE
    .\graph-adappperm-del.ps1 -ConsentType User -UserPrincipalName user@contoso.com -CsvPath .\grants.csv
    Reports the user consent grants of one user and writes them to a CSV file.

.OUTPUTS
    PSCustomObject with ClientDisplayName, ClientAppId, ClientId, GrantId, ConsentType,
    PrincipalId, PrincipalUserPrincipalName, ResourceId, ResourceDisplayName, Scope,
    ScopesToRemove, RemainingScope, Action and Status.

    Status values:
      Present            - the grant exists (report mode)
      Selected           - the grant was selected with -UseGridView (report mode)
      WouldRemove        - -Remove -WhatIf would delete the grant
      WouldUpdate        - -Remove -Scope -WhatIf would remove some scopes and keep the rest
      Removed            - the grant was deleted and the read-back returned 404
      Updated            - the named scopes were removed and the read-back confirmed the remaining scopes
      Declined           - the confirmation prompt was declined; nothing was changed
      AlreadyRemoved     - the grant no longer exists (HTTP 404, or HTTP 400 for an invalid
                           grant ID); nothing to do
      VerificationFailed - the change was sent but the read-back did not confirm it
      Failed             - the Graph read, delete, update or read-back failed

.NOTES
    Author: CIAOPS
    Version: 2.0
    Requires: PowerShell 5.1 or PowerShell 7+, Microsoft.Graph.Authentication.
    Permissions: Microsoft Graph DelegatedPermissionGrant.Read.All (or Directory.Read.All) to
    report, and DelegatedPermissionGrant.ReadWrite.All to remove grants. Reading service
    principals needs Application.Read.All or Directory.Read.All. Resolving user consent
    principals to user principal names needs User.Read.All; without it the principal ID is shown.

.LINK
    https://github.com/directorcia/Office365/wiki/Delete-Enterprise-Application-Delegated-Permissions

.LINK
    https://github.com/directorcia/Office365/blob/master/graph-adappperm-del.ps1

.LINK
    https://learn.microsoft.com/en-us/graph/api/resources/oauth2permissiongrant
#>

#Requires -Version 5.1
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [ValidateNotNullOrEmpty()]
    [string[]]$DisplayName,

    [ValidateNotNullOrEmpty()]
    [string[]]$AppId,

    [ValidateNotNullOrEmpty()]
    [string[]]$ServicePrincipalId,

    [ValidateNotNullOrEmpty()]
    [string[]]$GrantId,

    [ValidateNotNullOrEmpty()]
    [string[]]$Scope,

    [ValidateSet('All', 'Admin', 'User')]
    [string]$ConsentType = 'All',

    [ValidateNotNullOrEmpty()]
    [string[]]$UserPrincipalName,

    [ValidateNotNullOrEmpty()]
    [string[]]$PrincipalId,

    [ValidateNotNullOrEmpty()]
    [string[]]$ResourceId,

    [switch]$Remove,

    [switch]$All,

    [switch]$UseGridView,

    [ValidateNotNullOrEmpty()]
    [string]$CsvPath,

    [switch]$NoConnect,

    [switch]$KeepConnected
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:ScriptVersion = '2.0'
$script:GraphConnectedByScript = $false
$script:GraphRoot = 'https://graph.microsoft.com/v1.0'
$script:ServicePrincipalCache = @{}
$script:UserCache = @{}
$script:UserLookupWarned = $false

#region Helpers

function Get-SafeProperty {
    # StrictMode-safe, case-insensitive property read for objects and dictionaries.
    param([object]$InputObject, [Parameter(Mandatory)][string]$Name, [object]$Default = $null)
    if ($null -eq $InputObject) { return $Default }
    if ($InputObject -is [System.Collections.IDictionary]) {
        foreach ($key in @($InputObject.Keys)) {
            if ([string]$key -ieq $Name) {
                if ($null -eq $InputObject[$key]) { return $Default }
                return $InputObject[$key]
            }
        }
        return $Default
    }
    foreach ($property in $InputObject.PSObject.Properties) {
        if ($property.Name -ieq $Name) {
            if ($null -eq $property.Value) { return $Default }
            return $property.Value
        }
    }
    return $Default
}

function Write-InfoMessage {
    param([AllowEmptyString()][string]$Message)
    Write-Information -MessageData $Message -InformationAction Continue
}

function Get-GraphErrorStatus {
    # Best-effort HTTP status code from an Invoke-MgGraphRequest error record.
    param([Parameter(Mandatory)][System.Management.Automation.ErrorRecord]$ErrorRecord)
    $exception = $ErrorRecord.Exception
    while ($null -ne $exception) {
        $response = Get-SafeProperty -InputObject $exception -Name 'Response'
        if ($null -ne $response) {
            $status = Get-SafeProperty -InputObject $response -Name 'StatusCode'
            if ($null -ne $status) {
                try { return [int]$status } catch { $null = $_ }
            }
        }
        $status = Get-SafeProperty -InputObject $exception -Name 'StatusCode'
        if ($null -ne $status) {
            try { return [int]$status } catch { $null = $_ }
        }
        $exception = $exception.InnerException
    }
    $text = [string]$ErrorRecord.Exception.Message
    $details = Get-SafeProperty -InputObject $ErrorRecord -Name 'ErrorDetails'
    if ($null -ne $details) { $text += ' ' + [string](Get-SafeProperty -InputObject $details -Name 'Message') }
    if ($text -match 'Request_ResourceNotFound|does not exist|\b404\b|NotFound') { return 404 }
    if ($text -match '\b403\b|Forbidden|Authorization_RequestDenied|Insufficient privileges') { return 403 }
    if ($text -match '\b401\b|Unauthorized') { return 401 }
    return $null
}

function Get-GraphErrorText {
    param([Parameter(Mandatory)][System.Management.Automation.ErrorRecord]$ErrorRecord, [string]$Permission = '')
    $status = Get-GraphErrorStatus -ErrorRecord $ErrorRecord
    $message = [string]$ErrorRecord.Exception.Message
    if ($status -eq 403) {
        $hint = if ($Permission) { " ($Permission)" } else { '' }
        return "HTTP 403 Forbidden. The Graph session lacks the required permission$hint. $message"
    }
    if ($status -eq 401) { return "HTTP 401 Unauthorized. $message" }
    return $message
}

function Import-RequiredModule {
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][string]$ProbeCommand)
    if ($null -ne (Get-Command -Name $ProbeCommand -ErrorAction SilentlyContinue)) { return }
    if ($null -eq (Get-Module -ListAvailable -Name $Name | Select-Object -First 1)) {
        throw "The $Name module is not installed. Install it with: Install-Module $Name -Scope CurrentUser"
    }
    Import-Module -Name $Name -ErrorAction Stop
}

function Connect-GraphSession {
    param([switch]$NeedWrite)
    Import-RequiredModule -Name 'Microsoft.Graph.Authentication' -ProbeCommand 'Invoke-MgGraphRequest'
    $requiredScope = if ($NeedWrite) { 'DelegatedPermissionGrant.ReadWrite.All' } else { 'DelegatedPermissionGrant.Read.All' }
    $context = Get-MgContext -ErrorAction SilentlyContinue
    if ($null -ne $context) {
        # Never replace a caller's session. Graph enforces permissions and a missing permission is surfaced as HTTP 403.
        Write-Verbose 'Reusing the existing Microsoft Graph session.'
        return $context
    }
    if ($NoConnect) {
        throw "Not connected to Microsoft Graph and -NoConnect was specified. Connect first (Connect-MgGraph -Scopes $requiredScope) or omit -NoConnect."
    }
    Write-InfoMessage "Connecting to Microsoft Graph ($requiredScope)..."
    Connect-MgGraph -Scopes $requiredScope -NoWelcome -ErrorAction Stop | Out-Null
    $script:GraphConnectedByScript = $true
    $context = Get-MgContext -ErrorAction SilentlyContinue
    if ($null -eq $context) { throw ('Microsoft Graph sign-in did not create a session. Connect first (Connect-MgGraph -Scopes ' + $requiredScope + ') or use -NoConnect with an existing session.') }
    return $context
}

function Disconnect-ScriptSession {
    if ($KeepConnected) { return }
    if ($script:GraphConnectedByScript) {
        try { Disconnect-MgGraph -ErrorAction Stop | Out-Null }
        catch { Write-Verbose "Disconnect-MgGraph failed: $($_.Exception.Message)" }
        $script:GraphConnectedByScript = $false
    }
}

function Get-GraphCollection {
    # GET a Graph collection and follow @odata.nextLink until every page is read.
    param([Parameter(Mandatory)][string]$Uri)
    $items = New-Object 'System.Collections.Generic.List[object]'
    $next = $Uri
    $pages = 0
    while ($next) {
        $pages++
        if ($pages -gt 10000) { throw "Too many pages while reading $Uri" }
        $response = Invoke-MgGraphRequest -Method GET -Uri $next -OutputType PSObject -ErrorAction Stop
        $value = Get-SafeProperty -InputObject $response -Name 'value'
        if ($null -ne $value) {
            foreach ($item in @($value)) { if ($null -ne $item) { $items.Add($item) } }
        }
        elseif ($null -ne $response -and $null -ne (Get-SafeProperty -InputObject $response -Name 'id')) {
            $items.Add($response)
        }
        $link = Get-SafeProperty -InputObject $response -Name '@odata.nextLink'
        $next = if ($link) { [string]$link } else { $null }
    }
    return , $items
}

function Get-AllServicePrincipal {
    $uri = $script:GraphRoot + '/servicePrincipals?$select=id,appId,displayName&$top=999'
    $list = Get-GraphCollection -Uri $uri
    foreach ($sp in $list) {
        $id = [string](Get-SafeProperty -InputObject $sp -Name 'id' -Default '')
        if ($id) { $script:ServicePrincipalCache[$id.ToLowerInvariant()] = $sp }
    }
    return , $list
}

function Get-ServicePrincipalById {
    param([AllowEmptyString()][string]$Id)
    if (-not $Id) { return $null }
    $key = $Id.ToLowerInvariant()
    if ($script:ServicePrincipalCache.ContainsKey($key)) { return $script:ServicePrincipalCache[$key] }
    $sp = $null
    try {
        $sp = Invoke-MgGraphRequest -Method GET -Uri ($script:GraphRoot + '/servicePrincipals/' + [uri]::EscapeDataString($Id) + '?$select=id,appId,displayName') -OutputType PSObject -ErrorAction Stop
    }
    catch {
        if ((Get-GraphErrorStatus -ErrorRecord $_) -ne 404) { Write-Verbose "Could not read service principal $Id : $($_.Exception.Message)" }
        $sp = $null
    }
    $script:ServicePrincipalCache[$key] = $sp
    return $sp
}

function Get-UserPrincipalNameById {
    # Best effort: needs User.Read.All. Failures leave the name blank.
    param([AllowEmptyString()][string]$Id)
    if (-not $Id) { return '' }
    $key = $Id.ToLowerInvariant()
    if ($script:UserCache.ContainsKey($key)) { return [string]$script:UserCache[$key] }
    $name = ''
    try {
        $user = Invoke-MgGraphRequest -Method GET -Uri ($script:GraphRoot + '/users/' + [uri]::EscapeDataString($Id) + '?$select=id,userPrincipalName') -OutputType PSObject -ErrorAction Stop
        $name = [string](Get-SafeProperty -InputObject $user -Name 'userPrincipalName' -Default '')
    }
    catch {
        $name = ''
        if (-not $script:UserLookupWarned -and (Get-GraphErrorStatus -ErrorRecord $_) -eq 403) {
            Write-Verbose 'User principal names cannot be resolved (User.Read.All missing). Principal IDs are shown instead.'
            $script:UserLookupWarned = $true
        }
    }
    $script:UserCache[$key] = $name
    return $name
}

function Resolve-UserPrincipalNameToId {
    param([Parameter(Mandatory)][string]$Name)
    try {
        $user = Invoke-MgGraphRequest -Method GET -Uri ($script:GraphRoot + '/users/' + [uri]::EscapeDataString($Name.Trim()) + '?$select=id,userPrincipalName') -OutputType PSObject -ErrorAction Stop
        $id = [string](Get-SafeProperty -InputObject $user -Name 'id' -Default '')
        if ($id) {
            $script:UserCache[$id.ToLowerInvariant()] = [string](Get-SafeProperty -InputObject $user -Name 'userPrincipalName' -Default $Name)
            return $id
        }
        return $null
    }
    catch {
        if ((Get-GraphErrorStatus -ErrorRecord $_) -eq 404) { return $null }
        throw "Could not look up user '$Name': $(Get-GraphErrorText -ErrorRecord $_ -Permission 'User.Read.All')"
    }
}

function Split-ScopeList {
    param([AllowNull()][object]$Value)
    $text = if ($null -eq $Value) { '' } else { [string]$Value }
    return @($text -split '\s+' | Where-Object { $_ })
}

function Test-WildcardMatch {
    param([AllowEmptyString()][string]$Value, [string[]]$Patterns)
    foreach ($pattern in $Patterns) {
        if ($Value -like $pattern.Trim()) { return $true }
    }
    return $false
}

function Test-ValueInList {
    param([AllowEmptyString()][string]$Value, [string[]]$List)
    if (-not $Value) { return $false }
    foreach ($item in $List) {
        if ($item.Trim() -ieq $Value) { return $true }
    }
    return $false
}

function ConvertTo-GrantResult {
    param(
        [object]$Grant,
        [object]$Client,
        [string]$PrincipalName = '',
        [string]$ResourceName = '',
        [string]$ScopesToRemove = '',
        [string]$RemainingScope = '',
        [string]$Action = 'Report',
        [Parameter(Mandatory)][AllowEmptyString()][string]$Status,
        [string]$Detail = '',
        [string]$GrantIdOverride = ''
    )
    $id = if ($GrantIdOverride) { $GrantIdOverride } else { [string](Get-SafeProperty -InputObject $Grant -Name 'id' -Default '') }
    return [pscustomobject][ordered]@{
        ClientDisplayName        = [string](Get-SafeProperty -InputObject $Client -Name 'displayName' -Default '')
        ClientAppId              = [string](Get-SafeProperty -InputObject $Client -Name 'appId' -Default '')
        ClientId                 = [string](Get-SafeProperty -InputObject $Grant -Name 'clientId' -Default '')
        GrantId                  = $id
        ConsentType              = [string](Get-SafeProperty -InputObject $Grant -Name 'consentType' -Default '')
        PrincipalId              = [string](Get-SafeProperty -InputObject $Grant -Name 'principalId' -Default '')
        PrincipalUserPrincipalName = $PrincipalName
        ResourceId               = [string](Get-SafeProperty -InputObject $Grant -Name 'resourceId' -Default '')
        ResourceDisplayName      = $ResourceName
        Scope                    = ((Split-ScopeList -Value (Get-SafeProperty -InputObject $Grant -Name 'scope')) -join ' ')
        ScopesToRemove           = $ScopesToRemove
        RemainingScope           = $RemainingScope
        Action                   = $Action
        Status                   = $Status
        Detail                   = $Detail
    }
}

function Get-AllGrantViaServicePrincipal {
    # Fallback when /oauth2PermissionGrants is not permitted: read the grants of every service principal.
    $sps = Get-AllServicePrincipal
    $list = New-Object 'System.Collections.Generic.List[object]'
    foreach ($sp in $sps) {
        $id = [string](Get-SafeProperty -InputObject $sp -Name 'id' -Default '')
        if (-not $id) { continue }
        $grants = Get-GraphCollection -Uri ($script:GraphRoot + '/servicePrincipals/' + [uri]::EscapeDataString($id) + '/oauth2PermissionGrants')
        foreach ($g in $grants) { $list.Add($g) }
    }
    return , $list
}

function Get-GrantById {
    # Returns @{ Grant; NotFound; Error }
    param([Parameter(Mandatory)][string]$Id, [switch]$NoFallback)
    try {
        $grant = Invoke-MgGraphRequest -Method GET -Uri ($script:GraphRoot + '/oauth2PermissionGrants/' + [uri]::EscapeDataString($Id)) -OutputType PSObject -ErrorAction Stop
        if ($null -eq $grant -or -not (Get-SafeProperty -InputObject $grant -Name 'id')) { return @{ Grant = $null; NotFound = $true; Error = $null } }
        return @{ Grant = $grant; NotFound = $false; Error = $null }
    }
    catch {
        $status = Get-GraphErrorStatus -ErrorRecord $_
        if ($status -eq 404) { return @{ Grant = $null; NotFound = $true; Error = $null } }
        if ($status -eq 400) {
            # Graph answers HTTP 400 ("Filter is invalid. id") for an ID that is not a valid grant ID.
            return @{ Grant = $null; NotFound = $true; Error = $null }
        }
        if ($status -eq 403 -and -not $NoFallback) {
            try {
                $all = Get-AllGrantViaServicePrincipal
                $match = @($all | Where-Object { [string](Get-SafeProperty -InputObject $_ -Name 'id' -Default '') -ieq $Id })
                if ($match.Count -gt 0) { return @{ Grant = $match[0]; NotFound = $false; Error = $null } }
                return @{ Grant = $null; NotFound = $true; Error = $null }
            }
            catch {
                return @{ Grant = $null; NotFound = $false; Error = (Get-GraphErrorText -ErrorRecord $_ -Permission 'Application.Read.All') }
            }
        }
        return @{ Grant = $null; NotFound = $false; Error = (Get-GraphErrorText -ErrorRecord $_ -Permission 'DelegatedPermissionGrant.Read.All') }
    }
}

function Get-GrantVerification {
    # Read-back after a change. Uses GET /oauth2PermissionGrants/{id}; when that is forbidden,
    # checks the grants of the client service principal instead.
    param([Parameter(Mandatory)][string]$Id, [AllowEmptyString()][string]$ClientId)
    $direct = Get-GrantById -Id $Id -NoFallback
    if (-not $direct.Error -or -not $ClientId) { return $direct }
    try {
        $list = Get-GraphCollection -Uri ($script:GraphRoot + '/servicePrincipals/' + [uri]::EscapeDataString($ClientId) + '/oauth2PermissionGrants')
        $match = @($list | Where-Object { [string](Get-SafeProperty -InputObject $_ -Name 'id' -Default '') -ieq $Id })
        if ($match.Count -gt 0) { return @{ Grant = $match[0]; NotFound = $false; Error = $null } }
        return @{ Grant = $null; NotFound = $true; Error = $null }
    }
    catch {
        return @{ Grant = $null; NotFound = $false; Error = "$($direct.Error) Read-back through the client service principal also failed: $($_.Exception.Message)" }
    }
}

function Select-GrantWithGridView {
    param([Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Rows)
    if ($null -eq (Get-Command -Name 'Out-GridView' -ErrorAction SilentlyContinue)) {
        throw '-UseGridView requires Out-GridView, which is available in Windows PowerShell on Windows. Use -DisplayName, -AppId, -ServicePrincipalId or -GrantId instead.'
    }
    if ($Rows.Count -eq 0) { return @() }
    $selected = @($Rows | Out-GridView -PassThru -Title 'Select delegated permission grants (Multiple selections permitted)')
    return @($selected | Where-Object { $null -ne $_ })
}

#endregion Helpers

$exitCode = 0
$results = New-Object 'System.Collections.Generic.List[object]'

try {
    Write-InfoMessage "Enterprise application delegated permissions v$($script:ScriptVersion) - started"

    $hasAppTarget = $PSBoundParameters.ContainsKey('DisplayName') -or $PSBoundParameters.ContainsKey('AppId') -or $PSBoundParameters.ContainsKey('ServicePrincipalId')
    $hasGrantTarget = $PSBoundParameters.ContainsKey('GrantId')
    if ($Remove -and -not ($hasAppTarget -or $hasGrantTarget -or $UseGridView -or $All)) {
        throw '-Remove needs an explicit target: -DisplayName, -AppId, -ServicePrincipalId, -GrantId, -UseGridView, or -All to remove every grant that matches the other filters. Nothing was changed.'
    }
    if ($All -and -not $Remove) { Write-Verbose '-All has no effect without -Remove; all matching grants are reported.' }

    $mode = if ($Remove) { 'Remove' } else { 'Report' }
    Write-InfoMessage "Mode: $mode"

    $null = Connect-GraphSession -NeedWrite:([bool]$Remove)

    # Resolve the target client service principals.
    $clients = New-Object 'System.Collections.Generic.List[object]'
    $targetMissing = $false
    if ($hasAppTarget) {
        $allSp = $null
        if ($PSBoundParameters.ContainsKey('DisplayName') -or $PSBoundParameters.ContainsKey('AppId')) {
            try { $allSp = Get-AllServicePrincipal }
            catch { throw "Could not list service principals: $(Get-GraphErrorText -ErrorRecord $_ -Permission 'Application.Read.All')" }
        }
        if ($PSBoundParameters.ContainsKey('DisplayName')) {
            $matched = @($allSp | Where-Object { Test-WildcardMatch -Value ([string](Get-SafeProperty -InputObject $_ -Name 'displayName' -Default '')) -Patterns $DisplayName })
            if ($matched.Count -eq 0) { Write-Warning "No enterprise application matched -DisplayName: $($DisplayName -join ', ')"; $targetMissing = $true }
            foreach ($m in $matched) { $clients.Add($m) }
        }
        if ($PSBoundParameters.ContainsKey('AppId')) {
            $matched = @($allSp | Where-Object { Test-ValueInList -Value ([string](Get-SafeProperty -InputObject $_ -Name 'appId' -Default '')) -List $AppId })
            if ($matched.Count -eq 0) { Write-Warning "No enterprise application matched -AppId: $($AppId -join ', ')"; $targetMissing = $true }
            foreach ($m in $matched) { $clients.Add($m) }
        }
        if ($PSBoundParameters.ContainsKey('ServicePrincipalId')) {
            foreach ($spId in $ServicePrincipalId) {
                $sp = Get-ServicePrincipalById -Id $spId.Trim()
                if ($null -eq $sp) { Write-Warning "No enterprise application found for -ServicePrincipalId: $spId"; $targetMissing = $true }
                else { $clients.Add($sp) }
            }
        }
    }
    $clientIds = @($clients | ForEach-Object { ([string](Get-SafeProperty -InputObject $_ -Name 'id' -Default '')).ToLowerInvariant() } | Select-Object -Unique)

    # Resolve -UserPrincipalName to user object IDs.
    $principalFilter = New-Object 'System.Collections.Generic.List[string]'
    $hasPrincipalFilter = $PSBoundParameters.ContainsKey('UserPrincipalName') -or $PSBoundParameters.ContainsKey('PrincipalId')
    if ($PSBoundParameters.ContainsKey('PrincipalId')) { foreach ($p in $PrincipalId) { $principalFilter.Add($p.Trim()) } }
    if ($PSBoundParameters.ContainsKey('UserPrincipalName')) {
        foreach ($upn in $UserPrincipalName) {
            $uid = Resolve-UserPrincipalNameToId -Name $upn
            if ($uid) { $principalFilter.Add($uid) }
            else { Write-Warning "No user found for -UserPrincipalName: $upn"; $targetMissing = $true }
        }
    }

    # Collect candidate grants.
    $grants = New-Object 'System.Collections.Generic.List[object]'
    $missingGrantIds = New-Object 'System.Collections.Generic.List[string]'
    if ($hasGrantTarget) {
        foreach ($gid in $GrantId) {
            $lookup = Get-GrantById -Id $gid.Trim()
            if ($lookup.Error) { throw "Could not read grant '$gid': $($lookup.Error)" }
            if ($lookup.NotFound) { $missingGrantIds.Add($gid.Trim()); continue }
            $grants.Add($lookup.Grant)
        }
    }
    elseif ($hasAppTarget) {
        foreach ($cid in $clientIds) {
            try {
                $list = Get-GraphCollection -Uri ($script:GraphRoot + '/servicePrincipals/' + [uri]::EscapeDataString($cid) + '/oauth2PermissionGrants')
            }
            catch { throw "Could not read delegated permission grants for service principal $cid : $(Get-GraphErrorText -ErrorRecord $_ -Permission 'DelegatedPermissionGrant.Read.All')" }
            foreach ($g in $list) { $grants.Add($g) }
        }
    }
    else {
        try { $list = Get-GraphCollection -Uri ($script:GraphRoot + '/oauth2PermissionGrants?$top=999') }
        catch {
            if ((Get-GraphErrorStatus -ErrorRecord $_) -ne 403) {
                throw "Could not read delegated permission grants: $(Get-GraphErrorText -ErrorRecord $_ -Permission 'DelegatedPermissionGrant.Read.All')"
            }
            Write-Verbose 'GET /oauth2PermissionGrants returned HTTP 403. Reading the grants of every service principal instead.'
            try { $list = Get-AllGrantViaServicePrincipal }
            catch { throw "Could not read delegated permission grants: HTTP 403 on /oauth2PermissionGrants, and reading grants per service principal also failed: $(Get-GraphErrorText -ErrorRecord $_ -Permission 'Application.Read.All')" }
        }
        foreach ($g in $list) { $grants.Add($g) }
    }

    # Apply filters.
    $scopeFilter = @()
    if ($PSBoundParameters.ContainsKey('Scope')) { $scopeFilter = @($Scope | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
    $seen = @{}
    $candidates = New-Object 'System.Collections.Generic.List[object]'
    foreach ($grant in $grants) {
        $gid = [string](Get-SafeProperty -InputObject $grant -Name 'id' -Default '')
        if (-not $gid -or $seen.ContainsKey($gid.ToLowerInvariant())) { continue }
        $seen[$gid.ToLowerInvariant()] = $true
        $clientId = [string](Get-SafeProperty -InputObject $grant -Name 'clientId' -Default '')
        if ($hasAppTarget -and -not ($clientIds -contains $clientId.ToLowerInvariant())) { continue }
        $consent = [string](Get-SafeProperty -InputObject $grant -Name 'consentType' -Default '')
        if ($ConsentType -eq 'Admin' -and $consent -ine 'AllPrincipals') { continue }
        if ($ConsentType -eq 'User' -and $consent -ine 'Principal') { continue }
        if ($hasPrincipalFilter) {
            $principal = [string](Get-SafeProperty -InputObject $grant -Name 'principalId' -Default '')
            if (-not (Test-ValueInList -Value $principal -List @($principalFilter.ToArray()))) { continue }
        }
        if ($PSBoundParameters.ContainsKey('ResourceId')) {
            $resource = [string](Get-SafeProperty -InputObject $grant -Name 'resourceId' -Default '')
            if (-not (Test-ValueInList -Value $resource -List $ResourceId)) { continue }
        }
        if ($scopeFilter.Count -gt 0) {
            $grantScopes = @(Split-ScopeList -Value (Get-SafeProperty -InputObject $grant -Name 'scope'))
            $hit = @($grantScopes | Where-Object { $scopeFilter -icontains $_ })
            if ($hit.Count -eq 0) { continue }
        }
        $candidates.Add($grant)
    }

    # Build report rows (resolve names).
    $rows = New-Object 'System.Collections.Generic.List[object]'
    foreach ($grant in $candidates) {
        $clientId = [string](Get-SafeProperty -InputObject $grant -Name 'clientId' -Default '')
        $client = Get-ServicePrincipalById -Id $clientId
        $resource = Get-ServicePrincipalById -Id ([string](Get-SafeProperty -InputObject $grant -Name 'resourceId' -Default ''))
        $principalName = ''
        if ([string](Get-SafeProperty -InputObject $grant -Name 'consentType' -Default '') -ieq 'Principal') {
            $principalName = Get-UserPrincipalNameById -Id ([string](Get-SafeProperty -InputObject $grant -Name 'principalId' -Default ''))
        }
        $grantScopes = @(Split-ScopeList -Value (Get-SafeProperty -InputObject $grant -Name 'scope'))
        $toRemove = @()
        $remaining = @()
        $action = 'DeleteGrant'
        if ($scopeFilter.Count -gt 0) {
            $toRemove = @($grantScopes | Where-Object { $scopeFilter -icontains $_ })
            $remaining = @($grantScopes | Where-Object { -not ($scopeFilter -icontains $_) })
            if ($remaining.Count -gt 0) { $action = 'RemoveScope' }
        }
        else { $toRemove = $grantScopes }
        $rows.Add([pscustomobject]@{
                Grant = $grant; Client = $client; PrincipalName = $principalName
                ResourceName = [string](Get-SafeProperty -InputObject $resource -Name 'displayName' -Default '')
                ScopesToRemove = ($toRemove -join ' '); RemainingScope = ($remaining -join ' '); PlannedAction = $action
            })
    }

    if ($UseGridView) {
        $selectedRows = @(Select-GrantWithGridView -Rows @($rows.ToArray() | ForEach-Object {
                    ConvertTo-GrantResult -Grant $_.Grant -Client $_.Client -PrincipalName $_.PrincipalName -ResourceName $_.ResourceName -ScopesToRemove $_.ScopesToRemove -RemainingScope $_.RemainingScope -Status 'Present'
                }))
        $selectedIds = @($selectedRows | ForEach-Object { ([string]$_.GrantId).ToLowerInvariant() })
        if ($selectedIds.Count -eq 0) { Write-Warning 'No grant was selected in the grid. Nothing was changed.' }
        $kept = @($rows.ToArray() | Where-Object { $selectedIds -contains ([string](Get-SafeProperty -InputObject $_.Grant -Name 'id' -Default '')).ToLowerInvariant() })
        $rows.Clear()
        foreach ($k in $kept) { $rows.Add($k) }
    }

    Write-InfoMessage "Delegated permission grants matched: $($rows.Count)"

    foreach ($row in $rows) {
        $grant = $row.Grant
        $gid = [string](Get-SafeProperty -InputObject $grant -Name 'id' -Default '')
        $common = @{ Grant = $grant; Client = $row.Client; PrincipalName = $row.PrincipalName; ResourceName = $row.ResourceName; ScopesToRemove = $row.ScopesToRemove; RemainingScope = $row.RemainingScope }
        $label = "Service principal $([string](Get-SafeProperty -InputObject $grant -Name 'clientId' -Default '')) - grant $gid"
        $clientName = [string](Get-SafeProperty -InputObject $row.Client -Name 'displayName' -Default '')
        if ($clientName) { $label = "$clientName - grant $gid" }

        if (-not $Remove) {
            $status = if ($UseGridView) { 'Selected' } else { 'Present' }
            $results.Add((ConvertTo-GrantResult @common -Action 'Report' -Status $status -Detail 'Report only. Use -Remove to remove this grant.'))
            continue
        }

        $isUpdate = $row.PlannedAction -eq 'RemoveScope'
        $operation = if ($isUpdate) { "Remove scopes '$($row.ScopesToRemove)' (keep '$($row.RemainingScope)')" } else { 'Delete delegated permission grant' }
        $whatIfBefore = [bool]$WhatIfPreference
        $approved = $false
        try { $approved = $PSCmdlet.ShouldProcess($label, $operation) }
        catch {
            $results.Add((ConvertTo-GrantResult @common -Action $row.PlannedAction -Status 'Declined' -Detail "Confirmation was not possible: $($_.Exception.Message)"))
            continue
        }
        if (-not $approved) {
            if ($whatIfBefore -or [bool]$WhatIfPreference) {
                $status = if ($isUpdate) { 'WouldUpdate' } else { 'WouldRemove' }
            }
            else { $status = 'Declined' }
            $results.Add((ConvertTo-GrantResult @common -Action $row.PlannedAction -Status $status -Detail 'No change was made.'))
            continue
        }

        $uri = $script:GraphRoot + '/oauth2PermissionGrants/' + [uri]::EscapeDataString($gid)
        try {
            if ($isUpdate) {
                $body = @{ scope = $row.RemainingScope } | ConvertTo-Json -Compress
                $null = Invoke-MgGraphRequest -Method PATCH -Uri $uri -Body $body -ContentType 'application/json' -ErrorAction Stop
            }
            else {
                $null = Invoke-MgGraphRequest -Method DELETE -Uri $uri -ErrorAction Stop
            }
        }
        catch {
            if ((Get-GraphErrorStatus -ErrorRecord $_) -eq 404) {
                $results.Add((ConvertTo-GrantResult @common -Action $row.PlannedAction -Status 'AlreadyRemoved' -Detail 'The grant no longer exists (HTTP 404).'))
                continue
            }
            $results.Add((ConvertTo-GrantResult @common -Action $row.PlannedAction -Status 'Failed' -Detail "Could not remove: $(Get-GraphErrorText -ErrorRecord $_ -Permission 'DelegatedPermissionGrant.ReadWrite.All')"))
            Write-Warning "$label - could not remove: $($_.Exception.Message)"
            continue
        }

        $after = Get-GrantVerification -Id $gid -ClientId ([string](Get-SafeProperty -InputObject $grant -Name 'clientId' -Default ''))
        if ($after.Error) {
            $results.Add((ConvertTo-GrantResult @common -Action $row.PlannedAction -Status 'VerificationFailed' -Detail "The change was sent but could not be verified: $($after.Error)"))
            continue
        }
        if (-not $isUpdate) {
            if ($after.NotFound) {
                $results.Add((ConvertTo-GrantResult @common -Action 'DeleteGrant' -Status 'Removed' -Detail 'Grant deleted and verified.'))
            }
            else {
                $results.Add((ConvertTo-GrantResult @common -Action 'DeleteGrant' -Status 'VerificationFailed' -Detail 'The grant still exists after the delete.'))
                Write-Warning "$label - the grant still exists after the delete."
            }
            continue
        }
        if ($after.NotFound) {
            $results.Add((ConvertTo-GrantResult @common -Action 'RemoveScope' -Status 'VerificationFailed' -Detail 'The grant no longer exists after the scope update.'))
            continue
        }
        $afterScopes = @(Split-ScopeList -Value (Get-SafeProperty -InputObject $after.Grant -Name 'scope'))
        $stillThere = @($afterScopes | Where-Object { $scopeFilter -icontains $_ })
        $expected = @(Split-ScopeList -Value $row.RemainingScope)
        $lost = @($expected | Where-Object { -not ($afterScopes -icontains $_) })
        if ($stillThere.Count -eq 0 -and $lost.Count -eq 0) {
            $results.Add((ConvertTo-GrantResult @common -Action 'RemoveScope' -Status 'Updated' -Detail 'Scopes removed and verified.'))
        }
        else {
            $results.Add((ConvertTo-GrantResult @common -Action 'RemoveScope' -Status 'VerificationFailed' -Detail "The read-back scopes are '$($afterScopes -join ' ')'."))
            Write-Warning "$label - the read-back did not confirm the scope removal."
        }
    }

    foreach ($missing in $missingGrantIds) {
        $results.Add((ConvertTo-GrantResult -Grant $null -Client $null -GrantIdOverride $missing -Action $(if ($Remove) { 'DeleteGrant' } else { 'Report' }) -Status 'AlreadyRemoved' -Detail 'No delegated permission grant with this ID exists (HTTP 404).'))
    }

    if ($targetMissing) { $exitCode = 1 }

    $outRows = @($results.ToArray())
    $summary = [ordered]@{}
    foreach ($r in $outRows) {
        if (-not $summary.Contains($r.Status)) { $summary[$r.Status] = 0 }
        $summary[$r.Status]++
    }
    $summaryText = (@($summary.Keys | ForEach-Object { "$_=$($summary[$_])" }) -join ', ')
    if (-not $summaryText) { $summaryText = 'none' }
    Write-InfoMessage "Delegated permission grants: $($outRows.Count); $summaryText"

    if ($PSBoundParameters.ContainsKey('CsvPath')) {
        $fullCsv = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($CsvPath)
        $parent = Split-Path -Path $fullCsv -Parent
        if ($parent -and -not (Test-Path -LiteralPath $parent -PathType Container)) {
            throw "The folder for -CsvPath does not exist: $parent"
        }
        if (-not $WhatIfPreference) {
            $csv = @($outRows | ConvertTo-Csv -NoTypeInformation)
            if ($outRows.Count -eq 0) {
                $csv = @((ConvertTo-GrantResult -Grant $null -Client $null -Status '' | ConvertTo-Csv -NoTypeInformation)[0])
            }
            [System.IO.File]::WriteAllLines($fullCsv, [string[]]$csv, (New-Object System.Text.UTF8Encoding($true)))
            Write-InfoMessage "CSV report written to $fullCsv"
        }
    }

    foreach ($r in $outRows) { Write-Output $r }

    if (@($outRows | Where-Object { @('Failed', 'VerificationFailed') -contains $_.Status }).Count -gt 0) { $exitCode = 1 }

    Write-InfoMessage "Enterprise application delegated permissions v$($script:ScriptVersion) - finished"
}
catch {
    Write-Error -Message $_.Exception.Message -ErrorAction Continue
    $exitCode = 1
}
finally {
    Disconnect-ScriptSession
}

if ($exitCode -ne 0) { exit $exitCode }
