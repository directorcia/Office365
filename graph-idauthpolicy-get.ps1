<#
.SYNOPSIS
    Read the Microsoft Entra ID authorization policy and authentication methods policy and compare them with the CIAOPS best practice baseline.

.DESCRIPTION
    Connects to Microsoft Graph (read-only, Policy.Read.All), reads the tenant authorization policy
    (GET /policies/authorizationPolicy) and the authentication methods policy
    (GET /policies/authenticationMethodsPolicy), downloads the CIAOPS best practice baseline from
    https://raw.githubusercontent.com/directorcia/bp/main/EntraID/authorization.json (or a local copy
    supplied with -BaselinePath), and reports each setting with its current value, the recommended
    value and a Pass / Fail / Unknown / Info result.

    Settings compared: block legacy MSOnline PowerShell, guest invite restrictions, email-based
    self-service sign-up, email-verified users joining the organisation, SSPR, user consent for risky
    apps, guest user access level, user consent (permission grant) policies, and the default user role
    permissions (create tenants, register applications, create security groups, read other users,
    read BitLocker keys for owned devices). Authentication method configurations and their state are
    listed for information.

    The script is read-only. It never changes tenant settings and does not disconnect an existing
    Microsoft Graph session.

    Output modes:
      - Console: Colored console report (default)
      - Plain: Plain text report (no colors)
      - Object: Returns the result object to the pipeline
      - Json: Writes a JSON file
      - Csv: Writes a CSV file with one row per setting
      - Html: Writes an HTML report (all dynamic values are HTML-encoded)

.PARAMETER Debug
    Create a transcript log at .\graph-idauthpolicy-get.txt (overwritten on each run).

.PARAMETER Prompt
    Show the connected account and ask for confirmation before reading the tenant. Answering anything
    other than Y disconnects the session created by this script and exits with code 1.

.PARAMETER OutputMode
    One of: Console (default), Plain, Object, Json, Csv, Html.

.PARAMETER OutputPath
    Destination file for Json, Csv and Html output. A directory is accepted; a timestamped file name is
    created inside it. Defaults to a file in the current directory. Missing parent folders are created.

.PARAMETER PassThru
    Also emit the result object to the pipeline when a console or file output mode is used.

.PARAMETER BaselinePath
    Path to a local best practice baseline JSON file instead of downloading it from GitHub.

.PARAMETER BaselineUrl
    URL of the best practice baseline JSON file. Defaults to the CIAOPS best practice repository.

.PARAMETER TimeoutSeconds
    Timeout in seconds for the baseline download. Default 30.

.PARAMETER NoConnect
    Do not call Connect-MgGraph. Use an existing Microsoft Graph session (for example one created by a
    certificate-based connection script). The script stops with an error if no session exists.

.PARAMETER SkipAuthenticationMethods
    Do not read the authentication methods policy.

.PARAMETER FailOnDeviation
    Exit with code 2 when one or more settings differ from the baseline (useful for scheduled checks).

.EXAMPLE
    .\graph-idauthpolicy-get.ps1
    Runs with the colored console report.

.EXAMPLE
    .\graph-idauthpolicy-get.ps1 -prompt
    Confirms the connected account before reading the policies.

.EXAMPLE
    .\graph-idauthpolicy-get.ps1 -OutputMode Html -OutputPath C:\Reports -PassThru

.EXAMPLE
    .\graph-idauthpolicy-get.ps1 -OutputMode Csv -OutputPath .\authpolicy.csv -BaselinePath .\authorization.json

.EXAMPLE
    .\graph-idauthpolicy-get.ps1 -NoConnect -OutputMode Object | Select-Object -ExpandProperty Findings

.NOTES
    Requires: PowerShell 5.1+ or PowerShell 7+, Microsoft.Graph.Authentication module.
    Permissions: Policy.Read.All (delegated or application). The script is read-only.
    Version: 2.0

.LINK
    https://github.com/directorcia/Office365/wiki/Graph-Identity-Authorization-Policy-Check

.LINK
    https://learn.microsoft.com/en-us/graph/api/authorizationpolicy-get

.LINK
    https://learn.microsoft.com/en-us/graph/api/authenticationmethodspolicy-get
#>

#Requires -Version 5.1
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Interactive console audit tool; coloured host output is the intended user interface.')]
param(
    [switch]$Debug,
    [switch]$Prompt,
    [ValidateSet('Console', 'Plain', 'Object', 'Json', 'Csv', 'Html')]
    [string]$OutputMode = 'Console',
    [string]$OutputPath,
    [switch]$PassThru,
    [string]$BaselinePath,
    [string]$BaselineUrl = 'https://raw.githubusercontent.com/directorcia/bp/main/EntraID/authorization.json',
    [ValidateRange(1, 600)]
    [int]$TimeoutSeconds = 30,
    [switch]$NoConnect,
    [switch]$SkipAuthenticationMethods,
    [switch]$FailOnDeviation
)

Set-StrictMode -Version 3.0

$script:ScriptVersion = '2.0'
$script:TranscriptStarted = $false
$script:ConnectedByScript = $false
$script:Findings = New-Object 'System.Collections.Generic.List[object]'
# Script parameters are read inside helper functions; keep references visible at script scope.
$null = $BaselinePath, $BaselineUrl, $TimeoutSeconds, $NoConnect, $SkipAuthenticationMethods, $FailOnDeviation, $Prompt, $OutputPath, $PassThru

$script:ColorSystem = 'Cyan'
$script:ColorGood = 'Green'
$script:ColorBad = 'Red'
$script:ColorWarn = 'Yellow'
$script:ColorInfo = 'Gray'

#region Helpers

function Get-SafeProperty {
    # StrictMode-safe, case-insensitive property read for PSCustomObject and IDictionary (Graph SDK v2 returns hashtables).
    param([object]$InputObject, [Parameter(Mandatory)][string]$Name, [object]$Default = $null)
    if ($null -eq $InputObject) { return $Default }
    if ($InputObject -is [System.Collections.IDictionary]) {
        foreach ($k in @($InputObject.Keys)) {
            if ([string]$k -ieq $Name) {
                if ($null -eq $InputObject[$k]) { return $Default }
                return $InputObject[$k]
            }
        }
        return $Default
    }
    $prop = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $prop) { return $Default }
    if ($null -eq $prop.Value) { return $Default }
    return $prop.Value
}

function ConvertTo-DisplayValue {
    param([object]$Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [bool]) { return $(if ($Value) { 'True' } else { 'False' }) }
    if ($Value -is [string]) { return $Value }
    if ($Value -is [System.Collections.IEnumerable]) {
        return (@($Value | ForEach-Object { ConvertTo-DisplayValue -Value $_ }) -join '; ')
    }
    return [string]$Value
}

function Test-SettingMatch {
    # Case-insensitive comparison. Arrays are compared as unordered sets. Booleans compare by their text form.
    param([object]$Actual, [object]$Expected)
    if ($null -eq $Actual -or $null -eq $Expected) { return $false }
    $actualIsList = ($Actual -isnot [string]) -and ($Actual -is [System.Collections.IEnumerable])
    $expectedIsList = ($Expected -isnot [string]) -and ($Expected -is [System.Collections.IEnumerable])
    if ($actualIsList -or $expectedIsList) {
        $a = @(@($Actual) | ForEach-Object { ([string]$_).Trim().ToLowerInvariant() } | Sort-Object) -join '|'
        $e = @(@($Expected) | ForEach-Object { ([string]$_).Trim().ToLowerInvariant() } | Sort-Object) -join '|'
        return ($a -eq $e)
    }
    return ((ConvertTo-DisplayValue -Value $Actual).Trim() -ieq (ConvertTo-DisplayValue -Value $Expected).Trim())
}

function Get-GuestRoleName {
    param([object]$RoleId)
    if ($null -eq $RoleId -or [string]::IsNullOrWhiteSpace([string]$RoleId)) { return '' }
    switch (([string]$RoleId).ToLowerInvariant()) {
        'a0b1b346-4d3e-4e8b-98f8-753987be4970' { return 'Same as member users' }
        '10dae51f-b6af-4016-8d66-8c2a99b929b3' { return 'Limited access' }
        '2af84b1e-32c8-42b7-82bc-daa82404023b' { return 'Restricted access' }
        default { return [string]$RoleId }
    }
}

function Add-Finding {
    param(
        [Parameter(Mandatory)][string]$Section,
        [Parameter(Mandatory)][string]$Setting,
        [AllowNull()][object]$Value,
        [AllowNull()][object]$Expected,
        [Parameter(Mandatory)][ValidateSet('Pass', 'Fail', 'Unknown', 'Info')][string]$State
    )
    $script:Findings.Add([pscustomobject][ordered]@{
            Section  = $Section
            Setting  = $Setting
            Value    = ConvertTo-DisplayValue -Value $Value
            Expected = ConvertTo-DisplayValue -Value $Expected
            State    = $State
        })
}

function Add-Comparison {
    param(
        [Parameter(Mandatory)][string]$Section,
        [Parameter(Mandatory)][string]$Setting,
        [AllowNull()][object]$Actual,
        [AllowNull()][object]$Expected,
        [switch]$HasExpected
    )
    if ($null -eq $Actual) {
        Add-Finding -Section $Section -Setting $Setting -Value 'Not returned' -Expected $Expected -State 'Unknown'
        return
    }
    if (-not $HasExpected -or $null -eq $Expected) {
        Add-Finding -Section $Section -Setting $Setting -Value $Actual -Expected 'No baseline' -State 'Info'
        return
    }
    $state = if (Test-SettingMatch -Actual $Actual -Expected $Expected) { 'Pass' } else { 'Fail' }
    Add-Finding -Section $Section -Setting $Setting -Value $Actual -Expected $Expected -State $state
}

function Get-PolicyRoot {
    # authorizationPolicy is a singleton; guard against responses wrapped in "value".
    param([object]$Response)
    if ($null -eq $Response) { return $null }
    $value = Get-SafeProperty -InputObject $Response -Name 'value'
    if ($null -ne $value -and $null -eq (Get-SafeProperty -InputObject $Response -Name 'id') -and $null -eq (Get-SafeProperty -InputObject $Response -Name 'allowInvitesFrom')) {
        $first = @($value)[0]
        if ($null -ne $first) { return $first }
    }
    return $Response
}

function Get-BaselineSetting {
    param([object]$Baseline, [string]$Name, [string]$Child)
    if ($null -eq $Baseline) { return @{ Found = $false; Value = $null } }
    $container = $Baseline
    if ($Child) {
        $container = Get-SafeProperty -InputObject $Baseline -Name $Child
        if ($null -eq $container) { return @{ Found = $false; Value = $null } }
    }
    if ($container -is [System.Collections.IDictionary]) {
        foreach ($k in @($container.Keys)) {
            if ([string]$k -ieq $Name) { return @{ Found = $true; Value = $container[$k] } }
        }
        return @{ Found = $false; Value = $null }
    }
    $prop = $container.PSObject.Properties[$Name]
    if ($null -eq $prop) { return @{ Found = $false; Value = $null } }
    return @{ Found = $true; Value = $prop.Value }
}

function Get-AuthorizationFinding {
    param([object]$Policy, [object]$Baseline)

    $section = 'Authorization policy'
    $checks = @(
        @{ Name = 'blockMsolPowerShell'; Label = 'Block legacy MSOnline (MSOL) PowerShell' }
        @{ Name = 'allowInvitesFrom'; Label = 'Allow invites from' }
        @{ Name = 'allowedToSignUpEmailBasedSubscriptions'; Label = 'Allowed to sign up for email-based subscriptions' }
        @{ Name = 'allowEmailVerifiedUsersToJoinOrganization'; Label = 'Allow email-verified users to join organization' }
        @{ Name = 'allowedToUseSSPR'; Label = 'Allow Self Service Password Reset (SSPR)' }
        @{ Name = 'allowUserConsentForRiskyApps'; Label = 'Allow user consent for risky apps' }
    )
    foreach ($c in $checks) {
        $exp = Get-BaselineSetting -Baseline $Baseline -Name $c.Name
        Add-Comparison -Section $section -Setting $c.Label -Actual (Get-SafeProperty -InputObject $Policy -Name $c.Name) -Expected $exp.Value -HasExpected:([bool]$exp.Found)
    }

    # Guest user role: compare and show friendly names.
    $guestActual = Get-SafeProperty -InputObject $Policy -Name 'guestUserRoleId'
    $guestExp = Get-BaselineSetting -Baseline $Baseline -Name 'guestUserRoleId'
    $guestActualText = if ($null -eq $guestActual) { $null } else { '{0} ({1})' -f (Get-GuestRoleName -RoleId $guestActual), $guestActual }
    $guestExpText = if ($null -eq $guestExp.Value) { $guestExp.Value } else { '{0} ({1})' -f (Get-GuestRoleName -RoleId $guestExp.Value), $guestExp.Value }
    if ($null -ne $guestActual -and $guestExp.Found -and $null -ne $guestExp.Value) {
        $state = if (Test-SettingMatch -Actual $guestActual -Expected $guestExp.Value) { 'Pass' } else { 'Fail' }
        Add-Finding -Section $section -Setting 'Guest user access' -Value $guestActualText -Expected $guestExpText -State $state
    }
    else {
        Add-Comparison -Section $section -Setting 'Guest user access' -Actual $guestActualText -Expected $guestExpText -HasExpected:([bool]$guestExp.Found)
    }

    $pgp = Get-SafeProperty -InputObject $Policy -Name 'permissionGrantPoliciesAssigned'
    $pgpExp = Get-BaselineSetting -Baseline $Baseline -Name 'permissionGrantPoliciesAssigned'
    Add-Comparison -Section $section -Setting 'User consent policies (permission grant policies assigned)' -Actual $pgp -Expected $pgpExp.Value -HasExpected:([bool]$pgpExp.Found)

    $durp = Get-SafeProperty -InputObject $Policy -Name 'defaultUserRolePermissions'
    $roleSection = 'Default user role permissions'
    $roleChecks = @(
        @{ Name = 'allowedToCreateTenants'; Label = 'Users can create tenants' }
        @{ Name = 'allowedToCreateApps'; Label = 'Users can register applications' }
        @{ Name = 'allowedToCreateSecurityGroups'; Label = 'Users can create security groups' }
        @{ Name = 'allowedToReadOtherUsers'; Label = 'Users can read other users' }
        @{ Name = 'allowedToReadBitlockerKeysForOwnedDevice'; Label = 'Users can read BitLocker keys for owned devices' }
    )
    foreach ($c in $roleChecks) {
        $exp = Get-BaselineSetting -Baseline $Baseline -Name $c.Name -Child 'defaultUserRolePermissions'
        Add-Comparison -Section $roleSection -Setting $c.Label -Actual (Get-SafeProperty -InputObject $durp -Name $c.Name) -Expected $exp.Value -HasExpected:([bool]$exp.Found)
    }
    $rolePgp = Get-SafeProperty -InputObject $durp -Name 'permissionGrantPoliciesAssigned'
    if ($null -ne $rolePgp) {
        Add-Finding -Section $roleSection -Setting 'Permission grant policies assigned (default user role)' -Value $rolePgp -Expected '' -State 'Info'
    }
}

function Get-AuthenticationMethodFinding {
    param([object]$Policy)
    $section = 'Authentication methods policy'
    $configs = Get-SafeProperty -InputObject $Policy -Name 'authenticationMethodConfigurations'
    if ($null -eq $configs) {
        Add-Finding -Section $section -Setting 'Authentication method configurations' -Value 'Not returned' -Expected '' -State 'Unknown'
        return
    }
    foreach ($m in @($configs)) {
        $id = Get-SafeProperty -InputObject $m -Name 'id' -Default '(unknown)'
        $state = Get-SafeProperty -InputObject $m -Name 'state' -Default 'Unknown'
        Add-Finding -Section $section -Setting ([string]$id) -Value $state -Expected '' -State 'Info'
    }
    $migration = Get-SafeProperty -InputObject $Policy -Name 'policyMigrationState'
    if ($null -ne $migration) {
        Add-Finding -Section $section -Setting 'Policy migration state' -Value $migration -Expected '' -State 'Info'
    }
}

function Write-ReportMessage {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Console UI.')]
    param([string]$Message, [string]$Color = 'Gray', [switch]$Always)
    if ($script:SilentConsole -and -not $Always) { return }
    if ($script:UseColor) { Write-Host $Message -ForegroundColor $Color }
    else { Write-Host $Message }
}

function Write-ConsoleReport {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Console UI.')]
    param([Parameter(Mandatory)][object]$Result)
    if ($script:SilentConsole) { return }
    $sections = @($Result.Findings | ForEach-Object { $_.Section } | Select-Object -Unique)
    foreach ($s in $sections) {
        Write-ReportMessage -Message ''
        Write-ReportMessage -Message $s -Color $script:ColorSystem
        Write-ReportMessage -Message ('-' * $s.Length) -Color $script:ColorSystem
        foreach ($f in @($Result.Findings | Where-Object { $_.Section -eq $s })) {
            $color = switch ($f.State) {
                'Pass' { $script:ColorGood }
                'Fail' { $script:ColorBad }
                'Unknown' { $script:ColorWarn }
                default { $script:ColorInfo }
            }
            $line = '- {0} = {1}' -f $f.Setting, $f.Value
            if ($f.State -eq 'Fail') { $line += ' (recommended: {0})' -f $f.Expected }
            elseif ($f.State -eq 'Unknown' -and $f.Expected -and $f.Expected -ne 'No baseline') { $line += ' (recommended: {0})' -f $f.Expected }
            $line += ' [{0}]' -f $f.State
            Write-ReportMessage -Message $line -Color $color
        }
    }
    Write-ReportMessage -Message ''
    $sum = $Result.Summary
    Write-ReportMessage -Message ('Summary: {0} pass, {1} fail, {2} unknown, {3} info' -f $sum.Pass, $sum.Fail, $sum.Unknown, $sum.Info) -Color $(if ($sum.Fail -gt 0) { $script:ColorBad } else { $script:ColorGood })
    foreach ($d in @($Result.Diagnostics | ForEach-Object { $_ })) {
        Write-ReportMessage -Message ('Warning: {0}' -f $d) -Color $script:ColorWarn -Always
    }
}

function Resolve-OutputFile {
    param([string]$Path, [Parameter(Mandatory)][string]$Extension)
    $defaultName = 'graph-idauthpolicy-get-{0}.{1}' -f (Get-Date -Format 'yyyyMMdd-HHmmss'), $Extension
    if ([string]::IsNullOrWhiteSpace($Path)) {
        return (Join-Path -Path (Get-Location).ProviderPath -ChildPath $defaultName)
    }
    $full = $Path
    if (-not [System.IO.Path]::IsPathRooted($full)) { $full = Join-Path -Path (Get-Location).ProviderPath -ChildPath $full }
    $isDir = (Test-Path -LiteralPath $full -PathType Container) -or $Path.EndsWith('\') -or $Path.EndsWith('/')
    if ($isDir) { $full = Join-Path -Path $full -ChildPath $defaultName }
    $parent = Split-Path -Path $full -Parent
    if ($parent -and -not (Test-Path -LiteralPath $parent -PathType Container)) {
        $null = New-Item -Path $parent -ItemType Directory -Force
    }
    return $full
}

function ConvertTo-HtmlText {
    param([object]$Value)
    if ($null -eq $Value) { return '' }
    return [System.Net.WebUtility]::HtmlEncode([string]$Value)
}

function ConvertTo-HtmlReport {
    param([Parameter(Mandatory)][object]$Result)
    $sb = New-Object System.Text.StringBuilder
    $null = $sb.AppendLine('<!DOCTYPE html>')
    $null = $sb.AppendLine('<html><head><meta charset="utf-8"><title>Graph Identity Authorization Policy Check</title>')
    $null = $sb.AppendLine('<style>body{font-family:Segoe UI,Arial,sans-serif;margin:24px}table{border-collapse:collapse;width:100%;margin-bottom:18px}th,td{border:1px solid #ccc;padding:6px;text-align:left}th{background:#f0f0f0}.Pass{color:#107c10}.Fail{color:#c50f1f;font-weight:bold}.Unknown{color:#b8860b}.Info{color:#555}</style></head><body>')
    $null = $sb.AppendLine('<h1>Graph Identity Authorization Policy Check</h1>')
    $null = $sb.AppendLine(('<p>Script version {0} | Generated {1} | Account {2} | Tenant {3}</p>' -f (ConvertTo-HtmlText $Result.ScriptVersion), (ConvertTo-HtmlText $Result.GeneratedAt), (ConvertTo-HtmlText $Result.Account), (ConvertTo-HtmlText $Result.TenantId)))
    $null = $sb.AppendLine(('<p>Baseline: {0}</p>' -f (ConvertTo-HtmlText $Result.BaselineSource)))
    $sum = $Result.Summary
    $null = $sb.AppendLine(('<p>Summary: {0} pass, {1} fail, {2} unknown, {3} info</p>' -f $sum.Pass, $sum.Fail, $sum.Unknown, $sum.Info))
    foreach ($s in @($Result.Findings | ForEach-Object { $_.Section } | Select-Object -Unique)) {
        $null = $sb.AppendLine(('<h2>{0}</h2>' -f (ConvertTo-HtmlText $s)))
        $null = $sb.AppendLine('<table><tr><th>Setting</th><th>Value</th><th>Recommended</th><th>Result</th></tr>')
        foreach ($f in @($Result.Findings | Where-Object { $_.Section -eq $s })) {
            $null = $sb.AppendLine(('<tr><td>{0}</td><td>{1}</td><td>{2}</td><td class="{3}">{3}</td></tr>' -f (ConvertTo-HtmlText $f.Setting), (ConvertTo-HtmlText $f.Value), (ConvertTo-HtmlText $f.Expected), (ConvertTo-HtmlText $f.State)))
        }
        $null = $sb.AppendLine('</table>')
    }
    if ($Result.Diagnostics.Count -gt 0) {
        $null = $sb.AppendLine('<h2>Diagnostics</h2><ul>')
        foreach ($d in @($Result.Diagnostics | ForEach-Object { $_ })) { $null = $sb.AppendLine(('<li>{0}</li>' -f (ConvertTo-HtmlText $d))) }
        $null = $sb.AppendLine('</ul>')
    }
    $null = $sb.AppendLine('</body></html>')
    return $sb.ToString()
}

function Write-Utf8File {
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][AllowEmptyString()][string]$Content)
    [System.IO.File]::WriteAllText($Path, $Content, (New-Object System.Text.UTF8Encoding($true)))
}

function Test-GraphModule {
    $cmd = Get-Command -Name 'Invoke-MgGraphRequest' -ErrorAction SilentlyContinue
    if ($null -ne $cmd) { return $true }
    $mod = Get-Module -ListAvailable -Name 'Microsoft.Graph.Authentication' | Select-Object -First 1
    if ($null -eq $mod) { return $false }
    try { Import-Module -Name 'Microsoft.Graph.Authentication' -ErrorAction Stop }
    catch { return $false }
    return ($null -ne (Get-Command -Name 'Invoke-MgGraphRequest' -ErrorAction SilentlyContinue))
}

function Connect-GraphReadOnly {
    # Returns the Graph context. Uses an existing session; connects with the read-only Policy.Read.All scope otherwise.
    if (-not (Test-GraphModule)) {
        throw 'The Microsoft.Graph.Authentication module is not installed. Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
    }
    $context = Get-MgContext
    if ($null -eq $context -and -not $NoConnect) {
        Connect-MgGraph -Scopes 'Policy.Read.All' -NoWelcome -ErrorAction Stop | Out-Null
        $script:ConnectedByScript = $true
        $context = Get-MgContext
    }
    if ($null -eq $context) {
        throw 'Not connected to Microsoft Graph. Connect first (Connect-MgGraph -Scopes Policy.Read.All) or run without -NoConnect.'
    }
    return $context
}

function Get-GraphPolicy {
    param([Parameter(Mandatory)][string]$Uri)
    $response = Invoke-MgGraphRequest -Uri $Uri -Method GET -ErrorAction Stop
    return (Get-PolicyRoot -Response $response)
}

function Get-Baseline {
    if (-not [string]::IsNullOrWhiteSpace($BaselinePath)) {
        if (-not (Test-Path -LiteralPath $BaselinePath -PathType Leaf)) {
            throw ('Baseline file not found: {0}' -f $BaselinePath)
        }
        $resolved = (Resolve-Path -LiteralPath $BaselinePath).ProviderPath
        $text = [System.IO.File]::ReadAllText($resolved)
        $source = $resolved
    }
    else {
        $response = Invoke-WebRequest -Method GET -Uri $BaselineUrl -UseBasicParsing -TimeoutSec $TimeoutSeconds -ErrorAction Stop
        $text = $response.Content
        if ($text -is [byte[]]) { $text = [System.Text.Encoding]::UTF8.GetString($text) }
        $source = $BaselineUrl
    }
    if ([string]::IsNullOrWhiteSpace([string]$text)) { throw ('Baseline is empty: {0}' -f $source) }
    $baseline = ([string]$text).TrimStart([char]0xFEFF) | ConvertFrom-Json -ErrorAction Stop
    if ($null -eq $baseline) { throw ('Baseline could not be parsed: {0}' -f $source) }
    return @{ Baseline = $baseline; Source = $source }
}

#endregion Helpers

$script:SilentConsole = ($OutputMode -notin @('Console', 'Plain'))
$script:UseColor = ($OutputMode -eq 'Console')

if ($Debug) {
    try {
        Start-Transcript -Path '.\graph-idauthpolicy-get.txt' -Force -ErrorAction Stop | Out-Null
        $script:TranscriptStarted = $true
        Write-ReportMessage -Message 'Script activity logged at .\graph-idauthpolicy-get.txt'
    }
    catch {
        Write-ReportMessage -Message ('Could not start transcript: {0}' -f $_.Exception.Message) -Color $script:ColorWarn -Always
    }
}

$exitCode = 0
$stoppedByUser = $false
$diagnostics = New-Object 'System.Collections.Generic.List[string]'

try {
    Write-ReportMessage -Message ('Graph Identity Authorization Best Practice get script v{0} - Started' -f $script:ScriptVersion) -Color $script:ColorSystem

    Write-ReportMessage -Message 'Connect to MS Graph' -Color $script:ColorGood
    $graphContext = Connect-GraphReadOnly
    $account = [string](Get-SafeProperty -InputObject $graphContext -Name 'Account' -Default '')
    if ([string]::IsNullOrWhiteSpace($account)) { $account = [string](Get-SafeProperty -InputObject $graphContext -Name 'AppName' -Default '(application)') }
    $tenantId = [string](Get-SafeProperty -InputObject $graphContext -Name 'TenantId' -Default '')
    Write-ReportMessage -Message ('Connected account = {0}' -f $account) -Color $script:ColorGood

    $scopes = @(Get-SafeProperty -InputObject $graphContext -Name 'Scopes' -Default @())
    $authType = [string](Get-SafeProperty -InputObject $graphContext -Name 'AuthType' -Default '')
    if ($authType -notmatch 'App' -and $scopes.Count -gt 0) {
        $readable = @('Policy.Read.All', 'Policy.ReadWrite.Authorization', 'Policy.Read.AuthenticationMethod', 'Policy.ReadWrite.AuthenticationMethod')
        if (-not (@($scopes | Where-Object { $readable -contains $_ }).Count -gt 0)) {
            $diagnostics.Add(('The current Graph session scopes ({0}) may not include Policy.Read.All.' -f ($scopes -join ', ')))
        }
    }

    if ($Prompt) {
        do {
            $response = Read-Host -Prompt 'Is this correct? [Y/N]'
        } until (-not [string]::IsNullOrEmpty($response))
        if ($response -ine 'Y') {
            if ($script:ConnectedByScript) { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null }
            Write-ReportMessage -Message '[001] Stopped at user request. Re-run the script to use a different account or tenant.' -Color $script:ColorWarn -Always
            $exitCode = 1
            $stoppedByUser = $true
        }
    }

    if (-not $stoppedByUser) {
        Write-ReportMessage -Message 'Get Identity Authorization Best Practice policy from CIAOPS Best Practice repo' -Color $script:ColorGood
        $baseline = $null
        $baselineSource = ''
        try {
            $bl = Get-Baseline
            $baseline = $bl.Baseline
            $baselineSource = $bl.Source
        }
        catch {
            $baselineSource = 'Unavailable'
            $diagnostics.Add(('[003] Could not load the best practice baseline: {0}. Settings are reported without comparison.' -f $_.Exception.Message))
        }

        Write-ReportMessage -Message 'Get Entra authorization policy' -Color $script:ColorGood
        $authPolicy = $null
        try {
            $authPolicy = Get-GraphPolicy -Uri 'https://graph.microsoft.com/v1.0/policies/authorizationPolicy'
        }
        catch {
            throw ('[004] Could not read the authorization policy: {0}' -f $_.Exception.Message)
        }
        if ($null -eq $authPolicy) { throw '[004] The authorization policy response was empty.' }
        Get-AuthorizationFinding -Policy $authPolicy -Baseline $baseline

        $authMethods = $null
        if (-not $SkipAuthenticationMethods) {
            Write-ReportMessage -Message 'Get Entra authentication methods policy' -Color $script:ColorGood
            try {
                $authMethods = Get-GraphPolicy -Uri 'https://graph.microsoft.com/v1.0/policies/authenticationMethodsPolicy'
                Get-AuthenticationMethodFinding -Policy $authMethods
            }
            catch {
                $diagnostics.Add(('[005] Could not read the authentication methods policy: {0}' -f $_.Exception.Message))
                Add-Finding -Section 'Authentication methods policy' -Setting 'Authentication methods policy' -Value 'Unavailable' -Expected '' -State 'Unknown'
            }
        }

        $findings = @($script:Findings.ToArray())
        $summary = [pscustomobject][ordered]@{
            Pass    = @($findings | Where-Object { $_.State -eq 'Pass' }).Count
            Fail    = @($findings | Where-Object { $_.State -eq 'Fail' }).Count
            Unknown = @($findings | Where-Object { $_.State -eq 'Unknown' }).Count
            Info    = @($findings | Where-Object { $_.State -eq 'Info' }).Count
        }
        $result = [pscustomobject][ordered]@{
            ScriptName                  = 'graph-idauthpolicy-get.ps1'
            ScriptVersion               = $script:ScriptVersion
            GeneratedAt                 = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
            Account                     = $account
            TenantId                    = $tenantId
            BaselineSource              = $baselineSource
            Summary                     = $summary
            Findings                    = $findings
            Diagnostics                 = @($diagnostics)
            AuthorizationPolicy         = $authPolicy
            AuthenticationMethodsPolicy = $authMethods
        }

        switch ($OutputMode) {
            { $_ -in @('Console', 'Plain') } { Write-ConsoleReport -Result $result }
            'Json' {
                $file = Resolve-OutputFile -Path $OutputPath -Extension 'json'
                Write-Utf8File -Path $file -Content ($result | ConvertTo-Json -Depth 10)
                Write-Output ('JSON report written to {0}' -f $file)
            }
            'Csv' {
                $file = Resolve-OutputFile -Path $OutputPath -Extension 'csv'
                $rows = @($findings | Select-Object Section, Setting, Value, Expected, State)
                foreach ($d in $diagnostics) {
                    $rows += [pscustomobject]@{ Section = 'Diagnostics'; Setting = 'Warning'; Value = $d; Expected = ''; State = 'Unknown' }
                }
                $csv = $rows | ConvertTo-Csv -NoTypeInformation
                Write-Utf8File -Path $file -Content (($csv -join [Environment]::NewLine) + [Environment]::NewLine)
                Write-Output ('CSV report written to {0}' -f $file)
            }
            'Html' {
                $file = Resolve-OutputFile -Path $OutputPath -Extension 'html'
                Write-Utf8File -Path $file -Content (ConvertTo-HtmlReport -Result $result)
                Write-Output ('HTML report written to {0}' -f $file)
            }
        }

        if ($OutputMode -eq 'Object' -or $PassThru) { Write-Output $result }

        Write-ReportMessage -Message ('Graph Identity Authorization Best Practice get script v{0} - Finished' -f $script:ScriptVersion) -Color $script:ColorSystem

        if ($FailOnDeviation -and $summary.Fail -gt 0) { $exitCode = 2 }
    }
}
catch {
    Write-ReportMessage -Message ('[002] {0}' -f $_.Exception.Message) -Color $script:ColorBad -Always
    $exitCode = 1
}
finally {
    if ($script:TranscriptStarted) { Stop-Transcript -ErrorAction SilentlyContinue | Out-Null }
}

if ($exitCode -ne 0) { exit $exitCode }
