<#
.SYNOPSIS
    Report, and optionally block, direct sign-in to Exchange Online shared mailboxes.

.DESCRIPTION
    Lists every Exchange Online shared mailbox and checks whether the linked Microsoft Entra ID
    user account is enabled for sign-in. Microsoft recommends blocking sign-in for the account
    behind a shared mailbox so that nobody can sign in to it directly.

    By default the script only reports (read-only). With -Block it disables sign-in
    (accountEnabled = false) for each shared mailbox account that is still enabled. Every change
    is guarded by ShouldProcess, so -WhatIf shows what would change and -Confirm asks before each
    change. Accounts that are already blocked are skipped, so running -Block again makes no
    further changes.

    The retired AzureAD module used by v1.0 is replaced by Microsoft Graph REST calls through
    Invoke-MgGraphRequest (Microsoft.Graph.Authentication module). Each shared mailbox is matched
    to its Entra ID user by ExternalDirectoryObjectId, falling back to UserPrincipalName (and then
    PrimarySmtpAddress) when the object ID is missing. Shared mailboxes without a matching Entra ID
    user are reported as UserNotFound and do not stop the run.

    Sessions: an existing Exchange Online session and an existing Microsoft Graph session are
    reused and left connected. The script connects only when no session exists, and disconnects
    only the sessions it opened itself (unless -KeepConnected is used).

    One result object per shared mailbox is written to the pipeline (or to a CSV file with
    -CsvPath). Progress and summary messages use the information stream; hide them with
    -InformationAction SilentlyContinue.

.PARAMETER Block
    Disable sign-in for shared mailbox accounts that are still enabled. Without -Block the script
    is read-only. This replaces the hardcoded $secure variable in v1.0.

.PARAMETER Identity
    Limit the run to one or more shared mailboxes, matched against UserPrincipalName,
    PrimarySmtpAddress, Alias, DisplayName or ExternalDirectoryObjectId. Omit to check every
    shared mailbox.

.PARAMETER CsvPath
    Write the result objects to this CSV file (UTF-8). The parent directory must already exist.
    The file is not written when -WhatIf is used.

.PARAMETER NoConnect
    Never sign in. Use only existing Exchange Online and Microsoft Graph sessions and stop with
    exit code 1 if either is missing.

.PARAMETER KeepConnected
    Leave sessions that this script opened connected when it finishes.

.PARAMETER FailOnUnblocked
    Exit with code 2 when the run completes without errors but one or more shared mailbox
    accounts still allow sign-in (useful for scheduled checks).

.EXAMPLE
    .\o365-exo-sharedblock.ps1
    Reports the sign-in state of every shared mailbox. Nothing is changed.

.EXAMPLE
    .\o365-exo-sharedblock.ps1 -Block -WhatIf
    Shows which shared mailbox accounts would be blocked. Nothing is changed.

.EXAMPLE
    .\o365-exo-sharedblock.ps1 -Block -Confirm:$false
    Blocks sign-in for every shared mailbox account that is still enabled, without prompting.

.EXAMPLE
    .\o365-exo-sharedblock.ps1 -Identity info@contoso.com -CsvPath .\shared.csv
    Reports one shared mailbox and writes the result to a CSV file.

.EXAMPLE
    .\o365-exo-sharedblock.ps1 -NoConnect -FailOnUnblocked -InformationAction SilentlyContinue
    Uses existing sessions only and exits 2 if any shared mailbox still allows sign-in.

.OUTPUTS
    PSCustomObject with DisplayName, UserPrincipalName, PrimarySmtpAddress,
    ExternalDirectoryObjectId, UserId, UserPrincipalNameInEntra, AccountEnabled, LookupMethod,
    Status and Detail.

    Status values:
      AlreadyBlocked     - sign-in is already disabled (accountEnabled = false)
      SignInEnabled      - sign-in is enabled (report mode)
      WouldBlock         - sign-in is enabled and -Block -WhatIf was used
      Blocked            - sign-in was disabled and the read-back confirmed accountEnabled = false
      Declined           - the confirmation prompt was declined; nothing was changed
      VerificationFailed - the update was sent but the read-back did not show accountEnabled = false
      UserNotFound       - no matching Entra ID user, or no identifier to look one up
      Failed             - the Graph lookup, update or read-back failed

.NOTES
    Author: CIAOPS
    Version: 2.0
    Requires: PowerShell 5.1 or PowerShell 7+, ExchangeOnlineManagement,
    Microsoft.Graph.Authentication.
    Permissions: Exchange Online recipient read access. Microsoft Graph User.Read.All for
    reporting, and User.ReadWrite.All (delegated) or the User.ReadWrite.All application
    permission when -Block changes an account. Directory.Read.All also allows reading users.

.LINK
    https://github.com/directorcia/Office365/wiki/Shared-Mailbox-Sign-In-Block

.LINK
    https://github.com/directorcia/Office365/blob/master/o365-exo-sharedblock.ps1

.LINK
    https://learn.microsoft.com/en-us/microsoft-365/admin/email/about-shared-mailboxes
#>

#Requires -Version 5.1
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [switch]$Block,

    [ValidateNotNullOrEmpty()]
    [string[]]$Identity,

    [ValidateNotNullOrEmpty()]
    [string]$CsvPath,

    [switch]$NoConnect,

    [switch]$KeepConnected,

    [switch]$FailOnUnblocked
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:ScriptVersion = '2.0'
$script:ExoConnectedByScript = $false
$script:GraphConnectedByScript = $false
$script:GraphRoot = 'https://graph.microsoft.com/v1.0'
$script:UserSelect = '?$select=id,displayName,userPrincipalName,accountEnabled'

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

function ConvertTo-NullableBool {
    param([object]$Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [bool]) { return $Value }
    $text = ([string]$Value).Trim()
    if ($text -ieq 'true') { return $true }
    if ($text -ieq 'false') { return $false }
    return $null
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

function Import-RequiredModule {
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][string]$ProbeCommand)
    if ($null -ne (Get-Command -Name $ProbeCommand -ErrorAction SilentlyContinue)) { return }
    if ($null -eq (Get-Module -ListAvailable -Name $Name | Select-Object -First 1)) {
        throw "The $Name module is not installed. Install it with: Install-Module $Name -Scope CurrentUser"
    }
    Import-Module -Name $Name -ErrorAction Stop
}

function Test-ExoSession {
    $cmd = Get-Command -Name 'Get-ConnectionInformation' -ErrorAction SilentlyContinue
    if ($null -ne $cmd) {
        $connections = @(Get-ConnectionInformation -ErrorAction SilentlyContinue | Where-Object {
                [string](Get-SafeProperty -InputObject $_ -Name 'State' -Default '') -eq 'Connected' -and
                [string](Get-SafeProperty -InputObject $_ -Name 'ConnectionUri' -Default 'outlook.office365.com') -notmatch 'compliance|protection'
            })
        return ($connections.Count -gt 0)
    }
    try { $null = Get-OrganizationConfig -ErrorAction Stop; return $true } catch { return $false }
}

function Connect-ExoSession {
    Import-RequiredModule -Name 'ExchangeOnlineManagement' -ProbeCommand 'Get-EXOMailbox'
    if (Test-ExoSession) {
        Write-Verbose 'Reusing the existing Exchange Online session.'
        return
    }
    if ($NoConnect) {
        throw 'Not connected to Exchange Online and -NoConnect was specified. Connect first (for example Connect-ExchangeOnline) or omit -NoConnect.'
    }
    Write-InfoMessage 'Connecting to Exchange Online...'
    Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
    $script:ExoConnectedByScript = $true
}

function Get-GraphScopeList {
    param([object]$Context)
    return @(Get-SafeProperty -InputObject $Context -Name 'Scopes' -Default @() | ForEach-Object { [string]$_ })
}

function Test-GraphScopeSufficient {
    # Delegated sessions list their scopes. App-only sessions usually list none; permissions are then
    # enforced by Graph and surfaced as HTTP 403.
    param([object]$Context, [switch]$NeedWrite)
    $authType = [string](Get-SafeProperty -InputObject $Context -Name 'AuthType' -Default '')
    $scopes = @(Get-GraphScopeList -Context $Context)
    if ($authType -match 'App' -or $scopes.Count -eq 0) { return $true }
    $readScopes = @('User.Read.All', 'User.ReadWrite.All', 'Directory.Read.All', 'Directory.ReadWrite.All')
    $writeScopes = @('User.ReadWrite.All', 'Directory.ReadWrite.All', 'User.EnableDisableAccount.All')
    $needed = if ($NeedWrite) { $writeScopes } else { $readScopes }
    return (@($scopes | Where-Object { $needed -contains $_ }).Count -gt 0)
}

function Connect-GraphSession {
    param([switch]$NeedWrite)
    Import-RequiredModule -Name 'Microsoft.Graph.Authentication' -ProbeCommand 'Invoke-MgGraphRequest'
    $requiredScope = if ($NeedWrite) { 'User.ReadWrite.All' } else { 'User.Read.All' }
    $context = Get-MgContext -ErrorAction SilentlyContinue
    if ($null -ne $context) {
        if (Test-GraphScopeSufficient -Context $context -NeedWrite:$NeedWrite) {
            Write-Verbose 'Reusing the existing Microsoft Graph session.'
            return $context
        }
        # Never replace a caller's session. Graph enforces permissions and a missing permission is reported per mailbox.
        Write-Warning "The existing Microsoft Graph session does not list $requiredScope. It is reused anyway; lookups fail with HTTP 403 if the permission is missing. Reconnect with Connect-MgGraph -Scopes $requiredScope if needed."
        return $context
    }
    elseif ($NoConnect) {
        throw "Not connected to Microsoft Graph and -NoConnect was specified. Connect first (Connect-MgGraph -Scopes $requiredScope) or omit -NoConnect."
    }
    Write-InfoMessage "Connecting to Microsoft Graph ($requiredScope)..."
    Connect-MgGraph -Scopes $requiredScope -NoWelcome -ErrorAction Stop | Out-Null
    $script:GraphConnectedByScript = $true
    $context = Get-MgContext -ErrorAction SilentlyContinue
    if ($null -eq $context) { throw 'Microsoft Graph sign-in did not create a session. Connect first (Connect-MgGraph -Scopes ' + $requiredScope + ') or use -NoConnect with an existing session.' }
    return $context
}

function Disconnect-ScriptSession {
    if ($KeepConnected) { return }
    if ($script:ExoConnectedByScript) {
        try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop | Out-Null }
        catch { Write-Verbose "Disconnect-ExchangeOnline failed: $($_.Exception.Message)" }
        $script:ExoConnectedByScript = $false
    }
    if ($script:GraphConnectedByScript) {
        try { Disconnect-MgGraph -ErrorAction Stop | Out-Null }
        catch { Write-Verbose "Disconnect-MgGraph failed: $($_.Exception.Message)" }
        $script:GraphConnectedByScript = $false
    }
}

function Get-SharedMailboxList {
    $properties = @('DisplayName', 'Alias', 'UserPrincipalName', 'PrimarySmtpAddress', 'ExternalDirectoryObjectId', 'RecipientTypeDetails')
    if ($null -ne (Get-Command -Name 'Get-EXOMailbox' -ErrorAction SilentlyContinue)) {
        return @(Get-EXOMailbox -RecipientTypeDetails SharedMailbox -ResultSize Unlimited -Properties $properties -ErrorAction Stop)
    }
    return @(Get-Mailbox -RecipientTypeDetails SharedMailbox -ResultSize Unlimited -ErrorAction Stop)
}

function Test-IdentityMatch {
    param([object]$Mailbox, [string[]]$Values)
    $candidates = @('UserPrincipalName', 'PrimarySmtpAddress', 'Alias', 'DisplayName', 'ExternalDirectoryObjectId') |
        ForEach-Object { [string](Get-SafeProperty -InputObject $Mailbox -Name $_ -Default '') }
    foreach ($value in $Values) {
        foreach ($candidate in $candidates) {
            if ($candidate -and $candidate -ieq $value.Trim()) { return $true }
        }
    }
    return $false
}

function Get-UserLookupCandidate {
    # Ordered lookup keys: ExternalDirectoryObjectId (GUID), then UPN, then primary SMTP address.
    param([object]$Mailbox)
    $candidates = New-Object 'System.Collections.Generic.List[object]'
    $objectId = ([string](Get-SafeProperty -InputObject $Mailbox -Name 'ExternalDirectoryObjectId' -Default '')).Trim()
    $parsed = [guid]::Empty
    if ($objectId -and [guid]::TryParse($objectId, [ref]$parsed) -and $parsed -ne [guid]::Empty) {
        $candidates.Add([pscustomobject]@{ Method = 'ExternalDirectoryObjectId'; Key = $parsed.ToString() })
    }
    foreach ($name in @('UserPrincipalName', 'PrimarySmtpAddress')) {
        $value = ([string](Get-SafeProperty -InputObject $Mailbox -Name $name -Default '')).Trim()
        if ($value -and -not (@($candidates | ForEach-Object { $_.Key }) -contains $value)) {
            $candidates.Add([pscustomobject]@{ Method = $name; Key = $value })
        }
    }
    return , $candidates
}

function Find-EntraUser {
    # Returns @{ User; Method; NotFound; Error }. 404 moves on to the next key; other errors stop.
    param([Parameter(Mandatory)][AllowEmptyCollection()][System.Collections.Generic.List[object]]$Candidates)
    $notFoundKeys = New-Object 'System.Collections.Generic.List[string]'
    foreach ($candidate in $Candidates) {
        $uri = $script:GraphRoot + '/users/' + [uri]::EscapeDataString($candidate.Key) + $script:UserSelect
        try {
            $user = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
            if ($null -ne $user -and (Get-SafeProperty -InputObject $user -Name 'id')) {
                return @{ User = $user; Method = $candidate.Method; NotFound = $false; Error = $null }
            }
            $notFoundKeys.Add("$($candidate.Method) '$($candidate.Key)'")
        }
        catch {
            $status = Get-GraphErrorStatus -ErrorRecord $_
            if ($status -eq 404) {
                $notFoundKeys.Add("$($candidate.Method) '$($candidate.Key)'")
                continue
            }
            $message = $_.Exception.Message
            if ($status -eq 403) { $message = "HTTP 403 Forbidden. The Graph session lacks permission to read users (User.Read.All). $message" }
            return @{ User = $null; Method = $candidate.Method; NotFound = $false; Error = $message }
        }
    }
    $detail = if ($notFoundKeys.Count -gt 0) { 'No Entra ID user found for ' + ($notFoundKeys -join ', ') } else { 'The shared mailbox has no ExternalDirectoryObjectId, UserPrincipalName or PrimarySmtpAddress.' }
    return @{ User = $null; Method = ''; NotFound = $true; Error = $detail }
}

function ConvertTo-MailboxResult {
    param(
        [object]$Mailbox,
        [object]$User,
        [AllowNull()][object]$AccountEnabled,
        [string]$LookupMethod = '',
        [Parameter(Mandatory)][string]$Status,
        [string]$Detail = ''
    )
    return [pscustomobject][ordered]@{
        DisplayName              = [string](Get-SafeProperty -InputObject $Mailbox -Name 'DisplayName' -Default '')
        UserPrincipalName        = [string](Get-SafeProperty -InputObject $Mailbox -Name 'UserPrincipalName' -Default '')
        PrimarySmtpAddress       = [string](Get-SafeProperty -InputObject $Mailbox -Name 'PrimarySmtpAddress' -Default '')
        ExternalDirectoryObjectId = [string](Get-SafeProperty -InputObject $Mailbox -Name 'ExternalDirectoryObjectId' -Default '')
        UserId                   = [string](Get-SafeProperty -InputObject $User -Name 'id' -Default '')
        UserPrincipalNameInEntra = [string](Get-SafeProperty -InputObject $User -Name 'userPrincipalName' -Default '')
        AccountEnabled           = $AccountEnabled
        LookupMethod             = $LookupMethod
        Status                   = $Status
        Detail                   = $Detail
    }
}

function Invoke-EntraUserSignInBlock {
    param([Parameter(Mandatory)][string]$UserId)
    $uri = $script:GraphRoot + '/users/' + [uri]::EscapeDataString($UserId)
    $body = @{ accountEnabled = $false } | ConvertTo-Json -Compress
    $null = Invoke-MgGraphRequest -Method PATCH -Uri $uri -Body $body -ContentType 'application/json' -ErrorAction Stop
}

function Get-EntraUserAccountEnabled {
    param([Parameter(Mandatory)][string]$UserId)
    $uri = $script:GraphRoot + '/users/' + [uri]::EscapeDataString($UserId) + $script:UserSelect
    $user = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
    return (ConvertTo-NullableBool -Value (Get-SafeProperty -InputObject $user -Name 'accountEnabled'))
}

#endregion Helpers

$exitCode = 0
$results = New-Object 'System.Collections.Generic.List[object]'

try {
    Write-InfoMessage "Shared mailbox sign-in check v$($script:ScriptVersion) - started"
    $mode = if ($Block) { 'Block' } else { 'Report' }
    Write-InfoMessage "Mode: $mode"

    Connect-ExoSession
    $null = Connect-GraphSession -NeedWrite:([bool]$Block)

    Write-InfoMessage 'Getting shared mailboxes'
    try { $mailboxes = @(Get-SharedMailboxList) }
    catch { throw "Could not read shared mailboxes from Exchange Online: $($_.Exception.Message)" }

    if ($PSBoundParameters.ContainsKey('Identity')) {
        $mailboxes = @($mailboxes | Where-Object { Test-IdentityMatch -Mailbox $_ -Values $Identity })
        if ($mailboxes.Count -eq 0) {
            Write-Warning "No shared mailbox matched -Identity: $($Identity -join ', ')"
        }
    }
    Write-InfoMessage "Shared mailboxes to check: $($mailboxes.Count)"

    foreach ($mailbox in $mailboxes) {
        $label = [string](Get-SafeProperty -InputObject $mailbox -Name 'DisplayName' -Default '')
        $upn = [string](Get-SafeProperty -InputObject $mailbox -Name 'UserPrincipalName' -Default '')
        if (-not $upn) { $upn = [string](Get-SafeProperty -InputObject $mailbox -Name 'PrimarySmtpAddress' -Default '') }
        if ($upn) { $label = "$label [$upn]" }

        $candidates = Get-UserLookupCandidate -Mailbox $mailbox
        $lookup = Find-EntraUser -Candidates $candidates
        if ($lookup.Error -and -not $lookup.NotFound) {
            $results.Add((ConvertTo-MailboxResult -Mailbox $mailbox -User $null -AccountEnabled $null -LookupMethod $lookup.Method -Status 'Failed' -Detail $lookup.Error))
            Write-Warning "$label - lookup failed: $($lookup.Error)"
            continue
        }
        if ($lookup.NotFound) {
            $results.Add((ConvertTo-MailboxResult -Mailbox $mailbox -User $null -AccountEnabled $null -Status 'UserNotFound' -Detail $lookup.Error))
            Write-Warning "$label - $($lookup.Error)"
            continue
        }

        $user = $lookup.User
        $userId = [string](Get-SafeProperty -InputObject $user -Name 'id')
        $enabled = ConvertTo-NullableBool -Value (Get-SafeProperty -InputObject $user -Name 'accountEnabled')

        if ($null -eq $enabled) {
            $results.Add((ConvertTo-MailboxResult -Mailbox $mailbox -User $user -AccountEnabled $null -LookupMethod $lookup.Method -Status 'Failed' -Detail 'Microsoft Graph did not return accountEnabled for this user.'))
            Write-Warning "$label - accountEnabled was not returned by Microsoft Graph."
            continue
        }

        if (-not $enabled) {
            $results.Add((ConvertTo-MailboxResult -Mailbox $mailbox -User $user -AccountEnabled $false -LookupMethod $lookup.Method -Status 'AlreadyBlocked' -Detail 'Sign-in is already disabled.'))
            Write-InfoMessage "$label - Direct Login = False (AlreadyBlocked)"
            continue
        }

        if (-not $Block) {
            $results.Add((ConvertTo-MailboxResult -Mailbox $mailbox -User $user -AccountEnabled $true -LookupMethod $lookup.Method -Status 'SignInEnabled' -Detail 'Sign-in is enabled. Use -Block to disable it.'))
            Write-InfoMessage "$label - Direct Login = True (SignInEnabled)"
            continue
        }

        $whatIfBefore = [bool]$WhatIfPreference
        $approved = $false
        try {
            $approved = $PSCmdlet.ShouldProcess($label, 'Block sign-in (set accountEnabled = false)')
        }
        catch {
            $results.Add((ConvertTo-MailboxResult -Mailbox $mailbox -User $user -AccountEnabled $true -LookupMethod $lookup.Method -Status 'Declined' -Detail "Confirmation was not possible: $($_.Exception.Message)"))
            continue
        }
        if (-not $approved) {
            $status = if ($whatIfBefore -or [bool]$WhatIfPreference) { 'WouldBlock' } else { 'Declined' }
            $results.Add((ConvertTo-MailboxResult -Mailbox $mailbox -User $user -AccountEnabled $true -LookupMethod $lookup.Method -Status $status -Detail 'No change was made.'))
            continue
        }

        try {
            Invoke-EntraUserSignInBlock -UserId $userId
        }
        catch {
            $results.Add((ConvertTo-MailboxResult -Mailbox $mailbox -User $user -AccountEnabled $true -LookupMethod $lookup.Method -Status 'Failed' -Detail "Could not block sign-in: $($_.Exception.Message)"))
            Write-Warning "$label - could not block sign-in: $($_.Exception.Message)"
            continue
        }

        try {
            $after = Get-EntraUserAccountEnabled -UserId $userId
        }
        catch {
            $results.Add((ConvertTo-MailboxResult -Mailbox $mailbox -User $user -AccountEnabled $null -LookupMethod $lookup.Method -Status 'VerificationFailed' -Detail "Sign-in block was sent but could not be verified: $($_.Exception.Message)"))
            Write-Warning "$label - could not verify the sign-in block: $($_.Exception.Message)"
            continue
        }
        if ($after -eq $false) {
            $results.Add((ConvertTo-MailboxResult -Mailbox $mailbox -User $user -AccountEnabled $false -LookupMethod $lookup.Method -Status 'Blocked' -Detail 'Sign-in disabled and verified.'))
            Write-InfoMessage "$label - *** SECURED - Direct Login = False (Blocked)"
        }
        else {
            $results.Add((ConvertTo-MailboxResult -Mailbox $mailbox -User $user -AccountEnabled $after -LookupMethod $lookup.Method -Status 'VerificationFailed' -Detail 'The read-back did not show accountEnabled = false.'))
            Write-Warning "$label - the read-back did not confirm that sign-in is blocked."
        }
    }

    $rows = @($results.ToArray())
    $summary = [ordered]@{}
    foreach ($row in $rows) {
        if (-not $summary.Contains($row.Status)) { $summary[$row.Status] = 0 }
        $summary[$row.Status]++
    }
    $summaryText = (@($summary.Keys | ForEach-Object { "$_=$($summary[$_])" }) -join ', ')
    if (-not $summaryText) { $summaryText = 'none' }
    Write-InfoMessage "Shared mailboxes checked: $($rows.Count); $summaryText"

    if ($PSBoundParameters.ContainsKey('CsvPath')) {
        $fullCsv = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($CsvPath)
        $parent = Split-Path -Path $fullCsv -Parent
        if ($parent -and -not (Test-Path -LiteralPath $parent -PathType Container)) {
            throw "The folder for -CsvPath does not exist: $parent"
        }
        if (-not $WhatIfPreference) {
            $csv = @($rows | ConvertTo-Csv -NoTypeInformation)
            if ($rows.Count -eq 0) {
                $csv = @((ConvertTo-MailboxResult -Mailbox $null -User $null -AccountEnabled $null -Status '' | ConvertTo-Csv -NoTypeInformation)[0])
            }
            [System.IO.File]::WriteAllLines($fullCsv, [string[]]$csv, (New-Object System.Text.UTF8Encoding($true)))
            Write-InfoMessage "CSV report written to $fullCsv"
        }
    }

    foreach ($row in $rows) { Write-Output $row }

    $errorStatuses = @('Failed', 'UserNotFound', 'VerificationFailed')
    $unblockedStatuses = @('SignInEnabled', 'WouldBlock', 'Declined')
    if (@($rows | Where-Object { $errorStatuses -contains $_.Status }).Count -gt 0) { $exitCode = 1 }
    elseif ($FailOnUnblocked -and @($rows | Where-Object { $unblockedStatuses -contains $_.Status }).Count -gt 0) { $exitCode = 2 }

    Write-InfoMessage "Shared mailbox sign-in check v$($script:ScriptVersion) - finished"
}
catch {
    Write-Error -Message $_.Exception.Message -ErrorAction Continue
    $exitCode = 1
}
finally {
    Disconnect-ScriptSession
}

if ($exitCode -ne 0) { exit $exitCode }
