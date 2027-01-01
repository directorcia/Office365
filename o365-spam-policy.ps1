<#
.SYNOPSIS
    Creates or updates a custom Exchange Online anti-spam policy and its rule so they match the CIAOPS settings.

.DESCRIPTION
    Creates the anti-spam (hosted content filter) policy named by -PolicyName (default: 'Configured
    Policy') and the anti-spam rule named by -RuleName (default: 'Configured Recipients') when they
    do not exist, as earlier versions did. When they already exist, version 2.0 reads them, compares
    each setting with the desired value and changes only the settings that differ, so running the
    script again makes no changes once the policy and rule are compliant. Earlier versions always
    called New-HostedContentFilterPolicy and New-HostedContentFilterRule, which failed when the
    policy or rule already existed.

    Desired policy settings (the 15 ASF settings are Off; all other values are unchanged from earlier versions):
      BulkSpamAction                       MoveToJmf
      BulkThreshold                        7
      HighConfidenceSpamAction             MoveToJmf
      InlineSafetyTipsEnabled              True
      MarkAsSpamBulkMail                   On
      IncreaseScoreWithImageLinks          Off
      IncreaseScoreWithNumericIps          Off
      IncreaseScoreWithRedirectToOtherPort Off
      IncreaseScoreWithBizOrInfoUrls       Off
      MarkAsSpamEmptyMessages              Off
      MarkAsSpamJavaScriptInHtml           Off
      MarkAsSpamFramesInHtml               Off
      MarkAsSpamObjectTagsInHtml           Off
      MarkAsSpamEmbedTagsInHtml            Off
      MarkAsSpamFormTagsInHtml             Off
      MarkAsSpamWebBugsInHtml              Off
      MarkAsSpamSensitiveWordList          Off
      MarkAsSpamSpfRecordHardFail          Off
      MarkAsSpamFromAddressAuthFail        Off
      MarkAsSpamNdrBackscatter             Off
      PhishSpamAction                      MoveToJmf
      SpamAction                           MoveToJmf
      ZAP                                  True
    Desired rule settings (unchanged from earlier versions):
      HostedContentFilterPolicy            the policy named by -PolicyName
      RecipientDomainIs                    the domains in -RecipientDomain (required; no default)
      State                                Enabled

    Earlier versions passed -ZapEnabled $true, which is not a parameter of
    New-HostedContentFilterPolicy. Zero-hour auto purge for anti-spam policies is controlled by
    -SpamZapEnabled and -PhishZapEnabled. Version 2.0 applies the earlier ZAP value (True) to both,
    or to -ZapEnabled if a connected service still offers that parameter.

    The four IncreaseScoreWith* settings and the eleven MarkAsSpam* settings other than
    MarkAsSpamBulkMail are Advanced Spam Filter (ASF) settings. All 15 ASF settings are Off,
    following Microsoft's recommendation to leave ASF settings Off, as in the Standard and Strict
    preset security policies. MarkAsSpamBulkMail is not an ASF setting and remains On.

    Every change goes through ShouldProcess (ConfirmImpact Medium), so -WhatIf shows what would
    change without changing anything and -Confirm asks before each change. After a real change the
    policy or rule is read again. If a setting still differs, the result is VerificationFailed and
    the exit code is 2. If the policy could not be created, the rule is not created.

    Results: AlreadyCompliant, Updated or Created after a run that changed or checked the tenant;
    WouldCreate or WouldUpdate with -WhatIf; Declined when a confirmation is declined; NotApplicable
    for a setting the connected service does not support; Failed when a read or change fails;
    VerificationFailed when the read-back does not match.

    With -PassThru the script returns one object per setting of the policy and of the rule, with the
    value before the run, the desired value, the value read back after the run and the result.
    Progress is written to the information stream; hide it with -InformationAction SilentlyContinue.

    Sessions: an existing Exchange Online session is reused and left connected. The script connects
    (Connect-ExchangeOnline) only when no session exists, and disconnects only a session it opened
    itself, unless -KeepConnected is used. The script never prompts.

.PARAMETER PolicyName
    Name of the anti-spam policy. Default: 'Configured Policy'.

.PARAMETER RuleName
    Name of the anti-spam rule. Default: 'Configured Recipients'.

.PARAMETER RecipientDomain
    Required. Recipient domains for the rule (RecipientDomainIs). There is no default value.
    Use the accepted domains of your tenant. If -RecipientDomain is omitted, the script stops
    with exit code 1 before connecting to Exchange Online, without prompting. If a domain is not
    an accepted domain of the tenant, the script writes a warning.

.PARAMETER PassThru
    Return one object per policy and rule setting.

.PARAMETER LogPath
    Write the progress messages to this log file (UTF-8 with BOM, timestamped lines). An existing
    file is not overwritten unless -Force is used.

.PARAMETER Force
    Allow -LogPath to overwrite an existing file.

.PARAMETER NoConnect
    Never sign in. Use only an existing Exchange Online session and stop with exit code 1 if there is none.

.PARAMETER KeepConnected
    Leave an Exchange Online session that this script opened connected when it finishes.

.EXAMPLE
    .\o365-spam-policy.ps1 -RecipientDomain contoso.com -WhatIf -PassThru
    Shows whether the policy and rule would be created or updated for the required recipient
    domain contoso.com, without changing anything, and returns one object per setting.

.EXAMPLE
    .\o365-spam-policy.ps1 -RecipientDomain contoso.com, contoso.com.au -PassThru
    Creates or updates the policy and rule and returns one object per setting.

.EXAMPLE
    .\o365-spam-policy.ps1 -PolicyName 'CIAOPS Spam' -RuleName 'CIAOPS Spam Rule' -RecipientDomain contoso.com -Confirm
    Asks for confirmation before each change.

.EXAMPLE
    .\o365-spam-policy.ps1 -RecipientDomain contoso.com -NoConnect -PassThru -InformationAction SilentlyContinue
    Runs in an existing Exchange Online session without prompting, which suits a non-interactive
    or headless run. -RecipientDomain must be supplied.

.OUTPUTS
    With -PassThru: PSCustomObject with ObjectType, Name, Setting, CurrentValue, DesiredValue,
    FinalValue, Compliant, Result and Detail.

.NOTES
    Author: CIAOPS
    Version: 2.0
    Requires: PowerShell 5.1 or PowerShell 7+, ExchangeOnlineManagement.
    Permissions: an Exchange Online role that can manage anti-spam policies, for example the
    Organization Management or Security Administrator role group. With app-only certificate
    authentication, the app needs the Exchange Exchange.ManageAsApp permission and an Exchange
    administrator role.
    Exit codes: 0 success (including AlreadyCompliant, WouldCreate, WouldUpdate and Declined),
    1 a read or change failed, 2 a change could not be verified by the read-back.

.LINK
    https://github.com/directorcia/Office365/wiki/Exchange-Online-Spam-Policy

.LINK
    https://github.com/directorcia/Office365/blob/master/o365-spam-policy.ps1

.LINK
    https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/new-hostedcontentfilterpolicy

.LINK
    https://learn.microsoft.com/en-us/defender-office-365/recommended-settings-for-eop-and-office365
#>

#Requires -Version 5.1
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [ValidateNotNullOrEmpty()]
    [string]$PolicyName = 'Configured Policy',

    [ValidateNotNullOrEmpty()]
    [string]$RuleName = 'Configured Recipients',

    # Required. Checked at the start of the script so non-interactive runs fail instead of prompting.
    [string[]]$RecipientDomain,

    [switch]$PassThru,

    [ValidateNotNullOrEmpty()]
    [string]$LogPath,

    [switch]$Force,

    [switch]$NoConnect,

    [switch]$KeepConnected
)

Set-StrictMode -Version Latest
$null = $Force, $NoConnect, $KeepConnected
$ErrorActionPreference = 'Stop'

$script:ScriptVersion = '2.0'
$script:ExoConnectedByScript = $false
$script:LogFullPath = $null

#region Helpers

function Get-SafeProperty {
    # StrictMode-safe, case-insensitive property read.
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

function Test-HasProperty {
    param([object]$InputObject, [Parameter(Mandatory)][string]$Name)
    if ($null -eq $InputObject) { return $false }
    foreach ($property in $InputObject.PSObject.Properties) {
        if ($property.Name -ieq $Name) { return $true }
    }
    return $false
}

function Write-InfoMessage {
    param([AllowEmptyString()][string]$Message)
    Write-Information -MessageData $Message -InformationAction Continue
    if ($script:LogFullPath) {
        $line = '[{0}] {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
        [System.IO.File]::AppendAllText($script:LogFullPath, $line + [Environment]::NewLine, (New-Object System.Text.UTF8Encoding($true)))
    }
}

function Resolve-OutputPath {
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$ParameterName)
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    $parent = Split-Path -Path $full -Parent
    if ($parent -and -not (Test-Path -LiteralPath $parent -PathType Container)) {
        throw "The folder for -$ParameterName does not exist: $parent"
    }
    if ((Test-Path -LiteralPath $full -PathType Container)) {
        throw "-$ParameterName points to a folder, not a file: $full"
    }
    if ((Test-Path -LiteralPath $full) -and -not $Force) {
        throw "The file for -$ParameterName already exists: $full. Use -Force to overwrite it or choose another path."
    }
    return $full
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
    if ($null -eq (Get-Command -Name 'Get-OrganizationConfig' -ErrorAction SilentlyContinue)) { return $false }
    try { $null = Get-OrganizationConfig -ErrorAction Stop; return $true } catch { return $false }
}

function Connect-ExoSession {
    Import-RequiredModule -Name 'ExchangeOnlineManagement' -ProbeCommand 'Connect-ExchangeOnline'
    if (Test-ExoSession) {
        Write-Verbose 'Reusing the existing Exchange Online session.'
        return
    }
    if ($NoConnect) {
        throw 'Not connected to Exchange Online and -NoConnect was specified. Connect first (for example Connect-ExchangeOnline) or omit -NoConnect.'
    }
    if ($null -eq (Get-Command -Name 'Connect-ExchangeOnline' -ErrorAction SilentlyContinue)) {
        throw 'Connect-ExchangeOnline is not available. Install the ExchangeOnlineManagement module or connect first.'
    }
    Write-InfoMessage 'Connecting to Exchange Online...'
    Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
    $script:ExoConnectedByScript = $true
}

function Disconnect-ScriptSession {
    if ($KeepConnected) { return }
    if ($script:ExoConnectedByScript) {
        try { Disconnect-ExchangeOnline -ErrorAction Stop | Out-Null }
        catch { Write-Verbose "Disconnect-ExchangeOnline failed: $($_.Exception.Message)" }
        $script:ExoConnectedByScript = $false
    }
}

function Get-ShortErrorMessage {
    param([Parameter(Mandatory)][System.Management.Automation.ErrorRecord]$ErrorRecord)
    $message = (([string]$ErrorRecord.Exception.Message) -replace '\s+', ' ').Trim()
    if ($message.Length -gt 300) { $message = $message.Substring(0, 300) + '...' }
    return $message
}

function Test-CmdletParameter {
    # True when the (connected) cmdlet accepts the parameter. Used to skip on-premises-only settings.
    param([Parameter(Mandatory)][string]$CommandName, [Parameter(Mandatory)][string]$ParameterName)
    $cmd = Get-Command -Name $CommandName -ErrorAction SilentlyContinue
    if ($null -eq $cmd) { return $false }
    if ($cmd.Parameters.ContainsKey($ParameterName)) { return $true }
    if (-not $cmd.Parameters.ContainsKey('BulkThreshold')) {
        # The command metadata does not list its settings (for example a proxy or wrapper), so it cannot show that a setting is unsupported.
        return $ParameterName -ne 'ZapEnabled'
    }
    return $false
}

function ConvertTo-ComparableText {
    param([AllowNull()][object]$Value, [switch]$AsList)
    if ($null -eq $Value) { return '' }
    if ($AsList -or ($Value -is [System.Collections.IEnumerable] -and $Value -isnot [string])) {
        $items = @($Value | ForEach-Object { ([string]$_).Trim().ToLowerInvariant() } | Where-Object { $_ -ne '' } | Sort-Object -Unique)
        return ($items -join ',')
    }
    if ($Value -is [bool]) { return ([string]$Value).ToLowerInvariant() }
    $text = ([string]$Value).Trim()
    if ($text -ieq 'true' -or $text -ieq 'false') { return $text.ToLowerInvariant() }
    return $text.ToLowerInvariant()
}

function ConvertTo-DisplayText {
    param([AllowNull()][object]$Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [System.Collections.IEnumerable] -and $Value -isnot [string]) {
        return (@($Value | ForEach-Object { [string]$_ }) -join ', ')
    }
    return [string]$Value
}

function Find-NamedObject {
    param([AllowNull()][object[]]$Objects, [Parameter(Mandatory)][string]$Name)
    foreach ($object in @($Objects)) {
        if ($null -eq $object) { continue }
        if ([string](Get-SafeProperty -InputObject $object -Name 'Name' -Default '') -ieq $Name) { return $object }
        if ([string](Get-SafeProperty -InputObject $object -Name 'Identity' -Default '') -ieq $Name) { return $object }
    }
    return $null
}

function Get-RuleEnabledText {
    # Rules expose State (Enabled/Disabled). Fall back to Enabled when State is not present.
    param([AllowNull()][object]$Rule)
    if ($null -eq $Rule) { return '' }
    if (Test-HasProperty -InputObject $Rule -Name 'State') { return [string](Get-SafeProperty -InputObject $Rule -Name 'State' -Default '') }
    $enabled = Get-SafeProperty -InputObject $Rule -Name 'Enabled' -Default $null
    if ($null -eq $enabled) { return '' }
    if ([bool]$enabled) { return 'Enabled' }
    return 'Disabled'
}

function Get-SettingRow {
    param(
        [Parameter(Mandatory)][string]$ObjectType,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$Setting,
        [AllowNull()][object]$CurrentValue,
        [AllowNull()][object]$DesiredValue,
        [switch]$AsList,
        [switch]$NotApplicable,
        [string]$Detail = ''
    )
    $currentText = ConvertTo-DisplayText -Value $CurrentValue
    $desiredText = ConvertTo-DisplayText -Value $DesiredValue
    $compliant = $false
    if (-not $NotApplicable -and $null -ne $CurrentValue) {
        $compliant = (ConvertTo-ComparableText -Value $CurrentValue -AsList:$AsList) -eq (ConvertTo-ComparableText -Value $DesiredValue -AsList:$AsList)
    }
    return [pscustomobject]@{
        ObjectType   = $ObjectType
        Name         = $Name
        Setting      = $Setting
        CurrentValue = $currentText
        DesiredValue = $desiredText
        FinalValue   = $currentText
        Compliant    = $compliant
        Result       = ''
        Detail       = $Detail
        AsList       = [bool]$AsList
        Applicable   = -not $NotApplicable
        WasCompliant = $compliant
        DesiredRaw   = $DesiredValue
    }
}

#endregion

$exitCode = 0
$rows = New-Object 'System.Collections.Generic.List[object]'

try {
    $domains = @($RecipientDomain | Where-Object { $null -ne $_ } | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
    if ($domains.Count -eq 0) {
        throw '-RecipientDomain is required. Specify one or more recipient domains of your tenant, for example -RecipientDomain contoso.com.'
    }

    if ($LogPath) {
        $script:LogFullPath = Resolve-OutputPath -Path $LogPath -ParameterName 'LogPath'
        [System.IO.File]::WriteAllText($script:LogFullPath, '', (New-Object System.Text.UTF8Encoding($true)))
    }

    Write-InfoMessage "Anti-spam policy configuration v$($script:ScriptVersion) - started"
    if ($WhatIfPreference) { Write-InfoMessage '-WhatIf specified: the policy and rule are read and changes are previewed, but nothing is changed.' }

    Connect-ExoSession

    foreach ($required in 'Get-HostedContentFilterPolicy', 'New-HostedContentFilterPolicy', 'Set-HostedContentFilterPolicy', 'Get-HostedContentFilterRule', 'New-HostedContentFilterRule', 'Set-HostedContentFilterRule') {
        if ($null -eq (Get-Command -Name $required -ErrorAction SilentlyContinue)) {
            throw "$required is not available in this Exchange Online session."
        }
    }

    if ($null -ne (Get-Command -Name 'Get-AcceptedDomain' -ErrorAction SilentlyContinue)) {
        try {
            $accepted = @(Get-AcceptedDomain -ErrorAction Stop | ForEach-Object { [string](Get-SafeProperty -InputObject $_ -Name 'DomainName' -Default '') })
            $unknown = @($domains | Where-Object { $accepted -notcontains $_ })
            if ($unknown.Count -gt 0) {
                Write-Warning "These -RecipientDomain values are not accepted domains of the tenant: $($unknown -join ', '). Creating or updating the rule may fail."
            }
        }
        catch { Write-Verbose "Accepted domains could not be read: $($_.Exception.Message)" }
    }

    # ---------------- Policy ----------------
    $policy = Find-NamedObject -Objects @(Get-HostedContentFilterPolicy -ErrorAction Stop) -Name $PolicyName
    $policyExists = $null -ne $policy

    $policyDesired = [ordered]@{
        BulkSpamAction                       = 'MoveToJmf'
        BulkThreshold                        = 7
        HighConfidenceSpamAction             = 'MoveToJmf'
        InlineSafetyTipsEnabled              = $true
        MarkAsSpamBulkMail                   = 'On'
        IncreaseScoreWithImageLinks          = 'Off'
        IncreaseScoreWithNumericIps          = 'Off'
        IncreaseScoreWithRedirectToOtherPort = 'Off'
        IncreaseScoreWithBizOrInfoUrls       = 'Off'
        MarkAsSpamEmptyMessages              = 'Off'
        MarkAsSpamJavaScriptInHtml           = 'Off'
        MarkAsSpamFramesInHtml               = 'Off'
        MarkAsSpamObjectTagsInHtml           = 'Off'
        MarkAsSpamEmbedTagsInHtml            = 'Off'
        MarkAsSpamFormTagsInHtml             = 'Off'
        MarkAsSpamWebBugsInHtml              = 'Off'
        MarkAsSpamSensitiveWordList          = 'Off'
        MarkAsSpamSpfRecordHardFail          = 'Off'
        MarkAsSpamFromAddressAuthFail        = 'Off'
        MarkAsSpamNdrBackscatter             = 'Off'
        PhishSpamAction                      = 'MoveToJmf'
        SpamAction                           = 'MoveToJmf'
    }
    # Earlier versions set ZapEnabled = $true. Current anti-spam policies use SpamZapEnabled and PhishZapEnabled.
    $zapDesired = $true
    if (Test-CmdletParameter -CommandName 'New-HostedContentFilterPolicy' -ParameterName 'ZapEnabled') {
        $policyDesired['ZapEnabled'] = $zapDesired
    }
    else {
        foreach ($zapSetting in 'SpamZapEnabled', 'PhishZapEnabled') {
            if (Test-CmdletParameter -CommandName 'New-HostedContentFilterPolicy' -ParameterName $zapSetting) {
                $policyDesired[$zapSetting] = $zapDesired
            }
        }
    }

    $policyRows = New-Object 'System.Collections.Generic.List[object]'
    foreach ($setting in $policyDesired.Keys) {
        $supported = (Test-CmdletParameter -CommandName 'New-HostedContentFilterPolicy' -ParameterName $setting) -or (Test-CmdletParameter -CommandName 'Set-HostedContentFilterPolicy' -ParameterName $setting)
        $detail = ''
        if (-not $supported) { $detail = 'Not supported by the connected service.' }
        elseif ($setting -in 'SpamZapEnabled', 'PhishZapEnabled') { $detail = 'Earlier versions set ZapEnabled, which is replaced by SpamZapEnabled and PhishZapEnabled.' }
        $current = if ($policyExists) { Get-SafeProperty -InputObject $policy -Name $setting -Default $null } else { $null }
        $policyRows.Add((Get-SettingRow -ObjectType 'Policy' -Name $PolicyName -Setting $setting -CurrentValue $current -DesiredValue $policyDesired[$setting] -NotApplicable:(-not $supported) -Detail $detail))
    }
    if (@($policyDesired.Keys | Where-Object { $_ -in 'ZapEnabled', 'SpamZapEnabled', 'PhishZapEnabled' }).Count -eq 0) {
        $policyRows.Add((Get-SettingRow -ObjectType 'Policy' -Name $PolicyName -Setting 'ZapEnabled' -CurrentValue $null -DesiredValue $zapDesired -NotApplicable -Detail 'Not supported by the connected service.'))
    }

    $policyResult = ''
    $policyAvailable = $policyExists
    $drift = @($policyRows | Where-Object { $_.Applicable -and -not $_.Compliant })

    if (-not $policyExists) {
        $createParams = @{ Name = $PolicyName }
        foreach ($row in $policyRows) { if ($row.Applicable) { $createParams[$row.Setting] = $row.DesiredRaw } }
        $summary = (@($policyRows | Where-Object Applicable | ForEach-Object { "$($_.Setting)=$($_.DesiredValue)" }) -join ', ')
        if ($PSCmdlet.ShouldProcess("Anti-spam policy '$PolicyName'", "New-HostedContentFilterPolicy ($summary)")) {
            try {
                $null = New-HostedContentFilterPolicy @createParams -ErrorAction Stop
                $policyResult = 'Created'
                $policyAvailable = $true
            }
            catch {
                $policyResult = 'Failed'
                $exitCode = 1
                Write-Error -Message "New-HostedContentFilterPolicy '$PolicyName' failed: $(Get-ShortErrorMessage -ErrorRecord $_)" -ErrorAction Continue
            }
        }
        elseif ($WhatIfPreference) { $policyResult = 'WouldCreate'; $policyAvailable = $true }
        else { $policyResult = 'Declined' }
    }
    elseif ($drift.Count -eq 0) {
        $policyResult = 'AlreadyCompliant'
    }
    else {
        $setParams = @{ Identity = $PolicyName }
        foreach ($row in $drift) { $setParams[$row.Setting] = $row.DesiredRaw }
        $summary = (@($drift | ForEach-Object { "$($_.Setting): '$($_.CurrentValue)' -> '$($_.DesiredValue)'" }) -join ', ')
        if ($PSCmdlet.ShouldProcess("Anti-spam policy '$PolicyName'", "Set-HostedContentFilterPolicy $summary")) {
            try {
                $null = Set-HostedContentFilterPolicy @setParams -ErrorAction Stop
                $policyResult = 'Updated'
            }
            catch {
                $policyResult = 'Failed'
                $exitCode = 1
                Write-Error -Message "Set-HostedContentFilterPolicy '$PolicyName' failed: $(Get-ShortErrorMessage -ErrorRecord $_)" -ErrorAction Continue
            }
        }
        elseif ($WhatIfPreference) { $policyResult = 'WouldUpdate' }
        else { $policyResult = 'Declined' }
    }

    if ($policyResult -in 'Created', 'Updated') {
        $after = Find-NamedObject -Objects @(Get-HostedContentFilterPolicy -ErrorAction Stop) -Name $PolicyName
        $bad = 0
        foreach ($row in $policyRows) {
            if (-not $row.Applicable) { continue }
            $value = if ($null -ne $after) { Get-SafeProperty -InputObject $after -Name $row.Setting -Default $null } else { $null }
            $row.FinalValue = ConvertTo-DisplayText -Value $value
            $row.Compliant = ($null -ne $value) -and ((ConvertTo-ComparableText -Value $value) -eq (ConvertTo-ComparableText -Value $row.DesiredRaw))
            if (-not $row.Compliant) { $bad++ }
        }
        if ($null -eq $after -or $bad -gt 0) {
            $policyResult = 'VerificationFailed'
            if ($exitCode -eq 0) { $exitCode = 2 }
            Write-Warning "Anti-spam policy '$PolicyName': the read-back did not show every desired setting."
        }
    }
    foreach ($row in $policyRows) {
        if (-not $row.Applicable) { $row.Result = 'NotApplicable' }
        elseif ($policyExists -and $row.WasCompliant) { $row.Result = 'AlreadyCompliant' }
        elseif ($policyResult -in 'Created', 'Updated' -and -not $row.Compliant) { $row.Result = 'VerificationFailed' }
        else { $row.Result = $policyResult }
    }
    foreach ($row in $policyRows) { $rows.Add($row) }
    Write-InfoMessage "Anti-spam policy '$PolicyName': $policyResult"

    # ---------------- Rule ----------------
    $rule = Find-NamedObject -Objects @(Get-HostedContentFilterRule -ErrorAction Stop) -Name $RuleName
    $ruleExists = $null -ne $rule

    $ruleRows = New-Object 'System.Collections.Generic.List[object]'
    $ruleRows.Add((Get-SettingRow -ObjectType 'Rule' -Name $RuleName -Setting 'HostedContentFilterPolicy' -CurrentValue $(if ($ruleExists) { Get-SafeProperty -InputObject $rule -Name 'HostedContentFilterPolicy' -Default $null } else { $null }) -DesiredValue $PolicyName))
    $ruleRows.Add((Get-SettingRow -ObjectType 'Rule' -Name $RuleName -Setting 'RecipientDomainIs' -CurrentValue $(if ($ruleExists) { Get-SafeProperty -InputObject $rule -Name 'RecipientDomainIs' -Default $null } else { $null }) -DesiredValue $domains -AsList))
    $ruleRows.Add((Get-SettingRow -ObjectType 'Rule' -Name $RuleName -Setting 'State' -CurrentValue $(if ($ruleExists) { Get-RuleEnabledText -Rule $rule } else { $null }) -DesiredValue 'Enabled'))

    $ruleResult = ''
    $ruleDrift = @($ruleRows | Where-Object { -not $_.Compliant })

    if (-not $policyAvailable) {
        $ruleResult = if ($policyResult -eq 'Declined') { 'Declined' } else { 'Failed' }
        foreach ($row in $ruleRows) { $row.Detail = "The anti-spam policy '$PolicyName' does not exist, so the rule was not changed." }
        if ($policyResult -ne 'Declined' -and $exitCode -eq 0) { $exitCode = 1 }
    }
    elseif (-not $ruleExists) {
        $createParams = @{ Name = $RuleName; HostedContentFilterPolicy = $PolicyName; RecipientDomainIs = $domains; Enabled = $true }
        if (-not $policyExists -and $policyResult -eq 'WouldCreate') {
            # The policy does not exist yet, so ShouldProcess is still called for the preview.
            $null = $PSCmdlet.ShouldProcess("Anti-spam rule '$RuleName'", "New-HostedContentFilterRule for policy '$PolicyName'")
            $ruleResult = 'WouldCreate'
        }
        elseif ($PSCmdlet.ShouldProcess("Anti-spam rule '$RuleName'", "New-HostedContentFilterRule for policy '$PolicyName'")) {
            try {
                $null = New-HostedContentFilterRule @createParams -ErrorAction Stop
                $ruleResult = 'Created'
            }
            catch {
                $ruleResult = 'Failed'
                $exitCode = 1
                Write-Error -Message "New-HostedContentFilterRule '$RuleName' failed: $(Get-ShortErrorMessage -ErrorRecord $_)" -ErrorAction Continue
            }
        }
        elseif ($WhatIfPreference) { $ruleResult = 'WouldCreate' }
        else { $ruleResult = 'Declined' }
    }
    elseif ($ruleDrift.Count -eq 0) {
        $ruleResult = 'AlreadyCompliant'
    }
    else {
        $setDrift = @($ruleDrift | Where-Object { $_.Setting -ne 'State' })
        $stateDrift = @($ruleDrift | Where-Object { $_.Setting -eq 'State' })
        $summary = (@($ruleDrift | ForEach-Object { "$($_.Setting): '$($_.CurrentValue)' -> '$($_.DesiredValue)'" }) -join ', ')
        if ($PSCmdlet.ShouldProcess("Anti-spam rule '$RuleName'", "Update $summary")) {
            try {
                if ($setDrift.Count -gt 0) {
                    $setParams = @{ Identity = $RuleName }
                    foreach ($row in $setDrift) {
                        if ($row.Setting -eq 'RecipientDomainIs') { $setParams['RecipientDomainIs'] = $domains }
                        else { $setParams[$row.Setting] = $row.DesiredRaw }
                    }
                    $null = Set-HostedContentFilterRule @setParams -ErrorAction Stop
                }
                if ($stateDrift.Count -gt 0) {
                    $null = Enable-HostedContentFilterRule -Identity $RuleName -ErrorAction Stop
                }
                $ruleResult = 'Updated'
            }
            catch {
                $ruleResult = 'Failed'
                $exitCode = 1
                Write-Error -Message "Updating anti-spam rule '$RuleName' failed: $(Get-ShortErrorMessage -ErrorRecord $_)" -ErrorAction Continue
            }
        }
        elseif ($WhatIfPreference) { $ruleResult = 'WouldUpdate' }
        else { $ruleResult = 'Declined' }
    }

    if ($ruleResult -in 'Created', 'Updated') {
        $after = Find-NamedObject -Objects @(Get-HostedContentFilterRule -ErrorAction Stop) -Name $RuleName
        $bad = 0
        foreach ($row in $ruleRows) {
            if ($null -eq $after) { $value = $null }
            elseif ($row.Setting -eq 'State') { $value = Get-RuleEnabledText -Rule $after }
            else { $value = Get-SafeProperty -InputObject $after -Name $row.Setting -Default $null }
            $row.FinalValue = ConvertTo-DisplayText -Value $value
            $row.Compliant = ($null -ne $value) -and ((ConvertTo-ComparableText -Value $value -AsList:$row.AsList) -eq (ConvertTo-ComparableText -Value $row.DesiredRaw -AsList:$row.AsList))
            if (-not $row.Compliant) { $bad++ }
        }
        if ($null -eq $after -or $bad -gt 0) {
            $ruleResult = 'VerificationFailed'
            if ($exitCode -eq 0) { $exitCode = 2 }
            Write-Warning "Anti-spam rule '$RuleName': the read-back did not show every desired setting."
        }
    }
    foreach ($row in $ruleRows) {
        if ($ruleExists -and $row.WasCompliant) { $row.Result = 'AlreadyCompliant' }
        elseif ($ruleResult -eq 'Created' -and -not $row.Compliant) { $row.Result = 'VerificationFailed' }
        else { $row.Result = $ruleResult }
    }
    foreach ($row in $ruleRows) { $rows.Add($row) }
    Write-InfoMessage "Anti-spam rule '$RuleName': $ruleResult"

    foreach ($row in $rows) {
        if ($row.Result -in 'WouldCreate', 'WouldUpdate') {
            Write-InfoMessage ("  {0} '{1}' {2}: '{3}' -> '{4}' ({5})" -f $row.ObjectType, $row.Name, $row.Setting, $row.CurrentValue, $row.DesiredValue, $row.Result)
        }
    }

    if ($PassThru) {
        foreach ($row in $rows) {
            Write-Output ([pscustomobject]@{
                    ObjectType   = $row.ObjectType
                    Name         = $row.Name
                    Setting      = $row.Setting
                    CurrentValue = $row.CurrentValue
                    DesiredValue = $row.DesiredValue
                    FinalValue   = $row.FinalValue
                    Compliant    = $row.Compliant
                    Result       = $row.Result
                    Detail       = $row.Detail
                })
        }
    }

    Write-InfoMessage "Anti-spam policy configuration v$($script:ScriptVersion) - finished"
}
catch {
    Write-Error -Message $_.Exception.Message -ErrorAction Continue
    $exitCode = 1
}
finally {
    Disconnect-ScriptSession
}

if ($exitCode -ne 0) { exit $exitCode }
