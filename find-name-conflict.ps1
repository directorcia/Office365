<#
.SYNOPSIS
    Ultra-deep diagnostic to find why a mailbox name or alias is blocked in Exchange Online.

.DESCRIPTION
    Performs an exhaustive read-only search across Exchange Online and Entra ID (via Get-User)
    to identify any object or email address blocking mailbox creation.

    Checks for conflicts in:
    - All Exchange Online recipients (DisplayName, Name, Alias, PrimarySmtpAddress, proxy EmailAddresses)
    - Soft-deleted mailboxes (critical)
    - Inactive mailboxes
    - Deep EXO mailbox scan (Get-EXOMailbox)
    - Distribution groups, Microsoft 365 (Unified) groups, Dynamic distribution groups
    - Mail contacts, mail users, and hybrid remote mailboxes
    - System/arbitration and public folder mailboxes
    - Entra ID (Azure AD) synced users via Get-User
    - Server-side exact Get-Recipient OPATH filter checks
    - Optional New-Mailbox -Shared -WhatIf simulation

.PARAMETER SearchName
    Optional. The name or alias to search for. If omitted and -NoPrompt is not set, you will be prompted.

.PARAMETER DomainName
    Optional. Your organization's domain name (e.g., 'contoso.com'). If omitted, automatically detects
    the default accepted domain from Exchange Online (or prompts in interactive mode).

.PARAMETER ExportPath
    Optional. Custom path for exporting findings as Clixml (.xml). Defaults to a timestamped file
    in the system temp directory.

.PARAMETER SkipExport
    Skip exporting findings to an XML file.

.PARAMETER SkipWhatIf
    Skip the simulated New-Mailbox -Shared -WhatIf check.

.PARAMETER NoPrompt
    Run non-interactively without Read-Host prompts (requires -SearchName).

.PARAMETER PassThru
    Return the diagnostic finding objects to the PowerShell pipeline.

.EXAMPLE
    .\find-name-conflict.ps1
    Interactive mode - prompts for name and domain.

.EXAMPLE
    .\find-name-conflict.ps1 -SearchName "sales" -DomainName "contoso.com"

.EXAMPLE
    .\find-name-conflict.ps1 -SearchName "sales" -NoPrompt -SkipWhatIf -PassThru
    Headless read-only check returning findings to the pipeline.

.NOTES
    Author: CIAOPS
    Date: 18-12-2026
    Version: 3.0

.LINK
    https://github.com/directorcia/Office365/wiki/Find-Name-Conflict-%E2%80%90-Shared-Mailbox-Diagnostic-Tool

.LINK
    https://github.com/directorcia/Office365/blob/master/find-name-conflict.ps1
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$SearchName,

    [Parameter(Mandatory = $false)]
    [string]$DomainName,

    [Parameter(Mandatory = $false)]
    [string]$ExportPath,

    [Parameter(Mandatory = $false)]
    [switch]$SkipExport,

    [Parameter(Mandatory = $false)]
    [switch]$SkipWhatIf,

    [Parameter(Mandatory = $false)]
    [switch]$NoPrompt,

    [Parameter(Mandatory = $false)]
    [switch]$PassThru
)

Set-StrictMode -Version 3.0

$script:findings = @()
$script:checkNumber = 0

function Write-ConsoleLine {
    param(
        [AllowEmptyString()]
        [string]$Message = ""
    )

    Write-Information -MessageData $Message -InformationAction Continue
}

function Write-Check {
    param([string]$Message)

    $script:checkNumber++
    Write-ConsoleLine ""
    Write-ConsoleLine "[$script:checkNumber] $Message"
    Write-ConsoleLine ("-" * 80)
}

function Write-Finding {
    param(
        [string]$Type,
        [string]$Details,
        [object]$Object,
        [bool]$IsCritical = $false
    )

    Write-ConsoleLine "  > FOUND: $Type - $Details"
    $script:findings += [PSCustomObject]@{
        Type       = $Type
        Details    = $Details
        IsCritical = $IsCritical
        Object     = $Object
    }
}

function Get-ObjectPropertyValue {
    param(
        [object]$InputObject,
        [string]$PropertyName
    )

    if ($null -eq $InputObject) { return $null }

    if ($InputObject -is [System.Collections.IDictionary]) {
        if ($InputObject.Contains($PropertyName)) {
            return $InputObject[$PropertyName]
        }
        return $null
    }

    $prop = $InputObject.PSObject.Properties[$PropertyName]
    if ($null -ne $prop) {
        return $prop.Value
    }
    return $null
}

function Test-WordBoundaryMatch {
    param(
        [object]$Text,
        [string]$Term
    )

    if ($null -eq $Text -or [string]::IsNullOrWhiteSpace($Term)) { return $false }
    $escaped = [regex]::Escape($Term)
    return ([string]$Text -match "\b$escaped\b")
}

function Test-ProxyAddressConflict {
    param(
        [object]$EmailAddresses,
        [string]$Term
    )

    if ($null -eq $EmailAddresses -or [string]::IsNullOrWhiteSpace($Term)) { return $false }
    foreach ($addr in @($EmailAddresses)) {
        $addrStr = [string]$addr
        if ($addrStr -like "smtp:$Term@*" -or $addrStr -like "$Term@*") {
            return $true
        }
    }
    return $false
}

function Test-ExchangeConnection {
    Write-Check "Verifying Exchange Online Connection"
    try {
        $orgConfig = Get-OrganizationConfig -ErrorAction Stop
        Write-ConsoleLine "  [OK] Connected to: $($orgConfig.Name)"
        return $true
    }
    catch {
        Write-ConsoleLine "  [X] Not connected to Exchange Online"
        Write-ConsoleLine "  Attempting to connect..."

        try {
            if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
                Write-ConsoleLine "  [X] ExchangeOnlineManagement module not found!"
                Write-ConsoleLine "  Install it first: Install-Module -Name ExchangeOnlineManagement -Scope CurrentUser -Force"
                return $false
            }

            if (-not (Get-Module -Name ExchangeOnlineManagement)) {
                Import-Module ExchangeOnlineManagement -ErrorAction Stop
            }

            Write-ConsoleLine "  Connecting to Exchange Online (you may be prompted to sign in)..."
            Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop

            $orgConfig = Get-OrganizationConfig -ErrorAction Stop
            Write-ConsoleLine "  [OK] Successfully connected to: $($orgConfig.Name)"
            return $true
        }
        catch {
            Write-ConsoleLine "  [X] Failed to connect to Exchange Online: $($_.Exception.Message)"
            Write-ConsoleLine "  Ensure ExchangeOnlineManagement is installed and you have admin permissions."
            Write-ConsoleLine "  Manual connection command: Connect-ExchangeOnline"
            return $false
        }
    }
}

function Resolve-TargetDomain {
    param(
        [string]$RequestedDomain,
        [switch]$NoPromptMode
    )

    if (-not [string]::IsNullOrWhiteSpace($RequestedDomain)) {
        return $RequestedDomain.Trim()
    }

    if (-not $NoPromptMode) {
        $entered = Read-Host "Enter your domain name (e.g., 'contoso.com', press Enter to auto-detect)"
        if (-not [string]::IsNullOrWhiteSpace($entered)) {
            return $entered.Trim()
        }
    }

    try {
        $defaultDomain = Get-AcceptedDomain -ErrorAction Stop |
            Where-Object { $_.Default -eq $true } |
            Select-Object -First 1 -ExpandProperty DomainName
        if ($defaultDomain) {
            Write-ConsoleLine "  Using default domain from Exchange Online: $defaultDomain"
            return [string]$defaultDomain
        }
    }
    catch {
        Write-ConsoleLine "  [!] Could not query accepted domains: $($_.Exception.Message)"
    }

    Write-ConsoleLine "  [!] Could not determine domain. Using placeholder: yourdomain.com"
    return "yourdomain.com"
}

function Get-SuggestedAlias {
    param([object]$UserObject)

    $first = [string](Get-ObjectPropertyValue -InputObject $UserObject -PropertyName 'FirstName')
    $last = [string](Get-ObjectPropertyValue -InputObject $UserObject -PropertyName 'LastName')
    $disp = [string](Get-ObjectPropertyValue -InputObject $UserObject -PropertyName 'DisplayName')
    $upn = [string](Get-ObjectPropertyValue -InputObject $UserObject -PropertyName 'UserPrincipalName')

    if ($first -and $last) {
        return ("$first.$last".ToLower() -replace '\s', '' -replace '[^a-z0-9.]', '')
    }
    if ($disp) {
        return (($disp -replace '\s', '.' -replace '[^a-zA-Z0-9.]', '').ToLower())
    }
    if ($upn -and $upn.Contains('@')) {
        return "user-$($upn.Split('@')[0])"
    }
    return "renamed-user"
}

function Invoke-NameConflictDiagnostic {
    param(
        [Parameter(Mandatory = $true)]
        [string]$TargetName,

        [Parameter(Mandatory = $true)]
        [string]$TargetDomain,

        [string]$OutputXmlPath,
        [switch]$NoExport,
        [switch]$NoWhatIf
    )

    $script:findings = @()
    $script:checkNumber = 0
    $escapedOpath = $TargetName -replace "'", "''"

    Write-ConsoleLine ""
    Write-ConsoleLine "Searching for: '$TargetName' (case-insensitive)"
    Write-ConsoleLine "Domain: $TargetDomain"
    Write-ConsoleLine "This may take several minutes..."
    Write-ConsoleLine ""

    # 1. ALL Recipients - exhaustive search
    Write-Check "Scanning ALL Recipients"
    try {
        $allRecipients = @(Get-Recipient -ResultSize Unlimited -ErrorAction Stop)
        Write-ConsoleLine "  Total recipients to scan: $($allRecipients.Count)"

        $recipientHits = @(
            $allRecipients | Where-Object {
                $_.DisplayName -eq $TargetName -or
                $_.Name -eq $TargetName -or
                $_.Alias -eq $TargetName -or
                $_.PrimarySmtpAddress -like "$TargetName@*" -or
                (Test-ProxyAddressConflict -EmailAddresses (Get-ObjectPropertyValue -InputObject $_ -PropertyName 'EmailAddresses') -Term $TargetName) -or
                (Test-WordBoundaryMatch -Text $_.DisplayName -Term $TargetName) -or
                (Test-WordBoundaryMatch -Text $_.Name -Term $TargetName) -or
                (Test-WordBoundaryMatch -Text $_.Alias -Term $TargetName)
            }
        )

        if ($recipientHits.Count -gt 0) {
            foreach ($hit in $recipientHits) {
                $exactFields = @()
                if ($hit.DisplayName -eq $TargetName) { $exactFields += "DisplayName" }
                if ($hit.Name -eq $TargetName) { $exactFields += "Name" }
                if ($hit.Alias -eq $TargetName) { $exactFields += "Alias" }
                if ($hit.PrimarySmtpAddress -like "$TargetName@*") { $exactFields += "PrimarySmtpAddress" }
                $emails = Get-ObjectPropertyValue -InputObject $hit -PropertyName 'EmailAddresses'
                if (Test-ProxyAddressConflict -EmailAddresses $emails -Term $TargetName) { $exactFields += "EmailAddresses" }

                $isExact = ($exactFields.Count -gt 0)
                $matchType = if ($isExact) { "EXACT MATCH - BLOCKS CREATION" } else { "Partial/Word match - Reference only" }

                Write-Finding -Type "$($hit.RecipientTypeDetails) [$matchType]" `
                    -Details "DisplayName: '$($hit.DisplayName)', Alias: '$($hit.Alias)', Email: $($hit.PrimarySmtpAddress)" `
                    -Object $hit -IsCritical $isExact

                if ($isExact) {
                    Write-ConsoleLine "     [BLOCK] EXACT MATCH on: $($exactFields -join ', ')"
                }
                else {
                    Write-ConsoleLine "     [INFO] Partial match - may not block creation"
                }

                if ($emails) {
                    Write-ConsoleLine "     Email Addresses: $(@($emails) -join '; ')"
                }
            }
        }
        else {
            Write-ConsoleLine "  [OK] No recipients found"
        }
    }
    catch {
        Write-ConsoleLine "  [X] Error: $($_.Exception.Message)"
    }

    # 2. Soft-deleted mailboxes - CRITICAL CHECK
    Write-Check "Checking Soft-Deleted Mailboxes (CRITICAL)"
    try {
        $softDeleted = @(
            Get-Mailbox -SoftDeletedMailbox -ResultSize Unlimited -ErrorAction Stop | Where-Object {
                $_.DisplayName -eq $TargetName -or
                $_.Name -eq $TargetName -or
                $_.Alias -eq $TargetName -or
                $_.PrimarySmtpAddress -like "$TargetName@*"
            }
        )

        if ($softDeleted.Count -gt 0) {
            Write-ConsoleLine "  [!] LIKELY CAUSE OF ISSUE! Soft-deleted mailboxes found:"
            foreach ($mb in $softDeleted) {
                $whenDeleted = Get-ObjectPropertyValue -InputObject $mb -PropertyName 'WhenSoftDeleted'
                Write-Finding -Type "SOFT-DELETED $($mb.RecipientTypeDetails)" `
                    -Details "DisplayName: '$($mb.DisplayName)', Alias: '$($mb.Alias)', Email: $($mb.PrimarySmtpAddress), Deleted: $whenDeleted" `
                    -Object $mb -IsCritical $true

                Write-ConsoleLine "  Suggested remediation:"
                Write-ConsoleLine "    Remove-Mailbox -Identity '$($mb.PrimarySmtpAddress)' -PermanentlyDelete -Confirm:`$false"
            }
        }
        else {
            Write-ConsoleLine "  [OK] No soft-deleted mailboxes found"
        }
    }
    catch {
        Write-ConsoleLine "  [X] Error: $($_.Exception.Message)"
    }

    # 3. Inactive mailboxes
    Write-Check "Checking Inactive Mailboxes"
    try {
        $inactiveMailboxes = @(
            Get-Mailbox -InactiveMailboxOnly -ResultSize Unlimited -ErrorAction Stop | Where-Object {
                $_.DisplayName -like "*$TargetName*" -or
                $_.Name -like "*$TargetName*" -or
                $_.Alias -like "*$TargetName*"
            }
        )

        if ($inactiveMailboxes.Count -gt 0) {
            foreach ($mb in $inactiveMailboxes) {
                $isExact = ($mb.DisplayName -eq $TargetName) -or ($mb.Name -eq $TargetName) -or ($mb.Alias -eq $TargetName)
                Write-Finding -Type "INACTIVE $($mb.RecipientTypeDetails)" `
                    -Details "DisplayName: '$($mb.DisplayName)', Alias: '$($mb.Alias)', Email: $($mb.PrimarySmtpAddress)" `
                    -Object $mb -IsCritical $isExact
            }
        }
        else {
            Write-ConsoleLine "  [OK] No inactive mailboxes found"
        }
    }
    catch {
        Write-ConsoleLine "  [!] Inactive mailbox check unavailable (requires appropriate license): $($_.Exception.Message)"
    }

    # 4. EXOMailbox with all properties
    Write-Check "Deep Mailbox Scan with All Properties"
    try {
        $exoMailboxes = @(
            Get-EXOMailbox -ResultSize Unlimited -Properties DisplayName, Name, Alias, PrimarySmtpAddress, EmailAddresses, LegacyExchangeDN, ExternalDirectoryObjectId -ErrorAction Stop | Where-Object {
                $_.DisplayName -eq $TargetName -or
                $_.Name -eq $TargetName -or
                $_.Alias -eq $TargetName -or
                $_.PrimarySmtpAddress -like "$TargetName@*" -or
                (Test-WordBoundaryMatch -Text $_.DisplayName -Term $TargetName) -or
                (Test-WordBoundaryMatch -Text $_.Name -Term $TargetName)
            }
        )

        if ($exoMailboxes.Count -gt 0) {
            foreach ($mb in $exoMailboxes) {
                $isExact = ($mb.DisplayName -eq $TargetName) -or ($mb.Name -eq $TargetName) -or ($mb.Alias -eq $TargetName) -or ($mb.PrimarySmtpAddress -like "$TargetName@*")
                $matchType = if ($isExact) { "EXACT" } else { "PARTIAL" }
                $legacyDn = Get-ObjectPropertyValue -InputObject $mb -PropertyName 'LegacyExchangeDN'

                Write-Finding -Type "EXOMailbox-$($mb.RecipientTypeDetails) [$matchType]" `
                    -Details "DisplayName: '$($mb.DisplayName)', Alias: '$($mb.Alias)', LegacyDN: $legacyDn" `
                    -Object $mb -IsCritical $isExact
            }
        }
        else {
            Write-ConsoleLine "  [OK] No mailboxes found with EXO cmdlet"
        }
    }
    catch {
        Write-ConsoleLine "  [X] Error: $($_.Exception.Message)"
    }

    # 5. Distribution groups
    Write-Check "Checking ALL Distribution Group Types"
    try {
        $allGroups = @(
            Get-DistributionGroup -ResultSize Unlimited -ErrorAction Stop | Where-Object {
                $_.DisplayName -eq $TargetName -or
                $_.Name -eq $TargetName -or
                $_.Alias -eq $TargetName -or
                $_.PrimarySmtpAddress -like "$TargetName@*" -or
                (Test-WordBoundaryMatch -Text $_.DisplayName -Term $TargetName) -or
                (Test-WordBoundaryMatch -Text $_.Name -Term $TargetName)
            }
        )

        if ($allGroups.Count -gt 0) {
            foreach ($grp in $allGroups) {
                $isExact = ($grp.DisplayName -eq $TargetName) -or ($grp.Name -eq $TargetName) -or ($grp.Alias -eq $TargetName) -or ($grp.PrimarySmtpAddress -like "$TargetName@*")
                $matchType = if ($isExact) { "EXACT" } else { "PARTIAL" }

                Write-Finding -Type "$($grp.RecipientTypeDetails) [$matchType]" `
                    -Details "DisplayName: '$($grp.DisplayName)', Alias: '$($grp.Alias)', Email: $($grp.PrimarySmtpAddress)" `
                    -Object $grp -IsCritical $isExact
            }
        }
        else {
            Write-ConsoleLine "  [OK] No distribution groups found"
        }
    }
    catch {
        Write-ConsoleLine "  [X] Error: $($_.Exception.Message)"
    }

    # 6. Microsoft 365 Groups
    Write-Check "Checking Microsoft 365 Groups (Unified Groups)"
    try {
        $unifiedGroups = @(
            Get-UnifiedGroup -ResultSize Unlimited -ErrorAction Stop | Where-Object {
                $_.DisplayName -like "*$TargetName*" -or
                $_.Alias -like "*$TargetName*" -or
                $_.PrimarySmtpAddress -like "*$TargetName*"
            }
        )

        if ($unifiedGroups.Count -gt 0) {
            foreach ($grp in $unifiedGroups) {
                $isExact = ($grp.DisplayName -eq $TargetName) -or ($grp.Alias -eq $TargetName) -or ($grp.PrimarySmtpAddress -like "$TargetName@*")
                Write-Finding -Type "UnifiedGroup" `
                    -Details "DisplayName: '$($grp.DisplayName)', Alias: '$($grp.Alias)', Email: $($grp.PrimarySmtpAddress)" `
                    -Object $grp -IsCritical $isExact
            }
        }
        else {
            Write-ConsoleLine "  [OK] No M365 groups found"
        }
    }
    catch {
        Write-ConsoleLine "  [X] Error: $($_.Exception.Message)"
    }

    # 7. Dynamic Distribution Groups
    Write-Check "Checking Dynamic Distribution Groups"
    try {
        $dynamicGroups = @(
            Get-DynamicDistributionGroup -ResultSize Unlimited -ErrorAction Stop | Where-Object {
                $_.DisplayName -like "*$TargetName*" -or
                $_.Name -like "*$TargetName*" -or
                $_.Alias -like "*$TargetName*"
            }
        )

        if ($dynamicGroups.Count -gt 0) {
            foreach ($grp in $dynamicGroups) {
                $isExact = ($grp.DisplayName -eq $TargetName) -or ($grp.Name -eq $TargetName) -or ($grp.Alias -eq $TargetName)
                Write-Finding -Type "DynamicDistributionGroup" `
                    -Details "DisplayName: '$($grp.DisplayName)', Alias: '$($grp.Alias)', Email: $($grp.PrimarySmtpAddress)" `
                    -Object $grp -IsCritical $isExact
            }
        }
        else {
            Write-ConsoleLine "  [OK] No dynamic distribution groups found"
        }
    }
    catch {
        Write-ConsoleLine "  [X] Error: $($_.Exception.Message)"
    }

    # 8. Mail contacts & Mail users
    Write-Check "Checking Mail Contacts"
    try {
        $contacts = @(
            Get-MailContact -ResultSize Unlimited -ErrorAction Stop | Where-Object {
                $_.DisplayName -like "*$TargetName*" -or
                $_.Alias -like "*$TargetName*"
            }
        )

        if ($contacts.Count -gt 0) {
            foreach ($contact in $contacts) {
                $isExact = ($contact.DisplayName -eq $TargetName) -or ($contact.Alias -eq $TargetName)
                Write-Finding -Type "MailContact" `
                    -Details "DisplayName: '$($contact.DisplayName)', Alias: '$($contact.Alias)', External: $($contact.ExternalEmailAddress)" `
                    -Object $contact -IsCritical $isExact
            }
        }
        else {
            Write-ConsoleLine "  [OK] No mail contacts found"
        }
    }
    catch {
        Write-ConsoleLine "  [X] Error: $($_.Exception.Message)"
    }

    Write-Check "Checking Mail Users"
    try {
        $mailUsers = @(
            Get-MailUser -ResultSize Unlimited -ErrorAction Stop | Where-Object {
                $_.DisplayName -like "*$TargetName*" -or
                $_.Alias -like "*$TargetName*"
            }
        )

        if ($mailUsers.Count -gt 0) {
            foreach ($user in $mailUsers) {
                $isExact = ($user.DisplayName -eq $TargetName) -or ($user.Alias -eq $TargetName)
                Write-Finding -Type "MailUser" `
                    -Details "DisplayName: '$($user.DisplayName)', Alias: '$($user.Alias)', External: $($user.ExternalEmailAddress)" `
                    -Object $user -IsCritical $isExact
            }
        }
        else {
            Write-ConsoleLine "  [OK] No mail users found"
        }
    }
    catch {
        Write-ConsoleLine "  [X] Error: $($_.Exception.Message)"
    }

    # 9. Remote mailboxes (hybrid)
    Write-Check "Checking Remote Mailboxes (Hybrid Environments)"
    if (Get-Command Get-RemoteMailbox -ErrorAction SilentlyContinue) {
        try {
            $remoteMailboxes = @(
                Get-RemoteMailbox -ResultSize Unlimited -ErrorAction Stop | Where-Object {
                    $_.DisplayName -like "*$TargetName*" -or
                    $_.Alias -like "*$TargetName*"
                }
            )
            if ($remoteMailboxes.Count -gt 0) {
                foreach ($mb in $remoteMailboxes) {
                    $isExact = ($mb.DisplayName -eq $TargetName) -or ($mb.Alias -eq $TargetName)
                    Write-Finding -Type "RemoteMailbox" `
                        -Details "DisplayName: '$($mb.DisplayName)', Alias: '$($mb.Alias)', RemoteRoutingAddress: $($mb.RemoteRoutingAddress)" `
                        -Object $mb -IsCritical $isExact
                }
            }
            else {
                Write-ConsoleLine "  [OK] No remote mailboxes found"
            }
        }
        catch {
            Write-ConsoleLine "  [!] Remote mailbox check failed: $($_.Exception.Message)"
        }
    }
    else {
        Write-ConsoleLine "  [!] Remote mailbox cmdlet not available (not a hybrid environment)"
    }

    # 10. Arbitration and system mailboxes
    Write-Check "Checking System and Arbitration Mailboxes"
    try {
        $systemMailboxes = @(
            Get-Mailbox -RecipientTypeDetails ArbitrationMailbox -ResultSize Unlimited -ErrorAction SilentlyContinue | Where-Object {
                $_.DisplayName -like "*$TargetName*" -or
                $_.Name -like "*$TargetName*" -or
                $_.Alias -like "*$TargetName*"
            }
        )
        if ($systemMailboxes.Count -gt 0) {
            foreach ($mb in $systemMailboxes) {
                $isExact = ($mb.DisplayName -eq $TargetName) -or ($mb.Name -eq $TargetName) -or ($mb.Alias -eq $TargetName)
                Write-Finding -Type "SystemMailbox-Arbitration" `
                    -Details "DisplayName: '$($mb.DisplayName)', Alias: '$($mb.Alias)'" `
                    -Object $mb -IsCritical $isExact
            }
        }
        else {
            Write-ConsoleLine "  [OK] No system mailboxes found"
        }
    }
    catch {
        Write-ConsoleLine "  [!] System mailbox check unavailable in this Exchange Online version"
    }

    # 11. Public folder mailboxes
    Write-Check "Checking Public Folder Mailboxes"
    try {
        $pfMailboxes = @(
            Get-Mailbox -RecipientTypeDetails PublicFolderMailbox -ResultSize Unlimited -ErrorAction SilentlyContinue | Where-Object {
                $_.DisplayName -like "*$TargetName*" -or
                $_.Alias -like "*$TargetName*"
            }
        )
        if ($pfMailboxes.Count -gt 0) {
            foreach ($mb in $pfMailboxes) {
                $isExact = ($mb.DisplayName -eq $TargetName) -or ($mb.Alias -eq $TargetName)
                Write-Finding -Type "PublicFolderMailbox" `
                    -Details "DisplayName: '$($mb.DisplayName)', Alias: '$($mb.Alias)'" `
                    -Object $mb -IsCritical $isExact
            }
        }
        else {
            Write-ConsoleLine "  [OK] No public folder mailboxes found"
        }
    }
    catch {
        Write-ConsoleLine "  [!] Public folder mailbox check unavailable"
    }

    # 12. Check Entra ID / Azure AD Users via Get-User
    Write-Check "Checking Entra ID Users via Get-User"
    try {
        $adUsers = @(
            Get-User -ResultSize Unlimited -ErrorAction Stop | Where-Object {
                $_.DisplayName -eq $TargetName -or
                $_.Name -eq $TargetName -or
                $_.SamAccountName -eq $TargetName -or
                $_.WindowsEmailAddress -like "$TargetName@*" -or
                (Test-WordBoundaryMatch -Text $_.DisplayName -Term $TargetName) -or
                (Test-WordBoundaryMatch -Text $_.Name -Term $TargetName)
            }
        )

        if ($adUsers.Count -gt 0) {
            foreach ($user in $adUsers) {
                $matchingFields = @()
                $criticalMatches = @()

                if ($user.DisplayName -eq $TargetName) {
                    $matchingFields += "DisplayName: '$($user.DisplayName)' [EXACT]"
                    $criticalMatches += "DisplayName"
                }
                elseif (Test-WordBoundaryMatch -Text $user.DisplayName -Term $TargetName) {
                    $matchingFields += "DisplayName: '$($user.DisplayName)' [contains word]"
                }

                if ($user.Name -eq $TargetName) {
                    $matchingFields += "Name: '$($user.Name)' [EXACT - BLOCKS CREATION]"
                    $criticalMatches += "Name"
                }
                elseif (Test-WordBoundaryMatch -Text $user.Name -Term $TargetName) {
                    $matchingFields += "Name: '$($user.Name)' [contains word]"
                }

                if ($user.SamAccountName -eq $TargetName) {
                    $matchingFields += "SamAccountName/mailNickname: '$($user.SamAccountName)' [EXACT - BLOCKS CREATION]"
                    $criticalMatches += "SamAccountName/mailNickname"
                }
                elseif (Test-WordBoundaryMatch -Text $user.SamAccountName -Term $TargetName) {
                    $matchingFields += "SamAccountName/mailNickname: '$($user.SamAccountName)' [contains word]"
                }

                if ($user.WindowsEmailAddress -like "$TargetName@*") {
                    $matchingFields += "WindowsEmailAddress: '$($user.WindowsEmailAddress)' [EXACT]"
                    $criticalMatches += "WindowsEmailAddress"
                }
                elseif (Test-WordBoundaryMatch -Text $user.WindowsEmailAddress -Term $TargetName) {
                    $matchingFields += "WindowsEmailAddress: '$($user.WindowsEmailAddress)' [contains word]"
                }

                if ($matchingFields.Count -eq 0) { continue }

                $associatedMailbox = $null
                if ($user.RecipientType -ne "User") {
                    try {
                        $associatedMailbox = Get-Mailbox -Identity $user.UserPrincipalName -ErrorAction SilentlyContinue
                        if ($associatedMailbox -and $associatedMailbox.Alias -eq $TargetName) {
                            $criticalMatches += "Mailbox.Alias"
                        }
                    }
                    catch {
                        Write-Verbose "Mailbox lookup skipped for $($user.UserPrincipalName): $($_.Exception.Message)"
                    }
                }

                $isCriticalUser = ($criticalMatches.Count -gt 0)
                $findingType = if ($isCriticalUser) {
                    "EntraID-User [EXACT MATCH - BLOCKS CREATION]"
                }
                else {
                    "EntraID-User [Partial/Word match - Reference only]"
                }

                Write-Finding -Type $findingType `
                    -Details "UPN: $($user.UserPrincipalName), RecipientType: $($user.RecipientType)" `
                    -Object $user -IsCritical $isCriticalUser
                Write-ConsoleLine "     Matching Fields: $($matchingFields -join ' | ')"

                if ($isCriticalUser) {
                    $suggestedName = Get-SuggestedAlias -UserObject $user
                    Write-ConsoleLine "     [BLOCK] Critical conflict on: $($criticalMatches -join ', ')"
                    Write-ConsoleLine "     Suggested fix commands:"
                    Write-ConsoleLine "       Set-User -Identity '$($user.UserPrincipalName)' -Name '$($user.DisplayName)'"
                    if ($user.SamAccountName -eq $TargetName -or ($associatedMailbox -and $associatedMailbox.Alias -eq $TargetName)) {
                        Write-ConsoleLine "       Set-Mailbox -Identity '$($user.UserPrincipalName)' -Alias '$suggestedName'"
                    }
                }
            }
        }
        else {
            Write-ConsoleLine "  [OK] No Entra ID users found"
        }
    }
    catch {
        Write-ConsoleLine "  [X] Error: $($_.Exception.Message)"
    }

    # 13. Server-side exact Get-Recipient OPATH filter
    Write-Check "Checking Exact Match with Recipient Filter"
    try {
        $exactDisplayName = @(Get-Recipient -Filter "DisplayName -eq '$escapedOpath'" -ResultSize Unlimited -ErrorAction Stop)
        $exactAlias = @(Get-Recipient -Filter "Alias -eq '$escapedOpath'" -ResultSize Unlimited -ErrorAction Stop)
        $exactName = @(Get-Recipient -Filter "Name -eq '$escapedOpath'" -ResultSize Unlimited -ErrorAction Stop)

        $seenKeys = @{}
        $allExact = @()
        foreach ($item in @($exactDisplayName + $exactAlias + $exactName)) {
            if ($null -eq $item) { continue }
            $key = [string](Get-ObjectPropertyValue -InputObject $item -PropertyName 'Guid')
            if ([string]::IsNullOrWhiteSpace($key)) {
                $key = [string](Get-ObjectPropertyValue -InputObject $item -PropertyName 'DistinguishedName')
            }
            if ([string]::IsNullOrWhiteSpace($key)) {
                $key = "$($item.Name)|$($item.Alias)|$($item.PrimarySmtpAddress)"
            }
            if (-not $seenKeys.ContainsKey($key)) {
                $seenKeys[$key] = $true
                $allExact += $item
            }
        }

        if ($allExact.Count -gt 0) {
            Write-ConsoleLine "  [!] EXACT MATCHES FOUND (most likely cause):"
            foreach ($item in $allExact) {
                $exactMatchFields = @()
                if ($item.DisplayName -eq $TargetName) { $exactMatchFields += "DisplayName" }
                if ($item.Alias -eq $TargetName) { $exactMatchFields += "Alias" }
                if ($item.Name -eq $TargetName) { $exactMatchFields += "Name" }

                Write-Finding -Type "EXACT-$($item.RecipientTypeDetails)" `
                    -Details "DisplayName: '$($item.DisplayName)', Name: '$($item.Name)', Alias: '$($item.Alias)', Email: $($item.PrimarySmtpAddress)" `
                    -Object $item -IsCritical $true
                Write-ConsoleLine "     [BLOCK] CONFLICT ON: $($exactMatchFields -join ', ')"
            }
        }
        else {
            Write-ConsoleLine "  [OK] No exact matches found"
        }
    }
    catch {
        Write-ConsoleLine "  [X] Error: $($_.Exception.Message)"
    }

    # 13B. Cross-reference all findings safely
    Write-Check "Cross-Referencing All Findings with '$TargetName'"
    if (@($script:findings).Count -gt 0) {
        $critCount = 0
        $refCount = 0

        foreach ($finding in $script:findings) {
            $obj = $finding.Object
            $conflictReasons = @()
            $hasExact = $false

            $dispVal = Get-ObjectPropertyValue -InputObject $obj -PropertyName 'DisplayName'
            $nameVal = Get-ObjectPropertyValue -InputObject $obj -PropertyName 'Name'
            $aliasVal = Get-ObjectPropertyValue -InputObject $obj -PropertyName 'Alias'
            $smtpVal = Get-ObjectPropertyValue -InputObject $obj -PropertyName 'PrimarySmtpAddress'
            $proxyVal = Get-ObjectPropertyValue -InputObject $obj -PropertyName 'EmailAddresses'

            if ($dispVal -eq $TargetName) {
                $conflictReasons += "DisplayName='$dispVal' (EXACT match)"
                $hasExact = $true
            }
            elseif (Test-WordBoundaryMatch -Text $dispVal -Term $TargetName) {
                $conflictReasons += "DisplayName='$dispVal' (contains word '$TargetName' - reference only)"
            }

            if ($nameVal -eq $TargetName) {
                $conflictReasons += "Name='$nameVal' (EXACT match - THIS WILL BLOCK CREATION)"
                $hasExact = $true
            }
            elseif (Test-WordBoundaryMatch -Text $nameVal -Term $TargetName) {
                $conflictReasons += "Name='$nameVal' (contains word '$TargetName' - reference only)"
            }

            if ($aliasVal -eq $TargetName) {
                $conflictReasons += "Alias='$aliasVal' (EXACT match - THIS WILL BLOCK CREATION)"
                $hasExact = $true
            }
            elseif (Test-WordBoundaryMatch -Text $aliasVal -Term $TargetName) {
                $conflictReasons += "Alias='$aliasVal' (contains word '$TargetName' - reference only)"
            }

            if ($smtpVal -like "$TargetName@*") {
                $conflictReasons += "PrimarySmtpAddress='$smtpVal' (EXACT - WILL BLOCK)"
                $hasExact = $true
            }
            elseif ($smtpVal -like "*$TargetName*") {
                $conflictReasons += "PrimarySmtpAddress='$smtpVal' (contains '$TargetName' - reference only)"
            }

            if (Test-ProxyAddressConflict -EmailAddresses $proxyVal -Term $TargetName) {
                $conflictReasons += "EmailAddresses contains proxy address for '$TargetName@*' (EXACT - WILL BLOCK)"
                $hasExact = $true
            }

            if ($conflictReasons.Count -gt 0) {
                if ($hasExact) { $critCount++ } else { $refCount++ }
                Write-ConsoleLine "  [$($finding.Type)] $(if ($hasExact) { 'CRITICAL' } else { 'Reference' })"
                Write-ConsoleLine "    Object: $($finding.Details)"
                foreach ($reason in $conflictReasons) {
                    Write-ConsoleLine "      - $reason"
                }
            }
        }

        Write-ConsoleLine "  Summary: $critCount CRITICAL conflict(s), $refCount reference item(s)"
        if ($critCount -eq 0) {
            Write-ConsoleLine "  [OK] No EXACT matches found - name should be available!"
        }
    }
    else {
        Write-ConsoleLine "  No findings to analyze"
    }

    # 14. Simulated creation (-WhatIf, strictly read-only)
    if (-not $NoWhatIf) {
        Write-Check "Attempting Simulated Creation (WhatIf)"
        Write-ConsoleLine "  Testing: New-Mailbox -Shared -Name '$TargetName' -Alias '$TargetName' -WhatIf"
        try {
            $whatIfOutput = New-Mailbox -Shared -Name $TargetName -Alias $TargetName -WhatIf -ErrorAction Stop 2>&1
            Write-ConsoleLine "  Result: $whatIfOutput"
        }
        catch {
            Write-ConsoleLine "  [X] Error during simulation: $($_.Exception.Message)"
            if ($_.Exception.Message -like "*already*") {
                Write-ConsoleLine "     This confirms the name conflict!"
            }
        }
    }

    # SUMMARY
    $criticalList = @($script:findings | Where-Object { $_.IsCritical })
    $referenceList = @($script:findings | Where-Object { -not $_.IsCritical })

    Write-ConsoleLine ""
    Write-ConsoleLine "================================================================================"
    Write-ConsoleLine "                              DIAGNOSTIC SUMMARY"
    Write-ConsoleLine "================================================================================"
    Write-ConsoleLine "Total Findings     : $(@($script:findings).Count)"
    Write-ConsoleLine "Critical Conflicts : $($criticalList.Count)"
    Write-ConsoleLine "Reference Items    : $($referenceList.Count)"

    if ($criticalList.Count -eq 0) {
        Write-ConsoleLine ""
        Write-ConsoleLine "[OK] No blocking conflicts found for '$TargetName'."
        Write-ConsoleLine "Suggested creation command:"
        Write-ConsoleLine "  New-Mailbox -Shared -Name '$TargetName' -Alias '$TargetName' -PrimarySmtpAddress '$TargetName@$TargetDomain'"
    }
    else {
        Write-ConsoleLine ""
        Write-ConsoleLine "[!] BLOCKING CONFLICTS IDENTIFIED:"
        foreach ($group in ($criticalList | Group-Object -Property Type)) {
            Write-ConsoleLine "  [$($group.Name)] - $($group.Count) item(s):"
            foreach ($item in $group.Group) {
                Write-ConsoleLine "    * $($item.Details)"
            }
        }
    }

    if (-not $NoExport) {
        $resolvedXmlPath = if (-not [string]::IsNullOrWhiteSpace($OutputXmlPath)) {
            $OutputXmlPath
        }
        else {
            Join-Path ([System.IO.Path]::GetTempPath()) "NameConflict_$(Get-Date -Format 'yyyyMMdd_HHmmss').xml"
        }

        try {
            $xmlDir = Split-Path -Parent $resolvedXmlPath
            if ($xmlDir -and -not (Test-Path -Path $xmlDir)) {
                New-Item -ItemType Directory -Path $xmlDir -Force -ErrorAction Stop | Out-Null
            }
            $script:findings | Export-Clixml -Path $resolvedXmlPath -ErrorAction Stop
            Write-ConsoleLine ""
            Write-ConsoleLine "Detailed results exported to: $resolvedXmlPath"
        }
        catch {
            Write-ConsoleLine "  [!] Failed to export XML results: $($_.Exception.Message)"
        }
    }

    Write-ConsoleLine ("=" * 80)
    return $script:findings
}

# Main execution (skipped when dot-sourced for testing)
if ($MyInvocation.InvocationName -ne '.') {
    Write-ConsoleLine ""
    Write-ConsoleLine "================================================================================"
    Write-ConsoleLine "                    SHARED MAILBOX CONFLICT DIAGNOSTIC v3.0"
    Write-ConsoleLine "================================================================================"

    if ([string]::IsNullOrWhiteSpace($SearchName)) {
        if ($NoPrompt) {
            throw "Parameter -SearchName is required when -NoPrompt is specified."
        }
        Write-ConsoleLine ""
        Write-ConsoleLine "This script searches for conflicts across Exchange Online and Entra ID."
        do {
            $SearchName = Read-Host "Enter the name/alias you're trying to create (e.g., 'sales', 'info')"
            if ([string]::IsNullOrWhiteSpace($SearchName)) {
                Write-ConsoleLine "  [X] Name cannot be empty. Please try again."
            }
        } while ([string]::IsNullOrWhiteSpace($SearchName))
    }

    $SearchName = $SearchName.Trim()

    if (-not (Test-ExchangeConnection)) {
        exit 1
    }

    $resolvedDomain = Resolve-TargetDomain -RequestedDomain $DomainName -NoPromptMode:$NoPrompt

    $diagnosticResults = Invoke-NameConflictDiagnostic `
        -TargetName $SearchName `
        -TargetDomain $resolvedDomain `
        -OutputXmlPath $ExportPath `
        -NoExport:$SkipExport `
        -NoWhatIf:$SkipWhatIf

    if ($PassThru) {
        $diagnosticResults
    }
}
