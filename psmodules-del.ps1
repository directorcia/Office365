<# CIAOPS
Script provided as is. Use at own risk. No guarantees or warranty provided.

Source - https://github.com/directorcia/Office365/blob/master/psmodules-del.ps1

Description - Remove old versions of PowerShell modules

Prerequisites - PowerShell 5.1 or later

Remove-OldPSModules -ModuleNames "Microsoft.Graph", "Microsoft.Online.SharePoint.PowerShell"

More scripts available by joining http://www.ciaopspatron.com

#>

function ConvertTo-ModuleVersionKey {
    <#
    .SYNOPSIS
        Converts a module version string (including SemVer prerelease labels) into a sortable key.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowNull()]
        [object]$Version
    )

    if ($null -eq $Version) {
        return [PSCustomObject]@{ Base = [version]'0.0'; IsStable = 1; PreRelease = '' }
    }

    $raw = ([string]$Version).Trim()
    $baseText = ($raw -split '[-+]', 2)[0]
    $parsed = $null
    if (-not [version]::TryParse($baseText, [ref]$parsed)) {
        if ($baseText -match '^\d+$') {
            $parsed = [version]::new([int]$baseText, 0)
        }
        else {
            $parsed = [version]'0.0'
        }
    }

    $preRelease = ''
    $isStable = 1
    if ($raw -match '^[^-+]+-([^+]+)') {
        $preRelease = $Matches[1]
        $isStable = 0
    }

    return [PSCustomObject]@{
        Base       = $parsed
        IsStable   = $isStable
        PreRelease = $preRelease
    }
}

function Remove-OldPSModules {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $false)]
        [string[]]$ModuleNames = @(),

        [Parameter(Mandatory = $false)]
        [switch]$ConfirmUninstall,

        [Parameter(Mandatory = $false)]
        [switch]$SummaryOnly
    )

    # Track summary metrics locally
    $totalModulesProcessed = 0
    $totalVersionsRemoved = 0
    $totalVersionsWouldRemove = 0
    $totalVersionsSkipped = 0
    $totalErrors = 0
    $moduleSummaries = New-Object System.Collections.Generic.List[object]
    $isSimulation = [bool]$WhatIfPreference

    # Display script header
    Write-Host "`n========================================================" -ForegroundColor Cyan
    Write-Host "  PowerShell Module Version Cleanup Tool" -ForegroundColor Cyan
    Write-Host "  $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" -ForegroundColor Cyan
    Write-Host "========================================================`n" -ForegroundColor Cyan

    if ($isSimulation) {
        Write-Host "RUNNING IN SIMULATION MODE (WhatIf). No modules will be removed." -ForegroundColor Yellow
        Write-Host "Use without -WhatIf to perform actual removal.`n" -ForegroundColor Yellow
    }

    # Build a lookup of installed versions (single scan when processing all modules)
    $versionsByModule = @{}
    if (-not $ModuleNames -or $ModuleNames.Count -eq 0) {
        Write-Host "No specific modules specified. Scanning all installed modules..." -ForegroundColor Cyan
        $allInstalled = @(Get-InstalledModule -AllVersions -ErrorAction SilentlyContinue)
        if ($allInstalled.Count -eq 0) {
            Write-Host "No modules found installed via PowerShellGet." -ForegroundColor Red
            return
        }

        foreach ($mod in $allInstalled) {
            if (-not $versionsByModule.ContainsKey($mod.Name)) {
                $versionsByModule[$mod.Name] = New-Object System.Collections.Generic.List[object]
            }
            $versionsByModule[$mod.Name].Add($mod)
        }

        $ModuleNames = @($versionsByModule.Keys | Sort-Object -Unique)
        Write-Host "Found $($ModuleNames.Count) installed module(s):" -ForegroundColor Green

        Write-Host "`nINSTALLED MODULES:" -ForegroundColor Cyan
        foreach ($module in $ModuleNames) {
            Write-Host "  - $module" -ForegroundColor Gray
        }
        Write-Host ""
    }
    else {
        $ModuleNames = @($ModuleNames | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object -Unique)
        Write-Host "Processing specified modules:" -ForegroundColor Cyan
        foreach ($module in $ModuleNames) {
            Write-Host "  - $module" -ForegroundColor Gray
        }
        Write-Host ""
    }

    $progressParams = @{
        Activity        = "Processing PowerShell Modules"
        Status          = "Starting module cleanup"
        PercentComplete = 0
    }
    Write-Progress @progressParams

    $moduleCounter = 0
    foreach ($ModuleName in $ModuleNames) {
        $moduleCounter++
        $progressParams.PercentComplete = [int](($moduleCounter / [Math]::Max($ModuleNames.Count, 1)) * 100)
        $progressParams.Status = "Processing module $moduleCounter of $($ModuleNames.Count): $ModuleName"
        Write-Progress @progressParams

        $moduleSummary = [PSCustomObject]@{
            Name               = $ModuleName
            LatestVersion      = "N/A"
            RemovedVersions    = 0
            WouldRemoveVersions = 0
            SkippedVersions    = 0
            Error              = $null
        }

        try {
            if (-not $SummaryOnly) {
                Write-Host "`n== Processing module: $ModuleName ==" -ForegroundColor Magenta
            }

            if ($versionsByModule.ContainsKey($ModuleName)) {
                $rawVersions = $versionsByModule[$ModuleName].ToArray()
            }
            else {
                $rawVersions = @(Get-InstalledModule -Name $ModuleName -AllVersions -ErrorAction Stop)
            }

            # Sort by parsed version (and SemVer prerelease: stable > prerelease) descending
            $installedModules = @(
                $rawVersions | Sort-Object `
                    @{ Expression = { (ConvertTo-ModuleVersionKey $_.Version).Base }; Descending = $true }, `
                    @{ Expression = { (ConvertTo-ModuleVersionKey $_.Version).IsStable }; Descending = $true }, `
                    @{ Expression = { (ConvertTo-ModuleVersionKey $_.Version).PreRelease }; Descending = $true }
            )

            if ($installedModules.Count -gt 1) {
                $latestVersion = $installedModules[0]
                $moduleSummary.LatestVersion = $latestVersion.Version

                if (-not $SummaryOnly) {
                    Write-Host "Found $($installedModules.Count) versions of '$ModuleName':" -ForegroundColor White
                    Write-Host "  - Latest: v$($latestVersion.Version) (will be kept)" -ForegroundColor Green
                    Write-Host "  - Older versions:" -ForegroundColor Yellow
                    for ($i = 1; $i -lt $installedModules.Count; $i++) {
                        $simPrefix = if ($isSimulation) { "[SIMULATION] " } else { "" }
                        Write-Host "    $simPrefix[v$($installedModules[$i].Version)] Published: $($installedModules[$i].PublishedDate)" -ForegroundColor Yellow
                    }
                }

                $moduleErrors = New-Object System.Collections.Generic.List[string]
                for ($i = 1; $i -lt $installedModules.Count; $i++) {
                    $olderVersion = $installedModules[$i]

                    if ($ConfirmUninstall) {
                        if (-not $SummaryOnly) {
                            Write-Host "`nOlder version: v$($olderVersion.Version)" -NoNewline
                            Write-Host " [Published: $($olderVersion.PublishedDate)]" -ForegroundColor Gray
                        }

                        $confirmationResult = Read-Host "Confirm removal? (Y/N)"
                        if ($confirmationResult.Trim() -notmatch '^[Yy](es)?$') {
                            $totalVersionsSkipped++
                            $moduleSummary.SkippedVersions++
                            if (-not $SummaryOnly) {
                                Write-Host "  [SKIP] Skipped removal of v$($olderVersion.Version)" -ForegroundColor Yellow
                            }
                            continue
                        }
                    }

                    if ($PSCmdlet.ShouldProcess("$ModuleName v$($olderVersion.Version)", "Uninstall old module version")) {
                        try {
                            Uninstall-Module -Name $ModuleName -RequiredVersion $olderVersion.Version -Force -Confirm:$false -ErrorAction Stop
                            $totalVersionsRemoved++
                            $moduleSummary.RemovedVersions++
                            if (-not $SummaryOnly) {
                                Write-Host "  [OK] Removed v$($olderVersion.Version)" -ForegroundColor Green
                            }
                        }
                        catch {
                            $totalErrors++
                            $errMsg = "v$($olderVersion.Version): $($_.Exception.Message)"
                            $moduleErrors.Add($errMsg)
                            if (-not $SummaryOnly) {
                                Write-Host "  [ERROR] Failed to remove v$($olderVersion.Version): $($_.Exception.Message)" -ForegroundColor Red
                            }
                        }
                    }
                    elseif ($isSimulation) {
                        $totalVersionsWouldRemove++
                        $moduleSummary.WouldRemoveVersions++
                        if (-not $SummaryOnly) {
                            Write-Host "  [SIMULATION] Would remove v$($olderVersion.Version)" -ForegroundColor Cyan
                        }
                    }
                    else {
                        $totalVersionsSkipped++
                        $moduleSummary.SkippedVersions++
                    }
                }

                if ($moduleErrors.Count -gt 0) {
                    $moduleSummary.Error = ($moduleErrors -join '; ')
                }

                if (-not $SummaryOnly) {
                    Write-Host "`n[OK] Kept latest version of $ModuleName : v$($latestVersion.Version)" -ForegroundColor Green
                }
                $totalModulesProcessed++
            }
            elseif ($installedModules.Count -eq 1) {
                $moduleSummary.LatestVersion = $installedModules[0].Version
                if (-not $SummaryOnly) {
                    Write-Host "Only one version found for '$ModuleName': v$($installedModules[0].Version)" -ForegroundColor Yellow
                    Write-Host "No cleanup needed." -ForegroundColor Yellow
                }
                $totalModulesProcessed++
            }
            else {
                if (-not $SummaryOnly) {
                    Write-Host "No versions of '$ModuleName' found installed via PowerShellGet." -ForegroundColor Yellow
                }
            }
        }
        catch {
            $totalErrors++
            $errorMessage = $_.Exception.Message
            $moduleSummary.Error = $errorMessage

            if (-not $SummaryOnly) {
                Write-Host "[ERROR] Error processing module '$ModuleName': $errorMessage" -ForegroundColor Red
            }
        }

        $moduleSummaries.Add($moduleSummary)
    }

    Write-Progress -Activity "Processing PowerShell Modules" -Completed

    # Display summary report
    Write-Host "`n========================================================" -ForegroundColor Cyan
    Write-Host "  SUMMARY REPORT" -ForegroundColor Cyan
    Write-Host "========================================================" -ForegroundColor Cyan
    Write-Host "Total modules processed: $totalModulesProcessed" -ForegroundColor White
    if ($isSimulation) {
        $wouldColor = if ($totalVersionsWouldRemove -gt 0) { "Cyan" } else { "White" }
        Write-Host "Total versions that would be removed: [SIMULATION] $totalVersionsWouldRemove" -ForegroundColor $wouldColor
    }
    else {
        $removedColor = if ($totalVersionsRemoved -gt 0) { "Green" } else { "White" }
        Write-Host "Total versions removed: $totalVersionsRemoved" -ForegroundColor $removedColor
    }
    $skippedColor = if ($totalVersionsSkipped -gt 0) { "Yellow" } else { "White" }
    $errorColor = if ($totalErrors -gt 0) { "Red" } else { "White" }
    Write-Host "Total versions skipped: $totalVersionsSkipped" -ForegroundColor $skippedColor
    Write-Host "Total errors encountered: $totalErrors" -ForegroundColor $errorColor

    if ($moduleSummaries.Count -gt 0) {
        Write-Host "`nDETAILS BY MODULE:" -ForegroundColor Cyan
        foreach ($summary in $moduleSummaries) {
            $statusColor = if ($summary.Error) { "Red" } elseif ($summary.RemovedVersions -gt 0) { "Green" } elseif ($summary.WouldRemoveVersions -gt 0) { "Cyan" } else { "White" }
            Write-Host "  - $($summary.Name): " -ForegroundColor $statusColor -NoNewline
            Write-Host "Latest v$($summary.LatestVersion)" -ForegroundColor Green -NoNewline

            if ($summary.WouldRemoveVersions -gt 0) {
                Write-Host ", Would remove $($summary.WouldRemoveVersions) older version(s)" -ForegroundColor Cyan -NoNewline
            }
            elseif ($summary.RemovedVersions -gt 0) {
                Write-Host ", Removed $($summary.RemovedVersions) older version(s)" -ForegroundColor Green -NoNewline
            }

            if ($summary.SkippedVersions -gt 0) {
                Write-Host ", Skipped $($summary.SkippedVersions) version(s)" -ForegroundColor Yellow -NoNewline
            }

            if ($summary.Error) {
                Write-Host ", ERROR: $($summary.Error)" -ForegroundColor Red -NoNewline
            }

            Write-Host ""
        }
    }

    Write-Host "`nCleanup operation completed at $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" -ForegroundColor Cyan
    if ($isSimulation) {
        Write-Host "NOTE: This was a simulation run. Use without -WhatIf to perform actual removal." -ForegroundColor Yellow
    }
    Write-Host "========================================================`n" -ForegroundColor Cyan
}

# Example usage:
# Remove-OldPSModules                                                  # Process all modules without confirmation
# Remove-OldPSModules -SummaryOnly                                     # Only show summary info, minimize verbose output
# Remove-OldPSModules -ModuleNames "Microsoft.Graph", "Az"             # Process specific modules
# Remove-OldPSModules -ConfirmUninstall                                # Ask before each removal
# Remove-OldPSModules -WhatIf                                          # Simulation mode, no actual changes
# Remove-OldPSModules -ModuleNames "Az" -ConfirmUninstall -WhatIf      # Combine parameters as needed

# Run the script with your chosen parameters
Remove-OldPSModules -ConfirmUninstall