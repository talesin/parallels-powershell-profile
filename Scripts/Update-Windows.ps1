#!/usr/bin/env pwsh
#Requires -Version 7.0
#Requires -RunAsAdministrator
<#
.SYNOPSIS
    Installs pending Windows updates and optionally upgrades winget packages.

.DESCRIPTION
    Uses the PSWindowsUpdate module to search for and install all available Windows
    updates. The module is installed from PSGallery automatically if not present.

    Optionally runs 'winget upgrade --all' to update all winget-managed packages.

.PARAMETER WinGet
    Also run 'winget upgrade --all' to upgrade all winget-managed packages.

.PARAMETER AutoReboot
    Allow an automatic reboot if any update requires it. Without this switch the
    script will report that a reboot is needed but will not reboot automatically.

.PARAMETER KBArticleID
    One or more KB article IDs to install (e.g. KB5034441). When omitted all
    available updates are installed.

.EXAMPLE
    .\Update-Windows.ps1

    Install all pending Windows updates. Warn if a reboot is required.

.EXAMPLE
    .\Update-Windows.ps1 -WinGet

    Install all pending Windows updates and upgrade all winget packages.

.EXAMPLE
    .\Update-Windows.ps1 -AutoReboot -WinGet

    Install all updates, upgrade winget packages, and reboot automatically if required.

.EXAMPLE
    .\Update-Windows.ps1 -KBArticleID KB5034441 -WhatIf

    Preview installing a specific KB without making any changes.
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [switch]$WinGet,

    [switch]$AutoReboot,

    [ValidatePattern('^KB\d+$')]
    [string[]]$KBArticleID
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Install-PSWindowsUpdateModule {
    [CmdletBinding(SupportsShouldProcess)]
    param()

    if (Get-Module -ListAvailable -Name PSWindowsUpdate) {
        return
    }

    if (-not $PSCmdlet.ShouldProcess('PSWindowsUpdate', 'Install module from PSGallery')) {
        return
    }

    Write-Verbose 'PSWindowsUpdate module not found — installing from PSGallery...'
    $installSplat = @{
        Name               = 'PSWindowsUpdate'
        Scope              = 'AllUsers'
        Force              = $true
        AllowClobber       = $true
        SkipPublisherCheck = $true
        ErrorAction        = 'Stop'
    }
    try {
        Install-Module @installSplat
    }
    catch {
        throw "Failed to install PSWindowsUpdate from PSGallery: $_"
    }
    Write-Verbose 'PSWindowsUpdate installed.'
}

function Invoke-WindowsUpdate {
    [CmdletBinding(SupportsShouldProcess)]
    param()

    try {
        Import-Module PSWindowsUpdate -Force -ErrorAction Stop
    }
    catch {
        throw "Failed to import PSWindowsUpdate module: $_"
    }

    $searchSplat = @{
        AcceptAll = $true
        Verbose   = ($VerbosePreference -eq 'Continue')
    }
    if ($KBArticleID) {
        $searchSplat['KBArticleID'] = $KBArticleID
        Write-Verbose "Searching for updates: $($KBArticleID -join ', ')..."
    }
    else {
        Write-Verbose 'Searching for available Windows updates...'
    }

    $available = Get-WindowsUpdate @searchSplat
    if (-not $available) {
        Write-Information 'No Windows updates available.' -InformationAction Continue
        return
    }

    Write-Information "$($available.Count) update(s) found:" -InformationAction Continue

    if (-not $PSCmdlet.ShouldProcess('Windows Updates', 'Install')) {
        $available | Format-Table -AutoSize -Property KB, Size, Title
        return
    }

    $available | Format-Table -AutoSize -Property KB, Size, Title

    $installSplat = @{
        AcceptAll  = $true
        AutoReboot = $AutoReboot.IsPresent
        Verbose    = ($VerbosePreference -eq 'Continue')
    }
    if ($KBArticleID) {
        $installSplat['KBArticleID'] = $KBArticleID
    }

    Install-WindowsUpdate @installSplat

    if (Get-WURebootStatus -Silent) {
        if ($AutoReboot) {
            Write-Information 'Reboot initiated by Windows Update.' -InformationAction Continue
        }
        else {
            Write-Warning 'A reboot is required to complete the installation. Reboot when ready.'
        }
    }
    else {
        Write-Information 'All updates installed successfully.' -InformationAction Continue
    }
}

function Invoke-WinGetUpgrade {
    [CmdletBinding(SupportsShouldProcess)]
    param()

    $wingetCmd = Get-Command winget -ErrorAction SilentlyContinue
    if (-not $wingetCmd) {
        Write-Warning 'winget not found on PATH — skipping package upgrades.'
        return
    }

    if (-not $PSCmdlet.ShouldProcess('winget packages', 'Upgrade all')) {
        return
    }

    Write-Information 'Upgrading winget packages...' -InformationAction Continue
    winget upgrade --all --include-unknown
}

# --- main ---

Install-PSWindowsUpdateModule
Invoke-WindowsUpdate

if ($WinGet) {
    Invoke-WinGetUpgrade
}
