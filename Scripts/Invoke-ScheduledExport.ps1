#Requires -Version 7.0
<#
.SYNOPSIS
    Runs the notes export pipeline non-interactively if the MS Graph token is valid.

.DESCRIPTION
    Intended to be run on a schedule (e.g. every 30 minutes via Windows Task Scheduler).
    Checks the cached MS Graph token before proceeding — exits silently with code 0 when
    the token is expired or missing, so the scheduled task does not report failures for
    the normal "user hasn't authenticated recently" state.

    When the token is valid, runs in sequence:
      - Export-MeetingNotes.ps1  (this week's meetings + meeting chat messages)
      - Export-Mail.ps1          (mail from configured senders, this week)
      - Export-DirectMessages.ps1  (1:1 Teams chats)
      - Export-DirectMessages.ps1 -Group  (group Teams chats)

    Configuration is read from scheduled-export.config.json in the same directory.

.PARAMETER ConfigPath
    Path to the JSON configuration file. Defaults to scheduled-export.config.json in
    the same directory as this script.

.PARAMETER LogPath
    Directory for transcript log files. Defaults to logs/ in the same directory as this script.

.PARAMETER Register
    Registers this script as a Windows scheduled task ('Export Notes (Daily)') that runs
    every hour between 6:00 AM and 6:00 PM under the current interactive user account.
    Exits after registration without running the normal export pipeline. Warns if the task
    is already registered.

.PARAMETER Unregister
    Removes the 'Export Notes (Daily)' scheduled task. Exits after removal without running
    the normal export pipeline. Warns if the task does not exist.

.PARAMETER Interactive
    When the Graph token is expired or missing, calls Connect-MgGraphToken -Quiet to
    prompt for re-authentication before running the export pipeline. Without this switch,
    an expired token causes the script to exit silently (the default for scheduled runs).

.EXAMPLE
    # Run manually, prompting for auth if the token is expired
    .\Invoke-ScheduledExport.ps1 -Interactive

.EXAMPLE
    # Run manually to test (with a valid Graph token in cache)
    pwsh -NoProfile -File .\Invoke-ScheduledExport.ps1 -Verbose

.EXAMPLE
    # Register as a daily scheduled task (run once to set up)
    .\Invoke-ScheduledExport.ps1 -Register

.EXAMPLE
    # Remove the scheduled task
    .\Invoke-ScheduledExport.ps1 -Unregister
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
param(
    [ValidateNotNullOrEmpty()]
    [string]$ConfigPath = (Join-Path $PSScriptRoot 'scheduled-export.config.json'),

    [ValidateNotNullOrEmpty()]
    [string]$LogPath = (Join-Path $PSScriptRoot 'logs'),

    [switch]$Register,

    [switch]$Unregister,

    [switch]$Interactive
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

#region Register / Unregister

$taskName = 'Export Notes (Daily)'

if ($Register) {
    $existing = Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
    if ($existing) {
        Write-Warning "Task '$taskName' is already registered. Use -Unregister first to re-register."
        return
    }
    if ($PSCmdlet.ShouldProcess($taskName, 'Register scheduled task')) {
        $actionParams = @{
            Execute  = 'pwsh.exe'
            Argument = "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$PSCommandPath`""
        }
        $action = New-ScheduledTaskAction @actionParams
        $triggerParams = @{
            Once               = $true
            At                 = (Get-Date).Date.AddHours(6)
            RepetitionInterval = New-TimeSpan -Hours 1
            RepetitionDuration = New-TimeSpan -Hours 12
        }
        $trigger = New-ScheduledTaskTrigger @triggerParams
        $settingsParams = @{
            AllowStartIfOnBatteries    = $true
            DontStopIfGoingOnBatteries = $true
            StartWhenAvailable         = $true
            ExecutionTimeLimit         = New-TimeSpan -Minutes 15
            MultipleInstances          = 'IgnoreNew'
        }
        $settings  = New-ScheduledTaskSettingsSet @settingsParams
        $principal = New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive -RunLevel Limited
        $taskParams = @{
            TaskName    = $taskName
            Action      = $action
            Trigger     = $trigger
            Settings    = $settings
            Principal   = $principal
            Description = 'Exports meeting notes, mail, and messages hourly 6am-6pm when Graph token is valid.'
        }
        Register-ScheduledTask @taskParams | Out-Null
        Write-Output "Task '$taskName' registered."
    }
    return
}

if ($Unregister) {
    $existing = Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
    if (-not $existing) {
        Write-Warning "Task '$taskName' not found — nothing to remove."
        return
    }
    if ($PSCmdlet.ShouldProcess($taskName, 'Unregister scheduled task')) {
        Unregister-ScheduledTask -TaskName $taskName -Confirm:$false
        Write-Output "Task '$taskName' removed."
    }
    return
}

#endregion

#region Bootstrap — minimal environment setup without loading the full profile

$profileHome = Split-Path $PSScriptRoot -Parent
$env:PROFILE_HOME = $profileHome

if ([string]::IsNullOrEmpty($env:OneDrive)) {
    Write-Error "Required environment variable 'OneDrive' is not set. Is OneDrive running?"
    exit 1
}
$env:NOTES_PATH = Join-Path $env:OneDrive 'Documents\Notes'

# Ensure Scripts/ is on PATH so Format-Markdown.ps1 and ConvertFrom-DocumentAttachments.ps1 resolve
if ($env:Path -notlike "*$PSScriptRoot*") {
    $env:Path = "$PSScriptRoot;$env:Path"
}

Import-Module "$PSScriptRoot/MSGraph.psm1" -Force

#endregion

#region Logging

if (-not (Test-Path $LogPath)) {
    New-Item -ItemType Directory -Path $LogPath | Out-Null
}

$logFile = Join-Path $LogPath "export-$(Get-Date -Format 'yyyy-MM-ddTHHmm').log"
Start-Transcript -Path $logFile -Append | Out-Null

#endregion

try {

#region Config

$config = Get-Content $ConfigPath -Raw -ErrorAction Stop | ConvertFrom-Json

$convertAttachments = [bool]$config.convertAttachments
$includeAttachments = [bool]$config.includeAttachments
$minMinutes         = $config.tokenMinutesRemaining ?? 10
$logRetentionDays   = $config.logRetentionDays      ?? 30

#endregion

#region Log rotation

Get-ChildItem $LogPath -Filter '*.log' -ErrorAction SilentlyContinue |
    Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-$logRetentionDays) } |
    Remove-Item -Force -ErrorAction SilentlyContinue

#endregion

#region Token gate

Write-Output "[$(Get-Date -Format 'o')] Checking Graph token (min $minMinutes minutes remaining required)..."

if (-not (Test-MgGraphTokenValid -MinutesRemaining $minMinutes)) {
    if ($Interactive) {
        Write-Output "[$(Get-Date -Format 'o')] Token invalid or expiring — prompting for authentication..."
        Connect-MgGraphToken -Quiet
    }
    else {
        Write-Output "[$(Get-Date -Format 'o')] Token invalid or expiring within $minMinutes minutes — skipping export."
        return
    }
}

Write-Output "[$(Get-Date -Format 'o')] Token valid. Starting export."

#endregion

#region Pre-export snapshot

$exportDirs = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
if ($config.meetingNotes.enabled)   { $null = $exportDirs.Add('_meetings'); $null = $exportDirs.Add('_messages') }
if ($config.mail.enabled)           { $null = $exportDirs.Add('_mail') }
if ($config.directMessages.enabled) { $null = $exportDirs.Add('_people'); $null = $exportDirs.Add('_groups') }

if ($exportDirs.Count -gt 0 -and (Get-Command git -ErrorAction SilentlyContinue)) {
    try {
        $PSNativeCommandUseErrorActionPreference = $false
        $gitArgs = @('-C', $env:NOTES_PATH, 'add', '--') + $exportDirs
        & git @gitArgs 2>$null

        # $LASTEXITCODE must be read immediately after git diff — do not insert cmdlets between these two lines
        & git -C $env:NOTES_PATH diff --cached --quiet 2>$null
        if ($LASTEXITCODE -ne 0) {
            $timestamp = Get-Date -Format 'yyyy-MM-ddTHHmm'
            & git -C $env:NOTES_PATH commit -m "auto: pre-export snapshot $timestamp" --quiet 2>$null
            Write-Verbose "[$(Get-Date -Format 'o')] Committed pre-export snapshot."
        }
    }
    catch {
        Write-Warning "Pre-export snapshot skipped: $_"
    }
    finally {
        $PSNativeCommandUseErrorActionPreference = $true
    }
}

#endregion

#region Helpers

function Invoke-ExportStep {
    <#
    .SYNOPSIS
    Runs a named export action, capturing duration and any terminating error.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Name,

        [Parameter(Mandatory)]
        [scriptblock]$Action
    )

    Write-Host ""
    Write-Host "=== $Name ==="
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $null = & $Action
        $sw.Stop()
        return [PSCustomObject]@{
            Name     = $Name
            Status   = 'Success'
            Duration = $sw.Elapsed
            Error    = $null
        }
    }
    catch {
        $sw.Stop()
        Write-Warning "$Name failed: $_"
        return [PSCustomObject]@{
            Name     = $Name
            Status   = 'Failed'
            Duration = $sw.Elapsed
            Error    = $_.Exception.Message
        }
    }
}

#endregion

#region Exports

$startTime = Get-Date
$totalSw   = [System.Diagnostics.Stopwatch]::StartNew()
$results = [System.Collections.Generic.List[PSCustomObject]]::new()

# --- Meeting Notes ---
if ($config.meetingNotes.enabled) {
    $results.Add((Invoke-ExportStep -Name 'Meeting Notes' -Action {
        $params = @{ ThisWeek = $true }
        if ($includeAttachments) { $params['IncludeAttachments'] = $true }
        if ($convertAttachments) { $params['ConvertAttachments'] = $true }
        & "$PSScriptRoot/Export-MeetingNotes.ps1" @params
    }))
}

# --- Mail ---
if ($config.mail.enabled) {
    $senders = @($config.mail.from | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($senders.Count -eq 0) {
        Write-Output ""
        Write-Output "=== Mail ==="
        Write-Output "Skipped — no senders configured in mail.from (edit $ConfigPath to add addresses)."
    }
    else {
        $results.Add((Invoke-ExportStep -Name 'Mail' -Action {
            $params = @{
                ThisWeek = $true
                From     = $senders
            }
            if ($convertAttachments)          { $params['ConvertAttachments'] = $true }
            if ($config.mail.consolidated)    { $params['Consolidated']       = $true }
            & "$PSScriptRoot/Export-Mail.ps1" @params
        }))
    }
}

# --- Direct Messages (1:1) ---
if ($config.directMessages.enabled) {
    $results.Add((Invoke-ExportStep -Name 'Direct Messages (1:1)' -Action {
        $params = @{ LookbackDays = [int]$config.directMessages.lookbackDays }
        if ($includeAttachments)                  { $params['IncludeAttachments'] = $true }
        if ($convertAttachments)                  { $params['ConvertAttachments'] = $true }
        if ($config.directMessages.skipEmptyChats) { $params['SkipEmptyChats']   = $true }
        & "$PSScriptRoot/Export-DirectMessages.ps1" @params
    }))

    # --- Direct Messages (Group chats) ---
    $results.Add((Invoke-ExportStep -Name 'Direct Messages (Groups)' -Action {
        $params = @{
            Group        = $true
            LookbackDays = [int]$config.directMessages.lookbackDays
        }
        if ($includeAttachments)                  { $params['IncludeAttachments'] = $true }
        if ($convertAttachments)                  { $params['ConvertAttachments'] = $true }
        if ($config.directMessages.skipEmptyChats) { $params['SkipEmptyChats']   = $true }
        & "$PSScriptRoot/Export-DirectMessages.ps1" @params
    }))
}

$totalSw.Stop()

#endregion

#region Post-export snapshot

if ($exportDirs.Count -gt 0 -and (Get-Command git -ErrorAction SilentlyContinue)) {
    try {
        $PSNativeCommandUseErrorActionPreference = $false
        $gitArgs = @('-C', $env:NOTES_PATH, 'add', '--') + $exportDirs
        & git @gitArgs 2>$null

        # $LASTEXITCODE must be read immediately after git diff — do not insert cmdlets between these two lines
        & git -C $env:NOTES_PATH diff --cached --quiet 2>$null
        if ($LASTEXITCODE -ne 0) {
            $timestamp = Get-Date -Format 'yyyy-MM-ddTHHmm'
            & git -C $env:NOTES_PATH commit -m "auto: post-export snapshot $timestamp" --quiet 2>$null
            Write-Verbose "[$(Get-Date -Format 'o')] Committed post-export snapshot."
        }
    }
    catch {
        Write-Warning "Post-export snapshot skipped: $_"
    }
    finally {
        $PSNativeCommandUseErrorActionPreference = $true
    }
}

#endregion

#region Summary

Write-Output ""
Write-Output "=============================="
Write-Output "  Export Summary"
Write-Output "=============================="
Write-Output "  Started:        $($startTime.ToString('o'))"
Write-Output "  Total duration: $($totalSw.Elapsed.ToString('mm\:ss'))"
Write-Output ""

foreach ($r in $results) {
    $icon = if ($r.Status -eq 'Success') { '[OK]  ' } else { '[FAIL]' }
    $line = "  $icon $($r.Name.PadRight(28)) $($r.Duration.ToString('mm\:ss'))"
    if ($r.Error) { $line += "  — $($r.Error)" }
    Write-Output $line
}

Write-Output "=============================="

#endregion

} finally {
    Stop-Transcript | Out-Null
}
