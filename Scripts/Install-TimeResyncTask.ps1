<#
.SYNOPSIS
    Registers a scheduled task that forces a Windows time resync whenever the
    machine wakes, the session is unlocked, or a user logs on. Intended to stop
    Azure VPN "control packet / Reset sent" failures caused by clock drift in a
    suspended/resumed VM.

.NOTES
    Run from an ELEVATED PowerShell prompt inside the Windows VM:
        powershell -ExecutionPolicy Bypass -File .\Install-TimeResyncTask.ps1

    To remove it later:
        Unregister-ScheduledTask -TaskName 'Resync-Time-On-Resume' -Confirm:$false
#>

#Requires -RunAsAdministrator
$ErrorActionPreference = 'Stop'

$taskName        = 'Resync-Time-On-Resume'
$taskDescription = 'Forces w32tm /resync on wake, session unlock, and logon to ' +
                   'prevent Azure VPN control-packet failures caused by VM clock drift.'

# --- Action -----------------------------------------------------------------
# Ensure the Windows Time service is running, then force a resync. Wrapped in
# PowerShell because w32time is often Manual/Trigger-Start on a non-domain VM
# and may be stopped at the moment of resume. Runs hidden under SYSTEM.
$actionCmd = 'Start-Service w32time -ErrorAction SilentlyContinue; ' +
             'w32tm /resync /force'
$action = New-ScheduledTaskAction -Execute 'powershell.exe' `
    -Argument "-NoProfile -WindowStyle Hidden -Command `"$actionCmd`""

# --- Trigger 1: wake from sleep (real guest S3 wake) ------------------------
# Fires on Power-Troubleshooter Event ID 1. Note: a Parallels *suspend* of the
# whole VM often does NOT generate this event, which is why the unlock trigger
# below is the real safety net.
$wakeSubscription = @'
<QueryList>
  <Query Id="0" Path="System">
    <Select Path="System">*[System[Provider[@Name='Microsoft-Windows-Power-Troubleshooter'] and EventID=1]]</Select>
  </Query>
</QueryList>
'@
$eventTriggerClass = Get-CimClass -Namespace 'ROOT\Microsoft\Windows\TaskScheduler' `
    -ClassName 'MSFT_TaskEventTrigger'
$wakeTrigger = New-CimInstance -CimClass $eventTriggerClass -ClientOnly
$wakeTrigger.Subscription = $wakeSubscription
$wakeTrigger.Enabled = $true

# --- Trigger 2: workstation unlock (the reliable one for VM suspend) --------
$sessionTriggerClass = Get-CimClass -Namespace 'ROOT\Microsoft\Windows\TaskScheduler' `
    -ClassName 'MSFT_TaskSessionStateChangeTrigger'
$unlockTrigger = New-CimInstance -CimClass $sessionTriggerClass -ClientOnly
$unlockTrigger.StateChange = 8   # 8 = TASK_SESSION_UNLOCK
$unlockTrigger.Enabled = $true

# --- Trigger 3: at logon (covers fresh boot / new session) ------------------
$logonTrigger = New-ScheduledTaskTrigger -AtLogOn

# --- Principal: run as SYSTEM with highest privileges -----------------------
$principal = New-ScheduledTaskPrincipal -UserId 'SYSTEM' `
    -LogonType ServiceAccount -RunLevel Highest

# --- Settings: allow on battery (host MacBook is often unplugged) -----------
$settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 5)

# --- Register (replace any existing copy) -----------------------------------
if (Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue) {
    Write-Host "Existing task found - replacing it." -ForegroundColor Yellow
    Unregister-ScheduledTask -TaskName $taskName -Confirm:$false
}

Register-ScheduledTask `
    -TaskName    $taskName `
    -Description $taskDescription `
    -Action      $action `
    -Trigger     $wakeTrigger, $unlockTrigger, $logonTrigger `
    -Principal   $principal `
    -Settings    $settings | Out-Null

Write-Host ""
Write-Host "Scheduled task '$taskName' installed." -ForegroundColor Green
Write-Host "Triggers: wake-from-sleep, session unlock, and logon." -ForegroundColor Green
Write-Host ""
Write-Host "Test it now with:" -ForegroundColor Cyan
Write-Host "    Start-ScheduledTask -TaskName '$taskName'" -ForegroundColor Cyan
Write-Host "    w32tm /query /status      # confirm 'Last Successful Sync Time' just updated" -ForegroundColor Cyan
