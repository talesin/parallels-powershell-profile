#Requires -Version 7.0
<#
.SYNOPSIS
    Harvests email addresses from already-exported notes and updates mail.from in the
    export config.

.DESCRIPTION
    Scans local exported notes — previously downloaded mail and 1:1 Teams chat files —
    to find unique sender/partner email addresses. No Graph API calls are made; only
    files already on disk are read.

    Sources:
      - $MailPath\**\*.md          — reads the "From" field from each exported mail file
      - $PeoplePath\**\_messages.md — reads the "email" metadata line from each 1:1 chat

    Filters out automated senders (noreply, notifications, etc.) by default. Displays the
    discovered addresses, then merges them into the mail.from array in
    scheduled-export.config.json.

    Run this on demand to keep mail.from up to date after new mail or chats have been exported.

.PARAMETER MailPath
    Root directory of exported mail files. Defaults to $env:NOTES_PATH\_mail.

.PARAMETER PeoplePath
    Root directory of exported 1:1 chat files. Defaults to $env:NOTES_PATH\_people.

.PARAMETER ConfigPath
    Path to the JSON configuration file. Defaults to scheduled-export.config.json in
    the same directory as this script.

.PARAMETER IncludeAll
    Disable the automated-sender filter. By default, addresses matching patterns like
    noreply@, notifications@, mailer-daemon@, and bounce addresses (containing '=')
    are excluded.

.PARAMETER Replace
    Replace the current mail.from list entirely instead of merging with existing entries.

.PARAMETER Force
    Skip the confirmation prompt before writing to the config file.

.EXAMPLE
    # Preview discovered addresses without writing
    .\Update-ExportSenders.ps1 -WhatIf

.EXAMPLE
    # Overwrite the list from scratch
    .\Update-ExportSenders.ps1 -Replace -Force
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [ValidateNotNullOrEmpty()]
    [string]$MailPath = (Join-Path $env:NOTES_PATH '_mail'),

    [ValidateNotNullOrEmpty()]
    [string]$PeoplePath = (Join-Path $env:NOTES_PATH '_people'),

    [ValidateNotNullOrEmpty()]
    [string]$ConfigPath = (Join-Path $PSScriptRoot 'scheduled-export.config.json'),

    [switch]$IncludeAll,
    [switch]$Replace,
    [switch]$Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

#region Exclusion filter

$script:ExcludedPatterns = @(
    'noreply@*',
    'no-reply@*',
    'donotreply@*',
    'do-not-reply@*',
    'notifications@*',
    'notification@*',
    'mailer-daemon@*',
    'postmaster@*',
    'bounce@*',
    '*=*@*'   # bounce/encoded addresses contain '='
)

function Test-IsAutomatedSender {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory)]
        [string]$Address   # expects a lowercased key from $senderMap
    )
    foreach ($pattern in $script:ExcludedPatterns) {
        if ($Address -like $pattern) { return $true }
    }
    return $false
}

#endregion

# Map of lowercased email address -> PSCustomObject with Address, Name, MailCount, ChatPartner
$senderMap = @{}

#region Harvest mail senders from exported files

# Exported mail files contain a metadata table with a row like:
#   | From       | Jane Citizen (jane.citizen@example.com)     |
$fromPattern = '\|\s*From\s*\|\s*(.*?)\s*\(([^)@\s]+@[^)\s]+)\)\s*\|'

if (Test-Path $MailPath) {
    $mailFiles = @(Get-ChildItem -Path $MailPath -Filter '*.md' -Recurse -ErrorAction SilentlyContinue)
    Write-Host "Scanning $($mailFiles.Count) exported mail file(s) in $MailPath..." -ForegroundColor Cyan

    $matches_ = @($mailFiles | Select-String -Pattern $fromPattern -ErrorAction SilentlyContinue)
    foreach ($hit in $matches_) {
        $name = $hit.Matches[0].Groups[1].Value.Trim()
        $addr = $hit.Matches[0].Groups[2].Value.Trim()
        if ([string]::IsNullOrWhiteSpace($addr)) { continue }
        $key = $addr.ToLowerInvariant()

        if ($senderMap.ContainsKey($key)) {
            $senderMap[$key].MailCount++
        } else {
            $senderMap[$key] = [PSCustomObject]@{
                Address     = $addr
                Name        = $name
                MailCount   = 1
                ChatPartner = $false
            }
        }
    }
    Write-Host "  Found $($senderMap.Count) unique sender(s)." -ForegroundColor Cyan
} else {
    Write-Warning "Mail path not found: $MailPath"
}

#endregion

#region Harvest 1:1 chat partners from exported files

# Exported 1:1 chat files (_messages.md) contain a metadata line like:
#   > email: <Carlos.Cortez@example.com>
$emailPattern = '^>\s*email:\s*<([^>]+)>'

if (Test-Path $PeoplePath) {
    $messageFiles = @(Get-ChildItem -Path $PeoplePath -Filter '_messages.md' -Recurse -ErrorAction SilentlyContinue)
    Write-Host "Scanning $($messageFiles.Count) exported chat file(s) in $PeoplePath..." -ForegroundColor Cyan

    $chatMatches = @($messageFiles | Select-String -Pattern $emailPattern -ErrorAction SilentlyContinue)
    $chatAddedCount = 0
    foreach ($hit in $chatMatches) {
        $addr = $hit.Matches[0].Groups[1].Value.Trim()
        if ([string]::IsNullOrWhiteSpace($addr)) { continue }
        $key = $addr.ToLowerInvariant()

        if ($senderMap.ContainsKey($key)) {
            $senderMap[$key].ChatPartner = $true
        } else {
            $senderMap[$key] = [PSCustomObject]@{
                Address     = $addr
                Name        = ''
                MailCount   = 0
                ChatPartner = $true
            }
            $chatAddedCount++
        }
    }
    Write-Host "  Found $($messageFiles.Count) chat partner(s), $chatAddedCount new (not already in mail)." -ForegroundColor Cyan
} else {
    Write-Warning "People path not found: $PeoplePath"
}

#endregion

#region Apply exclusion filter

if (-not $IncludeAll) {
    $keysToRemove = @($senderMap.Keys | Where-Object { Test-IsAutomatedSender -Address $_ })
    foreach ($key in $keysToRemove) { $senderMap.Remove($key) }
    if ($keysToRemove.Count -gt 0) {
        Write-Host "  Excluded $($keysToRemove.Count) automated sender(s). Use -IncludeAll to keep them." -ForegroundColor DarkYellow
    }
}

#endregion

#region Display results

if ($senderMap.Count -eq 0) {
    Write-Host "`nNo senders found in exported files." -ForegroundColor Yellow
    return
}

Write-Host "`nDiscovered $($senderMap.Count) sender(s):" -ForegroundColor Green

$senderMap.Values |
    Sort-Object -Property MailCount -Descending |
    ForEach-Object {
        $source = if ($_.MailCount -gt 0 -and $_.ChatPartner) { 'Mail+Chat' }
                  elseif ($_.MailCount -gt 0)                  { 'Mail'      }
                  else                                          { 'Chat'      }
        [PSCustomObject]@{
            Address     = $_.Address
            Name        = $_.Name
            MailCount   = $_.MailCount
            ChatPartner = $_.ChatPartner
            Source      = $source
        }
    } |
    Format-Table -AutoSize

#endregion

#region Update config

$discoveredKeys = @($senderMap.Keys | Sort-Object)

$config = Get-Content $ConfigPath -Raw -ErrorAction Stop | ConvertFrom-Json

# Normalise to lowercase — email addresses are case-insensitive (RFC 5321) and the
# senderMap keys are already lowercased, so this ensures consistent deduplication.
$existing = @($config.mail.from |
    Where-Object { -not [string]::IsNullOrWhiteSpace($_) } |
    ForEach-Object { $_.ToLowerInvariant() })

$existingSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
foreach ($addr in $existing)      { [void]$existingSet.Add($addr) }
$addedCount = 0
foreach ($key in $discoveredKeys) { if ($existingSet.Add($key)) { $addedCount++ } }

if ($Replace) {
    $newFrom           = $discoveredKeys
    $changeDescription = "Replace mail.from with $($newFrom.Count) address(es)"
} else {
    $newFrom           = @($existingSet | Sort-Object)
    $changeDescription = "Add $addedCount new address(es) to mail.from ($($newFrom.Count) total)"
}

if ($PSCmdlet.ShouldProcess($ConfigPath, $changeDescription)) {
    if ($Force -or $PSCmdlet.ShouldContinue($changeDescription, 'Confirm config write')) {
        $config.mail.from = $newFrom
        $json = $config | ConvertTo-Json -Depth 10
        [System.IO.File]::WriteAllText(
            $ConfigPath,
            $json,
            [System.Text.UTF8Encoding]::new($false)
        )

        if ($Replace) {
            Write-Host "Wrote $($newFrom.Count) address(es) to mail.from in $(Split-Path $ConfigPath -Leaf)." -ForegroundColor Green
        } else {
            Write-Host "Added $addedCount new address(es) to mail.from ($($newFrom.Count) total) in $(Split-Path $ConfigPath -Leaf)." -ForegroundColor Green
        }
    }
}

#endregion
