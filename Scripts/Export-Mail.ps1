#Requires -Version 7.0
<#
.SYNOPSIS
    Exports emails from specific senders to markdown + HTML files organized by ISO week.

.DESCRIPTION
    Fetches emails from Microsoft Graph for specified senders and a time range.
    Creates three files per email: a markdown metadata file (.md), an HTML body file (.html),
    and any attachments. Output is organized into ISO week subfolders under _mail.

.PARAMETER From
    One or more email addresses or display names to search by. When omitted, all messages
    for the date range are fetched and unique senders are presented via fzf for interactive
    selection.

.PARAMETER StartDate
    Start of custom date range (used with -EndDate).

.PARAMETER EndDate
    End of custom date range (used with -StartDate). Defaults to StartDate + 7 days.

.PARAMETER Today
    Fetch emails received today.

.PARAMETER ThisWeek
    Fetch emails received in the current Mon-Sun week. This is the default.

.PARAMETER LastWeek
    Fetch emails received in the previous Mon-Sun week.

.PARAMETER OutputPath
    Output directory. Defaults to $env:NOTES_PATH\_mail.

.PARAMETER Force
    Overwrite existing files.

.PARAMETER Consolidated
    Keep only the latest message per conversation thread. When multiple replies exist
    in the same email thread, only the most recent one is exported.

.PARAMETER SkipAttachments
    Skip downloading attachments.

.PARAMETER MaxAttachmentSizeMB
    Skip attachments larger than this size in MB. Default: 25.

.PARAMETER ConvertAttachments
    Convert downloaded .pdf, .docx, .odt, and .doc attachments to markdown using
    Convert-ToMarkdown.ps1. Requires WSL with pandoc installed. Converted files are
    saved alongside the originals and linked from the metadata .md file.

.EXAMPLE
    .\Export-Mail.ps1 -From "someone@craneww.com" -Today -Verbose

.EXAMPLE
    .\Export-Mail.ps1 -From "john.smith@craneww.com", "jane.doe@craneww.com" -LastWeek

.EXAMPLE
    .\Export-Mail.ps1 -From "someone@craneww.com" -StartDate 2026-03-01 -EndDate 2026-03-31

.EXAMPLE
    .\Export-Mail.ps1 -From "someone@craneww.com" -ThisWeek -SkipAttachments

.EXAMPLE
    .\Export-Mail.ps1 -From "someone@craneww.com" -Today -ConvertAttachments

.EXAMPLE
    .\Export-Mail.ps1 -ThisWeek
    Fetches all mail for this week, then presents unique senders via fzf for selection.

.EXAMPLE
    .\Export-Mail.ps1 -StartDate 2026-03-01 -EndDate 2026-03-31
    Fetches all mail for March 2026 and lets you pick a sender interactively.

.EXAMPLE
    .\Export-Mail.ps1 -From "someone@craneww.com" -ThisWeek -Consolidated
    Export only the latest reply from each email thread.
#>
[CmdletBinding(DefaultParameterSetName = 'ThisWeek')]
param(
    [ValidateNotNullOrEmpty()]
    [string[]]$From,

    [Parameter(ParameterSetName = 'DateRange')]
    [datetime]$StartDate,

    [Parameter(ParameterSetName = 'DateRange')]
    [datetime]$EndDate,

    [Parameter(ParameterSetName = 'Today')]
    [switch]$Today,

    [Parameter(ParameterSetName = 'ThisWeek')]
    [switch]$ThisWeek,

    [Parameter(ParameterSetName = 'LastWeek')]
    [switch]$LastWeek,

    [string]$OutputPath = (Join-Path $env:NOTES_PATH '_mail'),

    [switch]$Force,

    [switch]$Consolidated,

    [switch]$SkipAttachments,

    [ValidateRange(1, 1000)]
    [int]$MaxAttachmentSizeMB = 25,

    [switch]$ConvertAttachments
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module "$PSScriptRoot/MSGraph.psm1" -Force

if ($ConvertAttachments) {
    try {
        . "$PSScriptRoot/ConvertFrom-DocumentAttachments.ps1"
    }
    catch {
        Write-Warning "Could not load ConvertFrom-DocumentAttachments: $_. Attachment conversion will be skipped."
        $ConvertAttachments = $false
    }
}

#region Helpers

function ConvertTo-SafeFilename {
    [CmdletBinding()]
    param([string]$Subject)

    $safe = $Subject
    while ($safe -match '^\s*(RE|FW|FWD)\s*:\s*') {
        $safe = $safe -replace '^\s*(RE|FW|FWD)\s*:\s*', ''
    }
    $safe = $safe.ToLowerInvariant()
    $safe = $safe -replace '[^a-z0-9]+', '-'
    $safe = $safe -replace '-{2,}', '-'
    $safe = $safe.Trim('-')
    if ($safe.Length -gt 80) {
        $safe = $safe.Substring(0, 80).TrimEnd('-')
    }
    if ([string]::IsNullOrWhiteSpace($safe)) { $safe = 'untitled' }
    return $safe
}

function ConvertTo-SenderLocalPart {
    [CmdletBinding()]
    param([string]$Address)

    if ([string]::IsNullOrWhiteSpace($Address)) { return 'unknown' }
    $local = ($Address -split '@')[0].ToLowerInvariant()
    $safe = $local -replace '[^a-z0-9.\-]', '-'
    $safe = $safe -replace '-{2,}', '-'
    $safe = $safe.Trim('-')
    if ([string]::IsNullOrWhiteSpace($safe)) { return 'unknown' }
    return $safe
}

function ConvertTo-SafeAttachmentName {
    [CmdletBinding()]
    param([string]$Name)

    $ext      = [System.IO.Path]::GetExtension($Name)
    $stem     = [System.IO.Path]::GetFileNameWithoutExtension($Name)
    $safeStem = $stem.ToLowerInvariant() -replace '[^a-z0-9.\-_]', '-' -replace '-{2,}', '-'
    $safeStem = $safeStem.Trim('-')
    if ([string]::IsNullOrWhiteSpace($safeStem)) { $safeStem = 'attachment' }
    return $safeStem + $ext.ToLowerInvariant()
}

function Format-FileSize {
    [CmdletBinding()]
    param([long]$Bytes)

    if ($Bytes -ge 1MB) { return "$([Math]::Round($Bytes / 1MB, 1)) MB" }
    if ($Bytes -ge 1KB) { return "$([Math]::Round($Bytes / 1KB, 0)) KB" }
    return "$Bytes B"
}

function Format-Recipient {
    [CmdletBinding()]
    param([object]$Recipient)

    if (-not $Recipient) { return '' }
    $n = if ($Recipient.name)    { $Recipient.name }    else { '' }
    $a = if ($Recipient.address) { $Recipient.address } else { '' }
    if ($n -and $a) { return "$n ($a)" }
    if ($a) { return $a }
    return $n
}

function Get-MailAttachments {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$MessageId,

        [Parameter(Mandatory)]
        [string]$BaseFilename,

        [Parameter(Mandatory)]
        [string]$OutputDir,

        [Parameter(Mandatory)]
        [int]$MaxSizeMB
    )

    $results  = [System.Collections.Generic.List[PSCustomObject]]::new()
    $maxBytes = $MaxSizeMB * 1MB

    $listUri = "https://graph.microsoft.com/v1.0/me/messages/$([Uri]::EscapeDataString($MessageId))/attachments?`$select=id,name,size,contentType,isInline"

    try {
        $listResponse = Invoke-MgGraphRequest -Method GET -Uri $listUri -OutputType PSObject -ErrorAction Stop
    }
    catch {
        $statusCode = $null
        $ex = if ($_ -is [System.Management.Automation.ErrorRecord]) { $_.Exception } else { $_ }
        if ($ex.PSObject.Properties['Response'] -and $ex.Response) {
            $statusCode = [int]$ex.Response.StatusCode
        }
        switch ($statusCode) {
            401     { Write-Warning "Graph API: 401 Unauthorized — run Connect-MgGraphToken -Force." }
            403     { Write-Warning "Graph API: 403 Forbidden — check Mail.Read scope." }
            404     { Write-Warning "Graph API: 404 Not Found — message '$MessageId' does not exist." }
            default { Write-Warning "Could not list attachments for '$MessageId': $ex" }
        }
        return $results
    }

    foreach ($att in $listResponse.value) {
        if ($att.'@odata.type' -ne '#microsoft.graph.fileAttachment') { continue }
        if ($att.isInline) { continue }

        $sizeStr = Format-FileSize -Bytes $att.size

        if ($att.size -gt $maxBytes) {
            Write-Warning "  Skipping '$($att.name)' ($sizeStr) — exceeds $MaxSizeMB MB limit."
            $results.Add([PSCustomObject]@{
                OriginalName  = $att.name
                LocalFilename = $null
                Size          = $att.size
                Skipped       = $true
            })
            continue
        }

        $attUri = "https://graph.microsoft.com/v1.0/me/messages/$([Uri]::EscapeDataString($MessageId))/attachments/$([Uri]::EscapeDataString($att.id))"
        try {
            $fullAtt = Invoke-MgGraphRequest -Method GET -Uri $attUri -OutputType PSObject -ErrorAction Stop
        }
        catch {
            $ex = if ($_ -is [System.Management.Automation.ErrorRecord]) { $_.Exception } else { $_ }
            Write-Warning "  Could not download '$($att.name)': $ex"
            continue
        }

        if (-not $fullAtt.contentBytes) {
            Write-Verbose "  Attachment '$($att.name)' has no contentBytes — skipping."
            continue
        }

        $safeAttName   = ConvertTo-SafeAttachmentName -Name $att.name
        $localFilename = "${BaseFilename}_${safeAttName}"
        $localPath     = Join-Path $OutputDir $localFilename

        try {
            $bytes = [Convert]::FromBase64String($fullAtt.contentBytes)
            [System.IO.File]::WriteAllBytes($localPath, $bytes)
        }
        catch {
            Write-Warning "  Could not write '$localFilename': $($_.Exception.Message)"
            continue
        }

        $results.Add([PSCustomObject]@{
            OriginalName  = $att.name
            LocalFilename = $localFilename
            Size          = $att.size
            Skipped       = $false
        })
        Write-Verbose "  Attachment: $localFilename ($sizeStr)"
    }

    return $results
}

function New-MailMetaContent {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [object]$Message,

        [Parameter(Mandatory)]
        [string]$BodyFilename,

        [PSCustomObject[]]$Attachments = @(),

        [string]$PlainTextBody = '',

        [hashtable]$ConvertedAttachments = @{}
    )

    $subject = if ($Message.subject) { $Message.subject } else { '(No Subject)' }
    $msgId   = if ($Message.id)      { $Message.id }      else { '' }
    $webLink = if ($Message.webLink) { $Message.webLink } else { '' }

    $fromEA  = if ($Message.from -and $Message.from.emailAddress) { $Message.from.emailAddress } else { $null }
    $fromStr = Format-Recipient -Recipient $fromEA

    $toStrings = [System.Collections.Generic.List[string]]::new()
    if ($Message.toRecipients) {
        foreach ($r in $Message.toRecipients) {
            $s = Format-Recipient -Recipient $r.emailAddress
            if ($s) { $toStrings.Add($s) }
        }
    }
    $toStr = $toStrings -join ', '

    $ccStrings = [System.Collections.Generic.List[string]]::new()
    if ($Message.ccRecipients) {
        foreach ($r in $Message.ccRecipients) {
            $s = Format-Recipient -Recipient $r.emailAddress
            if ($s) { $ccStrings.Add($s) }
        }
    }
    $ccStr = $ccStrings -join ', '

    $receivedDt    = [datetime]::Parse($Message.receivedDateTime, $null, [System.Globalization.DateTimeStyles]::RoundtripKind).ToLocalTime()
    $dateStr       = $receivedDt.ToString('dddd, MMMM d, yyyy h:mm tt')
    $importanceStr = if ($Message.importance) { $Message.importance } else { 'normal' }

    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine("# $subject")
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("> id: $msgId")
    [void]$sb.AppendLine("> webLink: $webLink")
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("| Field      | Value |")
    [void]$sb.AppendLine("| ---------- | ----- |")
    [void]$sb.AppendLine("| From       | $fromStr |")
    [void]$sb.AppendLine("| To         | $toStr |")
    if ($ccStr) { [void]$sb.AppendLine("| CC         | $ccStr |") }
    [void]$sb.AppendLine("| Date       | $dateStr |")
    [void]$sb.AppendLine("| Importance | $importanceStr |")
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("## Body")
    [void]$sb.AppendLine("")
    if (-not [string]::IsNullOrWhiteSpace($PlainTextBody)) {
        [void]$sb.AppendLine('```')
        [void]$sb.AppendLine($PlainTextBody.Trim())
        [void]$sb.AppendLine('```')
        [void]$sb.AppendLine("")
        [void]$sb.AppendLine("*Full HTML: [$BodyFilename]($BodyFilename)*")
    }
    else {
        [void]$sb.AppendLine("[$BodyFilename]($BodyFilename)")
    }

    if ($Attachments.Count -gt 0) {
        [void]$sb.AppendLine("")
        [void]$sb.AppendLine("## Attachments")
        [void]$sb.AppendLine("")
        foreach ($att in $Attachments) {
            $sizeStr = Format-FileSize -Bytes $att.Size
            if ($att.Skipped) {
                [void]$sb.AppendLine("- $($att.OriginalName) ($sizeStr) *(skipped — too large)*")
            }
            else {
                if ($ConvertedAttachments.ContainsKey($att.LocalFilename)) {
                    $mdName = $ConvertedAttachments[$att.LocalFilename]
                    [void]$sb.AppendLine("- [$($att.OriginalName)]($($att.LocalFilename)) ($sizeStr) ([markdown]($mdName))")
                }
                else {
                    [void]$sb.AppendLine("- [$($att.OriginalName)]($($att.LocalFilename)) ($sizeStr)")
                }
            }
        }
    }

    return $sb.ToString()
}

#endregion

#region Main

if (-not (Test-Path $OutputPath)) {
    New-Item -ItemType Directory -Path $OutputPath | Out-Null
    Write-Host "Created output directory: $OutputPath" -ForegroundColor Cyan
}

# Resolve date range
$now   = Get-Date
$start = $null
$end   = $null

switch ($PSCmdlet.ParameterSetName) {
    'Today' {
        $start = $now.Date
        $end   = $now.Date.AddDays(1)
    }
    'ThisWeek' {
        $daysToMonday = [int]$now.DayOfWeek - 1
        if ($daysToMonday -lt 0) { $daysToMonday = 6 }
        $start = $now.Date.AddDays(-$daysToMonday)
        $end   = $start.AddDays(7)
    }
    'LastWeek' {
        $daysToMonday = [int]$now.DayOfWeek - 1
        if ($daysToMonday -lt 0) { $daysToMonday = 6 }
        $start = $now.Date.AddDays(-$daysToMonday - 7)
        $end   = $start.AddDays(7)
    }
    'DateRange' {
        $start = if ($PSBoundParameters.ContainsKey('StartDate')) { $StartDate } else { $now.Date }
        $end   = if ($PSBoundParameters.ContainsKey('EndDate'))   { $EndDate }   else { $start.AddDays(7) }
    }
}

if ($start -ge $end) {
    throw "StartDate ($($start.ToString('yyyy-MM-dd'))) must be before EndDate ($($end.ToString('yyyy-MM-dd')))."
}

Write-Host "Fetching mail $($start.ToString('yyyy-MM-dd')) to $($end.AddDays(-1).ToString('yyyy-MM-dd'))..." -ForegroundColor Cyan

if (-not $PSBoundParameters.ContainsKey('From') -and -not (Get-Command fzf -ErrorAction SilentlyContinue)) {
    throw "fzf is required when -From is not specified. Install fzf or pass -From explicitly."
}

Connect-MgGraphToken -Quiet

# Collect messages from all senders, deduplicated by ID
$seenIds     = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
$allMessages = [System.Collections.Generic.List[object]]::new()

$searchSelect = @('id', 'subject', 'from', 'receivedDateTime', 'hasAttachments', 'importance', 'webLink', 'conversationId')

if ($PSBoundParameters.ContainsKey('From')) {
    foreach ($sender in $From) {
        Write-Host "  Searching from '$sender'..." -ForegroundColor Cyan
        $msgs = @(Search-MgMail -From $sender -After $start -Before $end -All -Select $searchSelect)
        Write-Verbose "  Found $($msgs.Count) message(s) from '$sender'."
        foreach ($msg in $msgs) {
            if (-not $msg -or -not $msg.id) { continue }
            if ($seenIds.Add($msg.id)) {
                $allMessages.Add($msg)
            }
        }
    }
}
else {
    Write-Host "  Searching all mail for date range..." -ForegroundColor Cyan
    $allFetched = @(Search-MgMail -After $start -Before $end -All -Select $searchSelect)
    Write-Verbose "  Found $($allFetched.Count) message(s) in date range."

    if ($allFetched.Count -eq 0) {
        Write-Warning "No messages found for the specified date range."
        return
    }

    $senderMap = @{}
    foreach ($msg in $allFetched) {
        $addr = if ($msg.PSObject.Properties['from'] -and $msg.from.emailAddress -and $msg.from.emailAddress.address) {
            $msg.from.emailAddress.address
        } else { '' }
        $name = if ($msg.PSObject.Properties['from'] -and $msg.from.emailAddress -and $msg.from.emailAddress.name) {
            $msg.from.emailAddress.name
        } else { '' }
        if ([string]::IsNullOrWhiteSpace($addr)) { continue }
        $key = $addr.ToLowerInvariant()
        if ($senderMap.ContainsKey($key)) {
            $senderMap[$key].Count++
        }
        else {
            $senderMap[$key] = [PSCustomObject]@{ Address = $addr; Name = $name; Count = 1 }
        }
    }

    $fzfLines = [System.Collections.Generic.List[string]]::new()
    foreach ($entry in $senderMap.Values | Sort-Object Count -Descending) {
        $displayName = if ($entry.Name) { " ($($entry.Name))" } else { '' }
        $plural      = if ($entry.Count -eq 1) { 'message' } else { 'messages' }
        $fzfLines.Add("$($entry.Address)$displayName [$($entry.Count) $plural]")
    }

    $fzfArgs = @('--height=40%', '--border=rounded', '--prompt=Select sender: ')
    $selected = $fzfLines | fzf @fzfArgs

    if ([string]::IsNullOrWhiteSpace($selected)) {
        Write-Host "No sender selected. Exiting." -ForegroundColor Yellow
        return
    }

    $selectedAddr = ($selected -split ' \(| \[')[0].Trim()
    if ([string]::IsNullOrWhiteSpace($selectedAddr)) {
        Write-Warning "Could not parse sender address from selection: '$selected'"
        return
    }

    foreach ($msg in $allFetched) {
        $addr = if ($msg.PSObject.Properties['from'] -and $msg.from.emailAddress -and $msg.from.emailAddress.address) {
            $msg.from.emailAddress.address
        } else { '' }
        if ($addr -and $addr.ToLowerInvariant() -eq $selectedAddr.ToLowerInvariant()) {
            if ($msg.id -and $seenIds.Add($msg.id)) {
                $allMessages.Add($msg)
            }
        }
    }

    Write-Host "  Selected: $selectedAddr ($($allMessages.Count) messages)" -ForegroundColor Cyan
}

$totalFetched = $allMessages.Count
Write-Host "Total unique messages: $totalFetched" -ForegroundColor Cyan

if ($Consolidated) {
    $grouped      = $allMessages | Group-Object -Property conversationId
    $consolidated = [System.Collections.Generic.List[object]]::new()
    foreach ($group in $grouped) {
        $latest = $group.Group | Sort-Object {
            [datetime]::Parse($_.receivedDateTime, $null, [System.Globalization.DateTimeStyles]::RoundtripKind)
        } | Select-Object -Last 1
        $consolidated.Add($latest)
    }
    $dropped = $allMessages.Count - $consolidated.Count
    if ($dropped -gt 0) {
        Write-Host "Consolidated: kept $($consolidated.Count) of $($allMessages.Count) messages ($dropped earlier thread replies removed)" -ForegroundColor Cyan
    }
    $allMessages = $consolidated
}

# Sort ascending by received time
$sortedMessages = @($allMessages | Sort-Object {
    [datetime]::Parse($_.receivedDateTime, $null, [System.Globalization.DateTimeStyles]::RoundtripKind)
})

$utf8NoBom          = [System.Text.UTF8Encoding]::new($false)
$filenamesSeen      = [hashtable]@{}
$countCreated       = 0
$countSkipped       = 0
$countAttachments   = 0
$countConverted     = 0
$createdHtmlPaths   = [System.Collections.Generic.List[string]]::new()

foreach ($msg in $sortedMessages) {
    # Parse received date to local time
    $receivedDt = [datetime]::Parse(
        $msg.receivedDateTime, $null, [System.Globalization.DateTimeStyles]::RoundtripKind
    ).ToLocalTime()

    $datePart = $receivedDt.ToString('yyyy-MM-dd')

    # Sender local part
    $senderAddr      = if ($msg.PSObject.Properties['from'] -and $msg.from.emailAddress -and $msg.from.emailAddress.address) {
        $msg.from.emailAddress.address
    } else { '' }
    $senderLocalPart = ConvertTo-SenderLocalPart -Address $senderAddr

    # Safe subject
    $safeSubject = ConvertTo-SafeFilename -Subject ($msg.subject ?? '')

    # Build unique base filename
    $baseFilename = "$datePart-$senderLocalPart-$safeSubject"
    $candidate    = $baseFilename
    $counter      = 2
    while ($filenamesSeen.ContainsKey($candidate)) {
        $candidate = "$baseFilename-$counter"
        $counter++
    }
    $baseFilename                  = $candidate
    $filenamesSeen[$baseFilename]  = $true

    # ISO week folder
    $isoWeek = [System.Globalization.ISOWeek]::GetWeekOfYear($receivedDt)
    $weekDir = Join-Path $OutputPath "week$isoWeek"
    if (-not (Test-Path $weekDir)) {
        New-Item -ItemType Directory -Path $weekDir | Out-Null
    }

    $metaFilename = "$baseFilename.md"
    $bodyFilename = "$baseFilename.html"
    $metaPath     = Join-Path $weekDir $metaFilename
    $bodyPath     = Join-Path $weekDir $bodyFilename

    if ((Test-Path $metaPath) -and -not $Force) {
        Write-Verbose "Skipping (exists): $metaFilename"
        $countSkipped++
        continue
    }

    # Fetch full message (includes body, toRecipients, ccRecipients)
    $fullMsg = Get-MgMailMessage -Id $msg.id
    if (-not $fullMsg) {
        Write-Warning "Could not fetch message '$($msg.id)' — skipping."
        continue
    }

    # Fetch plain text rendering for markdown embed
    $plainTextBody = ''
    $textMsg = Get-MgMailMessage -Id $msg.id -Select 'body' -BodyType text
    if ($textMsg -and $textMsg.body) {
        $plainTextBody = $textMsg.body.content
    }

    # Write HTML body file
    $bodyContent = if ($fullMsg.body) { $fullMsg.body.content } else { '' }
    if ($fullMsg.body -and $fullMsg.body.contentType -eq 'text') {
        $bodyContent = "<pre>$([System.Net.WebUtility]::HtmlEncode($bodyContent))</pre>"
    }
    [System.IO.File]::WriteAllText($bodyPath, $bodyContent, $utf8NoBom)
    $createdHtmlPaths.Add($bodyPath)

    # Download attachments
    $attachments = [System.Collections.Generic.List[PSCustomObject]]::new()
    if (-not $SkipAttachments -and $fullMsg.hasAttachments) {
        $attResults = Get-MailAttachments -MessageId $msg.id -BaseFilename $baseFilename -OutputDir $weekDir -MaxSizeMB $MaxAttachmentSizeMB
        foreach ($att in $attResults) { $attachments.Add($att) }
        $countAttachments += @($attachments | Where-Object { -not $_.Skipped }).Count
    }

    # Convert document attachments to markdown
    $conversionMap = @{}
    if ($ConvertAttachments -and $attachments.Count -gt 0) {
        $downloadedPaths = @(
            $attachments |
            Where-Object { -not $_.Skipped } |
            ForEach-Object { Join-Path $weekDir $_.LocalFilename }
        )
        if ($downloadedPaths.Count -gt 0) {
            $conversionMap = [hashtable](ConvertFrom-DocumentAttachments -Files $downloadedPaths -Force:$Force)
            $countConverted += $conversionMap.Count
        }
    }

    # Write meta file
    $metaContent = New-MailMetaContent -Message $fullMsg -BodyFilename $bodyFilename -Attachments $attachments.ToArray() -PlainTextBody $plainTextBody -ConvertedAttachments $conversionMap
    [System.IO.File]::WriteAllText($metaPath, $metaContent, $utf8NoBom)
    $null = & "$PSScriptRoot/Format-Markdown.ps1" -Path $metaPath -Fix -InPlace -Quiet

    Write-Host "Created: $metaFilename" -ForegroundColor Green
    $countCreated++
}

# Batch-format all newly created HTML files with Prettier
if ($createdHtmlPaths.Count -gt 0) {
    Write-Host "Formatting $($createdHtmlPaths.Count) HTML file(s)..." -ForegroundColor Cyan
    if (Get-Command npx -ErrorAction SilentlyContinue) {
        $prettierArgs = @('--write', '--parser', 'html') + $createdHtmlPaths
        $prettierOutput = & npx prettier @prettierArgs 2>&1
        if ($LASTEXITCODE -ne 0) {
            Write-Warning "Prettier exited with code ${LASTEXITCODE}: $($prettierOutput -join ' ')"
        }
    }
    else {
        Write-Warning "npx is not available on PATH — skipping HTML formatting."
    }
}

# Summary
Write-Host ""
Write-Host "Summary" -ForegroundColor Cyan
Write-Host "  Created:     $countCreated" -ForegroundColor Green
Write-Host "  Skipped:     $countSkipped (already exist)" -ForegroundColor Yellow
Write-Host "  Total:       $totalFetched fetched" -ForegroundColor Cyan
if (-not $SkipAttachments) {
    Write-Host "  Attachments: $countAttachments downloaded" -ForegroundColor Green
}
if ($ConvertAttachments -and $countConverted -gt 0) {
    Write-Host "  Converted:   $countConverted attachment(s) to markdown" -ForegroundColor Green
}

#endregion
