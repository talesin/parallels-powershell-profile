#Requires -Version 7.0
<#
.SYNOPSIS
    Exports calendar events to individual markdown meeting note files.

.DESCRIPTION
    Pulls calendar events from Microsoft Graph and generates one markdown file per meeting
    in the _meetings directory. Skips cancelled, declined, all-day, and free/busy events.
    Also exports Teams meeting chat messages to a parallel _messages directory.

.PARAMETER StartDate
    Start of date range (used with -EndDate).

.PARAMETER EndDate
    End of date range (used with -StartDate).

.PARAMETER Today
    Export events for today only.

.PARAMETER ThisWeek
    Export events for the current week (Mon-Sun). This is the default.

.PARAMETER NextWeek
    Export events for next week (Mon-Sun).

.PARAMETER OutputPath
    Output directory for markdown files. Defaults to $env:NOTES_PATH\_meetings.

.PARAMETER NoLookup
    Skip attendee Graph lookups (faster, but no job title or department).

.PARAMETER Commit
    Git add and commit all changes in the notes repo before exporting.

.PARAMETER MessagesOutputPath
    Output directory for chat message files. Defaults to $env:NOTES_PATH\_messages.

.PARAMETER Force
    Regenerate the auto-generated header of existing files, preserving any hand-written content
    below the ## Notes section.

.PARAMETER IncludeAttachments
    Download file attachments from calendar invites to an attachments subdirectory beside the
    meeting note. Inline attachments (embedded images, signatures) are skipped. Reference
    attachments (OneDrive/SharePoint links) are listed but not downloaded.

.PARAMETER ConvertAttachments
    Convert downloaded .pdf, .docx, .odt, and .doc meeting chat attachments to markdown using
    Convert-ToMarkdown.ps1. Requires WSL with pandoc installed. Converted .md files are saved
    alongside the originals and linked from the message file. Also applies to calendar invite
    attachments when -IncludeAttachments is set.

.EXAMPLE
    .\Export-MeetingNotes.ps1

.EXAMPLE
    .\Export-MeetingNotes.ps1 -Today

.EXAMPLE
    .\Export-MeetingNotes.ps1 -StartDate 2026-03-01 -EndDate 2026-03-31

.EXAMPLE
    .\Export-MeetingNotes.ps1 -ThisWeek

.EXAMPLE
    .\Export-MeetingNotes.ps1 -NextWeek
#>
[CmdletBinding(DefaultParameterSetName = 'ThisWeek')]
param(
    [Parameter(ParameterSetName = 'DateRange')]
    [datetime]$StartDate,

    [Parameter(ParameterSetName = 'DateRange')]
    [datetime]$EndDate,

    [Parameter(ParameterSetName = 'Today')]
    [switch]$Today,

    [Parameter(ParameterSetName = 'ThisWeek')]
    [switch]$ThisWeek,

    [Parameter(ParameterSetName = 'NextWeek')]
    [switch]$NextWeek,

    [string]$OutputPath = (Join-Path $env:NOTES_PATH '_meetings'),

    [switch]$NoLookup,

    [switch]$Commit,

    [string]$MessagesOutputPath = (Join-Path $env:NOTES_PATH '_messages'),

    [switch]$Force,

    [switch]$IncludeAttachments,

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
    # Strip RE:/FW:/FWD: prefixes (handle multiples, e.g. "RE: FW: subject")
    while ($safe -match '^\s*(RE|FW|FWD)\s*:\s*') {
        $safe = $safe -replace '^\s*(RE|FW|FWD)\s*:\s*', ''
    }
    # Lowercase
    $safe = $safe.ToLowerInvariant()
    # Replace non-alphanumeric chars with hyphens
    $safe = $safe -replace '[^a-z0-9]+', '-'
    # Collapse multiple hyphens
    $safe = $safe -replace '-{2,}', '-'
    # Trim leading/trailing hyphens
    $safe = $safe.Trim('-')
    # Truncate to 80 chars, then trim any trailing hyphen from the cut
    if ($safe.Length -gt 80) {
        $safe = $safe.Substring(0, 80).TrimEnd('-')
    }
    # Fallback
    if ([string]::IsNullOrWhiteSpace($safe)) { $safe = 'untitled' }

    return $safe
}

function Format-FileSize {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [long]$Bytes
    )

    if ($Bytes -ge 1MB) { return '{0:N1} MB' -f ($Bytes / 1MB) }
    if ($Bytes -ge 1KB) { return '{0:N1} KB' -f ($Bytes / 1KB) }
    return "$Bytes B"
}

function Save-MgEventAttachment {
    [CmdletBinding()]
    [OutputType([System.Collections.Generic.List[hashtable]])]
    param(
        [Parameter(Mandatory)]
        [string]$EventId,

        [Parameter(Mandatory)]
        [string]$DestDir
    )

    $results = [System.Collections.Generic.List[hashtable]]::new()

    $listUri = "https://graph.microsoft.com/v1.0/me/events/$EventId/attachments" +
               '?$select=id,name,contentType,size,isInline'
    try {
        $response = Invoke-MgGraphRequest -Method GET -Uri $listUri -OutputType PSObject
    }
    catch {
        Write-Warning "Could not list attachments for event: $_"
        return $results
    }

    $attachments = @($response.value)
    if ($attachments.Count -eq 0) { return $results }

    foreach ($att in $attachments) {
        if ($att.isInline -eq $true) {
            Write-Verbose "Skipping inline attachment: $($att.name)"
            continue
        }

        $odataType = $att.'@odata.type'

        if ($odataType -eq '#microsoft.graph.referenceAttachment') {
            $results.Add(@{ Name = $att.name; SafeName = ''; Size = [long]$att.size; LocalPath = $null; IsReference = $true })
            Write-Verbose "Reference attachment (not downloaded): $($att.name)"
            continue
        }

        if ($odataType -ne '#microsoft.graph.fileAttachment') {
            Write-Verbose "Skipping unsupported attachment type '$odataType': $($att.name)"
            continue
        }

        $origExt  = [System.IO.Path]::GetExtension($att.name)
        $basePart = [System.IO.Path]::GetFileNameWithoutExtension($att.name)
        $safeName = (ConvertTo-SafeFilename -Subject $basePart) + $origExt.ToLower()
        $destPath = Join-Path $DestDir $safeName

        if (Test-Path $destPath) {
            Write-Verbose "Attachment already exists: $safeName"
            $results.Add(@{ Name = $att.name; SafeName = $safeName; Size = [long]$att.size; LocalPath = $destPath; IsReference = $false })
            continue
        }

        try {
            $fullUri = "https://graph.microsoft.com/v1.0/me/events/$EventId/attachments/$($att.id)"
            $full    = Invoke-MgGraphRequest -Method GET -Uri $fullUri -OutputType PSObject
            $bytes   = [Convert]::FromBase64String($full.contentBytes)
            if (-not (Test-Path $DestDir)) {
                New-Item -ItemType Directory -Path $DestDir | Out-Null
            }
            [System.IO.File]::WriteAllBytes($destPath, $bytes)
            $results.Add(@{ Name = $att.name; SafeName = $safeName; Size = [long]$att.size; LocalPath = $destPath; IsReference = $false })
            $script:countAttachmentsDownloaded++
            Write-Verbose "Downloaded attachment: $safeName"
        }
        catch {
            Write-Warning "Failed to download attachment '$($att.name)': $_"
        }
    }

    return $results
}

function Get-UserInfo {
    [CmdletBinding()]
    param(
        [string]$Email,
        [string]$FallbackName,
        [hashtable]$Cache
    )

    if ([string]::IsNullOrWhiteSpace($Email)) {
        return [PSCustomObject]@{ DisplayName = $FallbackName; JobTitle = ''; Department = '' }
    }

    if ($Cache.ContainsKey($Email)) {
        return $Cache[$Email]
    }

    try {
        $encoded = [Uri]::EscapeDataString($Email)
        $uri = "https://graph.microsoft.com/v1.0/users/$encoded`?`$select=displayName,jobTitle,department"
        $user = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject
        $info = [PSCustomObject]@{
            DisplayName = if ($user.displayName) { $user.displayName } else { $FallbackName }
            JobTitle    = if ($user.jobTitle) { $user.jobTitle } else { '' }
            Department  = if ($user.department) { $user.department } else { '' }
        }
    }
    catch {
        # External user, guest, or not found — use event display name
        $info = [PSCustomObject]@{ DisplayName = $FallbackName; JobTitle = ''; Department = '' }
    }

    $Cache[$Email] = $info
    return $info
}

function Format-TimeZoneName {
    [CmdletBinding()]
    param([string]$TimeZoneId)
    try {
        $tzInfo = [System.TimeZoneInfo]::FindSystemTimeZoneById($TimeZoneId)
        # Strip the "(UTC+XX:XX) " prefix to get just the display name
        $name = $tzInfo.DisplayName -replace '^\(UTC[^)]*\)\s*', ''
        if (-not [string]::IsNullOrWhiteSpace($name)) { return $name }
    }
    catch { Write-Verbose "Could not resolve timezone '$TimeZoneId': $_" }
    return $TimeZoneId
}

function Format-AttendeeResponse {
    [CmdletBinding()]
    param([string]$Response)
    switch ($Response) {
        'tentativelyAccepted' { return 'tentative' }
        'notResponded' { return 'none' }
        default { return $Response }
    }
}

function New-MeetingNoteContent {
    [CmdletBinding()]
    param(
        [object]$CalEvent,
        [PSCustomObject]$OrganizerInfo,
        [string]$OrganizerEmail,
        [object[]]$AttendeeRows,
        [string]$Body = '',
        [object[]]$Links = @(),
        [object[]]$Attachments = @(),
        [hashtable]$ConvertedAttachments = @{},
        [string]$AttachmentRelPrefix = ''
    )

    $subject = if ($CalEvent.subject) { $CalEvent.subject } else { '(No Subject)' }

    # Date
    $startDt = [datetime]::SpecifyKind(
        [datetime]::Parse($CalEvent.start.dateTime, [System.Globalization.CultureInfo]::InvariantCulture),
        [System.DateTimeKind]::Utc
    ).ToLocalTime()
    $dateStr = $startDt.ToString('dddd, MMMM d, yyyy')

    # Time
    if ($CalEvent.isAllDay) {
        $timeStr = 'All Day'
    }
    else {
        $endDt = [datetime]::SpecifyKind(
            [datetime]::Parse($CalEvent.end.dateTime, [System.Globalization.CultureInfo]::InvariantCulture),
            [System.DateTimeKind]::Utc
        ).ToLocalTime()
        $tzName = Format-TimeZoneName -TimeZoneId ([TimeZoneInfo]::Local.Id)
        $timeStr = "$($startDt.ToString('h:mm tt')) - $($endDt.ToString('h:mm tt')) ($tzName)"
    }

    # Location
    $location = ''
    if ($CalEvent.location -and $CalEvent.location.displayName) {
        $location = $CalEvent.location.displayName
    }
    elseif ($CalEvent.isOnlineMeeting) {
        $location = 'Online Meeting'
    }

    # Organizer
    $orgDisplay = if ($OrganizerInfo.DisplayName) { $OrganizerInfo.DisplayName } else { $OrganizerEmail }
    $organizerStr = if ($OrganizerEmail) { "$orgDisplay <$OrganizerEmail>" } else { $orgDisplay }

    # Attendees table
    $attLines = [System.Collections.Generic.List[string]]::new()
    $attLines.Add('| Name | Email | Title | Department | Response |')
    $attLines.Add('| ---- | ----- | ----- | ---------- | -------- |')
    foreach ($att in $AttendeeRows) {
        $emailCell = if ($att.Email) { "<$($att.Email)>" } else { '' }
        $attLines.Add("| $($att.DisplayName) | $emailCell | $($att.JobTitle) | $($att.Department) | $($att.Response) |")
    }
    $attendeeTable = $attLines -join "`n"

    $linksSection = ''
    if ($Links -and $Links.Count -gt 0) {
        $linkLines = [System.Collections.Generic.List[string]]::new()
        foreach ($link in $Links) {
            $linkLines.Add("- [$($link.Text)]($($link.Url))")
        }
        $linksSection = "`n## Links`n`n$($linkLines -join "`n")`n"
    }

    $attachmentsSection = ''
    if ($Attachments -and $Attachments.Count -gt 0) {
        $attEntryLines = [System.Collections.Generic.List[string]]::new()
        foreach ($att in $Attachments) {
            if ($att.IsReference) {
                $attEntryLines.Add("- $($att.Name) *(OneDrive/SharePoint reference — not downloaded)*")
            }
            else {
                $size     = Format-FileSize -Bytes $att.Size
                $safeName = $att.SafeName
                if ($ConvertedAttachments.ContainsKey($safeName)) {
                    $entry     = $ConvertedAttachments[$safeName]
                    $convLinks = [System.Collections.Generic.List[string]]::new()
                    foreach ($convertedFile in $entry.Files) {
                        if ($entry.Type -eq 'csv') {
                            if ($entry.Files.Count -gt 1) {
                                $sheet = [IO.Path]::GetFileNameWithoutExtension($convertedFile) -replace ('^' + [regex]::Escape([IO.Path]::GetFileNameWithoutExtension($safeName)) + '-'), ''
                                $convLinks.Add("[csv: $sheet]($AttachmentRelPrefix$convertedFile)")
                            }
                            else {
                                $convLinks.Add("[csv]($AttachmentRelPrefix$convertedFile)")
                            }
                        }
                        else {
                            $convLinks.Add("[markdown]($AttachmentRelPrefix$convertedFile)")
                        }
                    }
                    $attEntryLines.Add("- [$($att.Name)]($AttachmentRelPrefix$safeName) ($size) ($($convLinks -join ', '))")
                }
                else {
                    $attEntryLines.Add("- [$($att.Name)]($AttachmentRelPrefix$safeName) ($size)")
                }
            }
        }
        if ($attEntryLines.Count -gt 0) {
            $attachmentsSection = "`n## Attachments`n`n$($attEntryLines -join "`n")`n"
        }
    }

    return @"
# $subject

> id: $($CalEvent.id)
> webLink: <$($CalEvent.webLink)>

| Field     | Value                         |
| --------- | ----------------------------- |
| Date      | $dateStr |
| Time      | $timeStr |
| Location  | $location |
| Organizer | $organizerStr |

## Attendees

$attendeeTable
$(if (-not [string]::IsNullOrWhiteSpace($Body)) {
"`n## Description`n`n$Body`n"
})$linksSection$attachmentsSection
## Notes

-
"@
}

function ConvertFrom-HtmlToPlainText {
    [CmdletBinding()]
    param([string]$Html)

    $text = $Html
    # Strip cite tags and their content (Teams Facilitator footnote references like [1][2])
    $text = $text -replace '(?is)<cite[^>]*>.*?</cite>', ''
    # Replace block-level closing tags with newlines
    $text = $text -replace '(?i)<br\s*/?>', "`n"
    $text = $text -replace '(?i)</p>', "`n`n"
    $text = $text -replace '(?i)</div>', "`n`n"
    # Handle list items
    $text = $text -replace '(?i)<li>', '- '
    $text = $text -replace '(?i)</li>', "`n"
    # Convert empty-text anchor tags to [Link](url) — these are body-only embeds (e.g. Loop components) with no attachment object
    $text = $text -replace '(?is)<a\s[^>]*href="([^"]*)"[^>]*>\s*</a>', '[Link]($1)'
    # Convert anchor tags to markdown links (s flag: anchor inner text may span lines)
    $text = [regex]::Replace($text, '(?is)<a\s[^>]*href="([^"]*)"[^>]*>(.*?)</a>', {
        param($m)
        $url      = $m.Groups[1].Value
        $linkText = ($m.Groups[2].Value -replace '<[^>]+>', '' -replace '\s+', ' ').Trim()
        if ([string]::IsNullOrWhiteSpace($linkText)) { $linkText = 'Link' }
        "[$linkText]($url)"
    })
    # Convert bold/strong
    $text = $text -replace '(?is)<strong>(.*?)</strong>', '**$1**'
    $text = $text -replace '(?is)<b>(.*?)</b>', '**$1**'
    # Convert italic/em
    $text = $text -replace '(?is)<em>(.*?)</em>', '*$1*'
    $text = $text -replace '(?is)<i>(.*?)</i>', '*$1*'
    # Strip remaining HTML tags
    $text = $text -replace '<[^>]+>', ''
    # Decode HTML entities
    $text = [System.Net.WebUtility]::HtmlDecode($text)
    # Collapse excessive blank lines
    $text = $text -replace '(\r?\n){3,}', "`n`n"
    return $text.Trim()
}

function Resolve-SafelinksUrl {
    [CmdletBinding()]
    param([string]$Url)
    if ($Url -notmatch 'safelinks\.protection\.outlook\.com') { return $Url }
    try {
        $uri  = [Uri]$Url
        $qs   = $uri.Query.TrimStart('?') -split '&'
        $item = $qs | Where-Object { $_ -match '^url=' } | Select-Object -First 1
        if ($item) {
            $encoded = ($item -split '=', 2)[1]
            $real    = [Uri]::UnescapeDataString([Uri]::UnescapeDataString($encoded))
            if (-not [string]::IsNullOrWhiteSpace($real)) { return $real }
        }
    }
    catch { Write-Verbose "Resolve-SafelinksUrl: failed to parse '$Url': $_" }
    return $Url
}

$script:BoilerplateUrlPatterns = @(
    'aka\.ms/JoinTeamsMeeting'
    'teams\.microsoft\.com/l/meetup-join/'
    'teams\.microsoft\.com/meet/'
    'teams\.microsoft\.com/meetingOptions/'
    'dialin\.teams\.microsoft\.com/'
    'webex\.com/msteams'
)

function Test-IsBoilerplateLink {
    [CmdletBinding()]
    param([string]$Url)

    if ([string]::IsNullOrWhiteSpace($Url)) { return $true }

    if ($Url -match '^tel:') { return $true }

    foreach ($p in $script:BoilerplateUrlPatterns) {
        if ($Url -match $p) { return $true }
    }

    if ($Url -match '[?&]utm_source=signature') { return $true }

    return $false
}

function ConvertFrom-HtmlExtractLinks {
    # Returns @{ Html = <html with <a> replaced by inner text only>; Links = ordered unique list }
    [CmdletBinding()]
    param([string]$Html)

    $links   = [System.Collections.Generic.List[PSCustomObject]]::new()
    $seenUrl = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

    $result = [regex]::Replace($Html, '(?is)<a\s[^>]*href="([^"]*)"[^>]*>(.*?)</a>', {
        param($m)
        $rawUrl  = $m.Groups[1].Value
        $url     = Resolve-SafelinksUrl -Url $rawUrl
        $text    = ($m.Groups[2].Value -replace '<[^>]+>', '' -replace '\s+', ' ').Trim()
        if ([string]::IsNullOrWhiteSpace($text)) {
            try { $text = ([Uri]$url).Host } catch { $text = $url }
        }
        if (-not (Test-IsBoilerplateLink -Url $url) -and
            -not [string]::IsNullOrWhiteSpace($url) -and
            $seenUrl.Add($url)) {
            $links.Add([PSCustomObject]@{ Text = $text; Url = $url })
        }
        # Replace with inner text only (no URL) in the body
        $text
    })

    return @{ Html = $result; Links = $links.ToArray() }
}

function Remove-TeamsMeetingBoilerplate {
    [CmdletBinding()]
    param([string]$Text)
    # Strip from the Teams meeting join block onward (various separator and heading formats)
    $patterns = @(
        '(?s)_{10,}.*$'                                       # long underscore separator line
        '(?sm)^-{10,}.*$'                                     # long dash separator line
        '(?sm)^Microsoft Teams\s.*$[\s\S]*$'                  # "Microsoft Teams meeting" heading
        '(?sm)^Join Microsoft Teams Meeting.*$[\s\S]*$'
        '(?sm)^Join on your computer.*$[\s\S]*$'
    )
    foreach ($pattern in $patterns) {
        $Text = $Text -replace $pattern, ''
    }
    return $Text.TrimEnd()
}

function Get-ExistingMessageIds {
    [CmdletBinding()]
    param([string]$FilePath)

    $ids = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
    $latestDt = $null

    if (-not (Test-Path $FilePath)) {
        return @{ Ids = $ids; LatestDateTime = $null }
    }

    $content = Get-Content -Path $FilePath -Raw
    foreach ($m in [regex]::Matches($content, '<!-- msg:(.+?) -->')) {
        [void]$ids.Add($m.Groups[1].Value)
    }
    foreach ($m in [regex]::Matches($content, '<!-- ts:(\S+) -->')) {
        try {
            $dt = [datetime]::Parse($m.Groups[1].Value, $null, [System.Globalization.DateTimeStyles]::RoundtripKind)
            if ($null -eq $latestDt -or $dt -gt $latestDt) { $latestDt = $dt }
        }
        catch { }
    }

    return @{ Ids = $ids; LatestDateTime = $latestDt }
}

function ConvertTo-GraphSharingToken {
    [CmdletBinding()]
    param([string]$Url)
    $base64 = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($Url))
    $encoded = $base64.TrimEnd('=') -replace '/', '_' -replace '\+', '-'
    return "u!$encoded"
}

function Save-SharePointFile {
    [CmdletBinding()]
    param(
        [string]$Url,
        [string]$DestDir,
        [string]$Filename
    )

    if ($Url -notmatch 'sharepoint\.com') { return $null }

    $hasFilename = -not [string]::IsNullOrWhiteSpace($Filename)

    # Early existence check when filename is already known (avoids API call on re-runs)
    if ($hasFilename) {
        $destPath = Join-Path $DestDir $Filename
        if (Test-Path $destPath) {
            Write-Verbose "Attachment already exists: $Filename"
            return $destPath
        }
    }

    try {
        $token = ConvertTo-GraphSharingToken -Url $Url
        $driveItemParams = @{
            Method     = 'GET'
            Uri        = "https://graph.microsoft.com/v1.0/shares/$token/driveItem"
            OutputType = 'PSObject'
        }
        $driveItem = Invoke-MgGraphRequest @driveItemParams

        # Derive filename from driveItem when not provided
        if (-not $hasFilename) {
            $Filename = $driveItem.name
            if ([string]::IsNullOrWhiteSpace($Filename)) {
                Write-Warning "Could not determine filename for SharePoint URL: $Url"
                return $null
            }
            $destPath = Join-Path $DestDir $Filename
            if (Test-Path $destPath) {
                Write-Verbose "Attachment already exists: $Filename"
                return $destPath
            }
        }
        else {
            $destPath = Join-Path $DestDir $Filename
        }

        $downloadUrl = $driveItem.'@microsoft.graph.downloadUrl'
        if ([string]::IsNullOrWhiteSpace($downloadUrl)) {
            Write-Warning "No download URL for attachment: $Filename"
            return $null
        }

        if (-not (Test-Path $DestDir)) {
            New-Item -ItemType Directory -Path $DestDir | Out-Null
        }

        Write-Verbose "Downloading attachment: $Filename"
        $webParams = @{
            Uri             = $downloadUrl
            OutFile         = $destPath
            UseBasicParsing = $true
            ErrorAction     = 'Stop'
        }
        Invoke-WebRequest @webParams
        $script:countAttachmentsDownloaded++
        return $destPath
    }
    catch {
        Write-Warning "Failed to download attachment '$Filename': $_"
        return $null
    }
}

function Format-Attachments {
    [CmdletBinding()]
    param(
        [object[]]$Attachments,
        [string]$AttachmentDir = '',
        [string]$AttachmentRelPrefix = ''
    )

    if (-not $Attachments -or $Attachments.Count -eq 0) { return $null }

    $lines = [System.Collections.Generic.List[string]]::new()
    foreach ($att in $Attachments) {
        $attType = if ($att.contentType) { $att.contentType } else { '' }

        # Skip message references — body already has visual representation
        if ($attType -eq 'messageReference') { continue }

        # Loop components — URL is inside content JSON, not contentUrl
        if ($attType -eq 'application/vnd.microsoft.card.fluidEmbedCard') {
            try { $componentUrl = ($att.content | ConvertFrom-Json).componentUrl }
            catch { $componentUrl = $null }
            if (-not [string]::IsNullOrWhiteSpace($componentUrl)) {
                $displayName = if ($att.name) { $att.name } else { 'Loop component' }
                $line = "- [$displayName]($componentUrl) *(Loop component)*"
                if (-not [string]::IsNullOrWhiteSpace($AttachmentDir) -and $componentUrl -match 'sharepoint\.com') {
                    $localPath = Save-SharePointFile -Url $componentUrl -DestDir $AttachmentDir
                    if ($localPath) {
                        $localFilename = Split-Path $localPath -Leaf
                        $relPrefix = if ($AttachmentRelPrefix) { $AttachmentRelPrefix } else { "attachments/$(Split-Path $AttachmentDir -Leaf)/" }
                        $line = "- [$displayName]($relPrefix$localFilename) *(Loop component)* — [source]($componentUrl)"
                    }
                }
                $lines.Add($line)
            }
            continue
        }

        # Adaptive cards — extract link from metadata.webUrl (e.g. Confluence/SharePoint previews)
        if ($attType -eq 'application/vnd.microsoft.card.adaptive') {
            try {
                $cardJson = $att.content | ConvertFrom-Json -ErrorAction Stop
                $webUrl = $cardJson.metadata.webUrl
                if (-not [string]::IsNullOrWhiteSpace($webUrl)) {
                    # BFS through body to find first bolder TextBlock for the display name
                    $displayName = $null
                    $queue = [System.Collections.Generic.Queue[object]]::new()
                    if ($cardJson.body) { foreach ($n in $cardJson.body) { $queue.Enqueue($n) } }
                    while ($queue.Count -gt 0 -and -not $displayName) {
                        $node = $queue.Dequeue()
                        if ($null -eq $node -or $node -is [string]) { continue }
                        if ($node.PSObject.Properties['type'] -and $node.type -eq 'TextBlock' -and
                            $node.PSObject.Properties['weight'] -and $node.weight -eq 'bolder' -and
                            $node.PSObject.Properties['text'] -and -not [string]::IsNullOrWhiteSpace($node.text)) {
                            $m = [regex]::Match($node.text, '^\[(.+?)\]\(')
                            $displayName = if ($m.Success) { $m.Groups[1].Value } else { $node.text }
                        }
                        else {
                            foreach ($prop in $node.PSObject.Properties) {
                                $v = $prop.Value
                                if ($null -eq $v) { continue }
                                if ($v -is [array]) { foreach ($child in $v) { if ($child -is [PSCustomObject]) { $queue.Enqueue($child) } } }
                                elseif ($v -is [PSCustomObject]) { $queue.Enqueue($v) }
                            }
                        }
                    }
                    $name = if ($displayName) { $displayName } else { 'Link' }
                    $line = "- [$name]($webUrl)"
                    if (-not [string]::IsNullOrWhiteSpace($AttachmentDir) -and $webUrl -match 'sharepoint\.com') {
                        $localPath = Save-SharePointFile -Url $webUrl -DestDir $AttachmentDir
                        if ($localPath) {
                            $localFilename = Split-Path $localPath -Leaf
                            $relPrefix = if ($AttachmentRelPrefix) { $AttachmentRelPrefix } else { "attachments/$(Split-Path $AttachmentDir -Leaf)/" }
                            $line = "- [$name]($relPrefix$localFilename) — [source]($webUrl)"
                        }
                    }
                    $lines.Add($line)
                }
            }
            catch { }
            continue
        }

        # Skip other card types (hero, thumbnail, etc.)
        if ($attType -like 'application/vnd.microsoft.card*') { continue }

        $name = if ($att.name) { $att.name } else { '' }
        $url  = if ($att.contentUrl) { $att.contentUrl } else { '' }

        # Fallback: for reference attachments with null contentUrl, try content property
        if ([string]::IsNullOrWhiteSpace($url) -and $att.content) {
            $candidate = $att.content.Trim()
            if ($candidate -match '^https?://') { $url = $candidate }
        }

        if ([string]::IsNullOrWhiteSpace($name) -and [string]::IsNullOrWhiteSpace($url)) { continue }

        $displayName = if ([string]::IsNullOrWhiteSpace($name)) { $url } else { $name }
        $line = "- [$displayName]($url)"

        if (-not [string]::IsNullOrWhiteSpace($AttachmentDir) -and $url -match 'sharepoint\.com') {
            $localPath = Save-SharePointFile -Url $url -DestDir $AttachmentDir -Filename $name
            if ($localPath) {
                $relPrefix = if ($AttachmentRelPrefix) { $AttachmentRelPrefix } else { "attachments/$(Split-Path $AttachmentDir -Leaf)/" }
                $line = "- [$displayName]($relPrefix$name) — [source]($url)"
            }
        }
        # Annotate Loop components
        if ($url -match ':fl:') {
            $line += ' *(Loop component)*'
        }

        $lines.Add($line)
    }

    if ($lines.Count -eq 0) { return $null }
    return "**Attachments:**`n$($lines -join "`n")"
}

function Format-ChatMessage {
    [CmdletBinding()]
    param(
        [object]$Message,
        [string]$AttachmentDir = '',
        [string]$AttachmentRelPrefix = ''
    )

    $bodyContent = $null
    if ($Message.body -and -not [string]::IsNullOrWhiteSpace($Message.body.content)) {
        $raw = if ($Message.body.contentType -eq 'html') {
            ConvertFrom-HtmlToPlainText -Html $Message.body.content
        }
        else {
            $Message.body.content.Trim()
        }
        if (-not [string]::IsNullOrWhiteSpace($raw)) { $bodyContent = $raw }
    }

    # Download SharePoint links embedded in the message body (e.g. Loop components via empty <a> tags)
    if ($bodyContent -and -not [string]::IsNullOrWhiteSpace($AttachmentDir)) {
        $linkPattern = [regex]'\[([^\]]+)\]\((https?://[^\s)]*sharepoint\.com[^\s)]*)\)'
        foreach ($m in $linkPattern.Matches($bodyContent)) {
            $linkText = $m.Groups[1].Value
            $linkUrl  = $m.Groups[2].Value
            $localPath = Save-SharePointFile -Url $linkUrl -DestDir $AttachmentDir
            if ($localPath) {
                $localFilename = Split-Path $localPath -Leaf
                $relPrefix = if ($AttachmentRelPrefix) { $AttachmentRelPrefix } else { "attachments/$(Split-Path $AttachmentDir -Leaf)/" }
                $replacement = "[$linkText]($relPrefix$localFilename) *(Loop component)* — [source]($linkUrl)"
            }
            else {
                $replacement = "$($m.Value) *(Loop component)*"
            }
            $bodyContent = $bodyContent.Replace($m.Value, $replacement)
        }
    }

    $attachmentBlock = Format-Attachments -Attachments $Message.attachments -AttachmentDir $AttachmentDir -AttachmentRelPrefix $AttachmentRelPrefix

    if (-not $bodyContent -and -not $attachmentBlock) { return $null }

    $senderName = if ($Message.from -and $Message.from.user -and $Message.from.user.displayName) {
        $Message.from.user.displayName
    }
    else { '(unknown)' }

    try {
        $msgDt = [datetime]::Parse($Message.createdDateTime, $null, [System.Globalization.DateTimeStyles]::RoundtripKind).ToLocalTime()
        $timeDisplay = $msgDt.ToString('h:mm tt')
    }
    catch {
        $timeDisplay = $Message.createdDateTime
    }

    $parts = [System.Collections.Generic.List[string]]::new()
    if ($bodyContent) { $parts.Add($bodyContent) }
    if ($attachmentBlock) { $parts.Add($attachmentBlock) }
    $body = $parts -join "`n`n"

    return @"
<!-- msg:$($Message.id) -->
<!-- ts:$($Message.createdDateTime) -->
**$senderName** - $timeDisplay

$body

---
"@
}

function New-MessageFileHeader {
    [CmdletBinding()]
    param(
        [string]$Subject,
        [string]$EventId,
        [string]$ChatId
    )

    return @"
# Chat: $Subject

> eventId: $EventId
> chatId: $ChatId

---
"@
}

function Get-ChatIdShortHash {
    [CmdletBinding()]
    param([string]$ChatId)
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($ChatId)
    $hash  = [System.Security.Cryptography.SHA256]::HashData($bytes)
    return [BitConverter]::ToString($hash, 0, 6).Replace('-', '').ToLowerInvariant()
}

function Read-ChatIndex {
    [CmdletBinding()]
    param([string]$MessagesPath)
    $indexPath = Join-Path $MessagesPath 'chat-index.json'
    if (Test-Path $indexPath) {
        return Get-Content $indexPath -Raw | ConvertFrom-Json -AsHashtable
    }
    return @{ version = 1; chats = @{} }
}

function Write-ChatIndex {
    [CmdletBinding()]
    param([string]$MessagesPath, [hashtable]$Index)
    $indexPath = Join-Path $MessagesPath 'chat-index.json'
    $utf8NoBom = [System.Text.UTF8Encoding]::new($false)
    [System.IO.File]::WriteAllText($indexPath, ($Index | ConvertTo-Json -Depth 6), $utf8NoBom)
}

function Build-ChatIndex {
    [CmdletBinding()]
    param([string]$MessagesPath)
    $index    = @{ version = 1; chats = @{} }
    $weekDirs = Get-ChildItem -Path $MessagesPath -Directory -Filter 'week*' | Sort-Object Name
    foreach ($weekDir in $weekDirs) {
        $weekNum = [int]($weekDir.Name -replace '\D', '')
        foreach ($file in Get-ChildItem -Path $weekDir.FullName -Filter '*.md') {
            $head    = Get-Content $file.FullName -TotalCount 8 -ErrorAction SilentlyContinue
            $chatId  = $null; $eventId = $null; $subject = $null; $isStub = $false
            foreach ($line in $head) {
                if ($line -match '^#\s+Chat:\s+(.+)')    { $subject = $Matches[1].Trim() }
                if ($line -match '^>\s*chatId:\s*(.+)')  { $chatId  = $Matches[1].Trim() }
                if ($line -match '^>\s*eventId:\s*(.+)') { $eventId = $Matches[1].Trim() }
                if ($line -match '^>\s*canonical:\s*')   { $isStub  = $true }
            }
            if (-not $chatId -or $isStub) { continue }
            $relPath = "$($weekDir.Name)/$($file.Name)"
            if (-not $index.chats.ContainsKey($chatId)) {
                $index.chats[$chatId] = @{
                    subject       = if ($subject) { $subject } else { '' }
                    canonicalFile = $relPath
                    attachmentDir = $null
                    occurrences   = @(@{ eventId = $eventId; file = $relPath; weekNumber = $weekNum })
                }
            } else {
                $entry        = $index.chats[$chatId]
                $entry.occurrences += @{ eventId = $eventId; file = $relPath; weekNumber = $weekNum }
                $canonWeek    = [int](($entry.canonicalFile -split '/')[0] -replace '\D', '')
                if ($weekNum -gt $canonWeek) { $entry.canonicalFile = $relPath }
            }
        }
    }
    return $index
}

function New-MessageFileStub {
    [CmdletBinding()]
    param(
        [string]$StubPath,
        [string]$Subject,
        [string]$EventId,
        [string]$ChatId,
        [string]$CanonicalRelPath   # relative to _messages/ e.g. "week14/foo.md"
    )
    $relLink = "../$CanonicalRelPath"
    $content = @"
# Chat: $Subject

> eventId: $EventId
> chatId: $ChatId
> canonical: $CanonicalRelPath

See [latest messages]($relLink).
"@
    [System.IO.File]::WriteAllText($StubPath, $content, [System.Text.UTF8Encoding]::new($false))
}

function Invoke-ChatIndexMigration {
    # One-time pass: converts duplicate occurrence files to stubs and consolidates attachments.
    # Returns the number of stubs created.
    [CmdletBinding()]
    param([string]$MessagesPath, [hashtable]$Index)
    $utf8NoBom    = [System.Text.UTF8Encoding]::new($false)
    $stubsCreated = 0
    foreach ($chatId in @($Index.chats.Keys)) {
        $entry = $Index.chats[$chatId]
        $occs  = @($entry.occurrences | Sort-Object { $_.weekNumber })
        if ($occs.Count -lt 2) { continue }

        $canonicalRelPath  = $entry.canonicalFile
        $canonicalFullPath = Join-Path $MessagesPath $canonicalRelPath
        if (-not (Test-Path $canonicalFullPath)) {
            Write-Warning "Migration: canonical not found, skipping: $canonicalRelPath"
            continue
        }

        # Set up shared attachment dir
        $hash          = Get-ChatIdShortHash -ChatId $chatId
        $sharedDir     = Join-Path $MessagesPath "attachments/$hash"
        if (-not (Test-Path $sharedDir)) { New-Item -ItemType Directory -Path $sharedDir | Out-Null }
        $entry.attachmentDir = "attachments/$hash"

        # Rewrite attachment paths in canonical and migrate files from per-week dirs
        $content = [System.IO.File]::ReadAllText($canonicalFullPath)
        foreach ($occ in $occs) {
            $occBase       = [System.IO.Path]::GetFileNameWithoutExtension($occ.file)
            $occWeekPart   = ($occ.file -split '/')[0]
            $perWeekDir    = Join-Path $MessagesPath "$occWeekPart/attachments/$occBase"
            $oldPrefix     = "attachments/$occBase/"
            $newPrefix     = "../attachments/$hash/"
            if ($content.Contains($oldPrefix)) { $content = $content.Replace($oldPrefix, $newPrefix) }
            if (Test-Path $perWeekDir) {
                Get-ChildItem $perWeekDir | ForEach-Object {
                    $dest = Join-Path $sharedDir $_.Name
                    if (-not (Test-Path $dest)) { Move-Item $_.FullName $dest -ErrorAction SilentlyContinue }
                }
                $remaining = @(Get-ChildItem $perWeekDir -ErrorAction SilentlyContinue)
                if ($remaining.Count -eq 0) { Remove-Item $perWeekDir -ErrorAction SilentlyContinue }
            }
        }
        [System.IO.File]::WriteAllText($canonicalFullPath, $content, $utf8NoBom)

        # Convert non-canonical files to stubs
        foreach ($occ in $occs) {
            if ($occ.file -eq $canonicalRelPath) { continue }
            $stubPath = Join-Path $MessagesPath $occ.file
            if (-not (Test-Path $stubPath)) { continue }
            $occHead  = Get-Content $stubPath -TotalCount 8 -ErrorAction SilentlyContinue
            $isStub   = $false
            foreach ($line in $occHead) { if ($line -match '^>\s*canonical:') { $isStub = $true; break } }
            if ($isStub) { continue }
            New-MessageFileStub -StubPath $stubPath -Subject $entry.subject `
                -EventId $occ.eventId -ChatId $chatId -CanonicalRelPath $canonicalRelPath
            $stubsCreated++
            Write-Verbose "Migration: stub created for $($occ.file)"
        }
    }
    return $stubsCreated
}

#endregion

#region Main

# Ensure output directory exists
if (-not (Test-Path $OutputPath)) {
    New-Item -ItemType Directory -Path $OutputPath | Out-Null
    Write-Host "Created output directory: $OutputPath" -ForegroundColor Cyan
}

# Resolve date range — mirrors Search-MgCalendarEvent logic
$now = Get-Date
$start = $null
$end = $null

switch ($PSCmdlet.ParameterSetName) {
    'Today' {
        $start = $now.Date
        $end = $now.Date.AddDays(1)
    }
    'ThisWeek' {
        $daysToMonday = [int]$now.DayOfWeek - 1
        if ($daysToMonday -lt 0) { $daysToMonday = 6 }
        $start = $now.Date.AddDays(-$daysToMonday)
        $end = $start.AddDays(7)
    }
    'NextWeek' {
        $daysToMonday = [int]$now.DayOfWeek - 1
        if ($daysToMonday -lt 0) { $daysToMonday = 6 }
        $start = $now.Date.AddDays(-$daysToMonday + 7)
        $end = $start.AddDays(7)
    }
    'DateRange' {
        $start = if ($PSBoundParameters.ContainsKey('StartDate')) { $StartDate } else { $now.Date }
        $end = if ($PSBoundParameters.ContainsKey('EndDate')) { $EndDate } else { $start.AddDays(7) }
    }
}

if ($start -ge $end) {
    throw "StartDate ($($start.ToString('yyyy-MM-dd'))) must be before EndDate ($($end.ToString('yyyy-MM-dd')))."
}

Write-Host "Fetching events $($start.ToString('yyyy-MM-dd')) to $($end.AddDays(-1).ToString('yyyy-MM-dd'))..." -ForegroundColor Cyan

# Ensure Graph auth
Connect-MgGraphToken -Quiet

# Fetch events
$CalEvents = Search-MgCalendarEvent -StartDate $start -EndDate $end -Detailed -All

$countFetched = @($CalEvents).Count
$countFiltered              = 0
$countSkipped               = 0
$countCreated               = 0
$countUpdated               = 0
$countMessagesExported      = 0
$countChatsNotFound         = 0
$countAttachmentsDownloaded = 0
$countConverted             = 0
$countMoved                 = 0
$countStubsCreated          = 0
$countStubsUpdated          = 0
$countCanonicalsMoved       = 0

Write-Host "Fetched $countFetched event(s)." -ForegroundColor Cyan

if (-not (Test-Path $MessagesOutputPath)) {
    New-Item -ItemType Directory -Path $MessagesOutputPath | Out-Null
    Write-Host "Created messages directory: $MessagesOutputPath" -ForegroundColor Cyan
}

# Load or build chat index (used for recurring-chat deduplication)
$chatIndexPath = Join-Path $MessagesOutputPath 'chat-index.json'
if (Test-Path $chatIndexPath) {
    $chatIndex = Read-ChatIndex -MessagesPath $MessagesOutputPath
} else {
    $chatIndex = Build-ChatIndex -MessagesPath $MessagesOutputPath
    if ($chatIndex.chats.Count -gt 0) {
        Write-Host "Built chat index from $($chatIndex.chats.Count) existing chat(s); migrating duplicates..." -ForegroundColor Cyan
        $countStubsCreated += Invoke-ChatIndexMigration -MessagesPath $MessagesOutputPath -Index $chatIndex
    }
}

if ($Commit) {
    $notesRoot = $env:NOTES_PATH
    Push-Location $notesRoot
    try {
        $status = git status --porcelain
        if ($status) {
            git add --all
            if ($LASTEXITCODE -ne 0) { Write-Warning "git add failed (exit code $LASTEXITCODE)" }
            $ts = (Get-Date).ToString('yyyy-MM-ddTHH:mm')
            git commit -m "meeting notes pre-export $ts"
            if ($LASTEXITCODE -ne 0) { Write-Warning "git commit failed (exit code $LASTEXITCODE)" }
            Write-Host "Committed existing changes in $notesRoot" -ForegroundColor Cyan
        }
        else {
            Write-Host "No uncommitted changes to commit." -ForegroundColor DarkGray
        }
    }
    finally {
        Pop-Location
    }
}

# Build event ID → file path lookup for detecting rescheduled (moved) meetings.
# Scans all week directories — the old file may be in a different week than the export range.
$eventIdToPath = [hashtable]@{}
foreach ($scanWeekDir in Get-ChildItem -Path $OutputPath -Directory -Filter 'week*') {
    foreach ($mdFile in Get-ChildItem -Path $scanWeekDir.FullName -Filter '*.md') {
        foreach ($line in Get-Content $mdFile.FullName -TotalCount 4 -ErrorAction SilentlyContinue) {
            if ($line -match '^>\s*id:\s*(.+)') {
                $eventIdToPath[$Matches[1].Trim()] = $mdFile.FullName
                break
            }
        }
    }
}
Write-Verbose "Indexed $($eventIdToPath.Count) event IDs from existing meeting files"

# User info cache (keyed by email)
$userCache = [hashtable]@{}

# Filename collision tracking (keyed by base filename without extension)
$filenamesSeen = [hashtable]@{}

foreach ($CalEvent in $CalEvents) {
    # --- Filter ---
    if ($CalEvent.isCancelled -eq $true) {
        Write-Verbose "Filtered (cancelled): $($CalEvent.subject)"
        $countFiltered++
        continue
    }
    if ($CalEvent.responseStatus -and $CalEvent.responseStatus.response -eq 'declined') {
        Write-Verbose "Filtered (declined): $($CalEvent.subject)"
        $countFiltered++
        continue
    }
    if ($CalEvent.isAllDay -eq $true) {
        Write-Verbose "Filtered (all-day): $($CalEvent.subject)"
        $countFiltered++
        continue
    }
    if ($CalEvent.showAs -eq 'free') {
        Write-Verbose "Filtered (free/focus): $($CalEvent.subject)"
        $countFiltered++
        continue
    }
    if ($CalEvent.responseStatus -and $CalEvent.responseStatus.response -eq 'organizer') {
        $selfEmail = if ($CalEvent.organizer -and $CalEvent.organizer.emailAddress) {
            $CalEvent.organizer.emailAddress.address
        } else { '' }
        $otherAttendees = @($CalEvent.attendees | Where-Object {
            $_.emailAddress -and $_.emailAddress.address -ine $selfEmail
        })
        if ($otherAttendees.Count -eq 0) {
            Write-Verbose "Filtered (solo): $($CalEvent.subject)"
            $countFiltered++
            continue
        }
    }

    # --- Build filename ---
    $safeSubject = ConvertTo-SafeFilename -Subject ($CalEvent.subject ?? '')
    $orgName = if ($CalEvent.organizer -and $CalEvent.organizer.emailAddress) {
        $CalEvent.organizer.emailAddress.name
    } else { '' }
    $safeOrganizer = ConvertTo-SafeFilename -Subject ($orgName ?? '')
    $startDt = [datetime]::SpecifyKind(
        [datetime]::Parse($CalEvent.start.dateTime, [System.Globalization.CultureInfo]::InvariantCulture),
        [System.DateTimeKind]::Utc
    ).ToLocalTime()
    $datePart = $startDt.ToString('yyyy-MM-dd')
    $timePart = $startDt.ToString('HHmm')
    $isoWeek = [System.Globalization.ISOWeek]::GetWeekOfYear($startDt)
    $weekDir = Join-Path $OutputPath "week$isoWeek"
    if (-not (Test-Path $weekDir)) {
        New-Item -ItemType Directory -Path $weekDir | Out-Null
    }
    $baseFilename = "$datePart-$timePart-$safeOrganizer-$safeSubject"
    $candidate = $baseFilename
    $counter = 2
    while ($filenamesSeen.ContainsKey($candidate)) {
        $candidate = "$baseFilename-$counter"
        $counter++
    }
    $baseFilename = $candidate
    $filenamesSeen[$baseFilename] = $true

    $filename = "$baseFilename.md"
    $filePath = Join-Path $weekDir $filename

    # --- Detect rescheduled (moved) meeting ---
    if ($eventIdToPath.ContainsKey($CalEvent.id)) {
        $oldPath = $eventIdToPath[$CalEvent.id]
        if ($oldPath -ne $filePath) {
            $oldRelName = Split-Path $oldPath -Leaf
            Move-Item -Path $oldPath -Destination $filePath -Force
            Write-Host "Moved:   $oldRelName -> week$isoWeek/$filename" -ForegroundColor Magenta

            # Move corresponding message file if it exists
            $oldWeekDirName = Split-Path (Split-Path $oldPath -Parent) -Leaf
            $oldMsgDir      = Join-Path $MessagesOutputPath $oldWeekDirName
            $oldMsgPath     = Join-Path $oldMsgDir $oldRelName
            if (Test-Path $oldMsgPath) {
                $newMsgDir  = Join-Path $MessagesOutputPath "week$isoWeek"
                if (-not (Test-Path $newMsgDir)) {
                    New-Item -ItemType Directory -Path $newMsgDir | Out-Null
                }
                $newMsgPath = Join-Path $newMsgDir $filename
                Move-Item -Path $oldMsgPath -Destination $newMsgPath -Force
                Write-Verbose "Moved message file: $oldRelName -> week$isoWeek/$filename"

                # Update chat index if this file is tracked
                $oldMsgRelPath = "$oldWeekDirName/$oldRelName"
                $newMsgRelPath = "week$isoWeek/$filename"
                foreach ($entry in $chatIndex.chats.Values) {
                    if ($entry.canonicalFile -eq $oldMsgRelPath) {
                        $entry.canonicalFile = $newMsgRelPath
                    }
                    foreach ($occ in $entry.occurrences) {
                        if ($occ.file -eq $oldMsgRelPath) {
                            $occ.file       = $newMsgRelPath
                            $occ.weekNumber = $isoWeek
                        }
                    }
                }
            }

            $eventIdToPath[$CalEvent.id] = $filePath
            $countMoved++
        }
    }

    # --- Download calendar invite attachments (runs regardless of file existence) ---
    $eventAttachments    = @()
    $inviteConversionMap = @{}
    if ($IncludeAttachments) {
        $inviteAttDir     = Join-Path $weekDir "attachments/$baseFilename"
        $eventAttachments = @(Save-MgEventAttachment -EventId $CalEvent.id -DestDir $inviteAttDir)
        if ($ConvertAttachments -and $eventAttachments.Count -gt 0 -and (Test-Path $inviteAttDir)) {
            $inviteConversionMap = ConvertFrom-DocumentAttachments -Directory $inviteAttDir -Force:$Force
            if ($inviteConversionMap.Count -gt 0) {
                $countConverted += $inviteConversionMap.Count
            }
        }
    }

    # --- Create meeting note (write-once unless -Force) ---
    $fileExists = Test-Path $filePath
    if ($fileExists -and -not $Force) {
        Write-Verbose "Skipping (exists): $filename"
        $countSkipped++
    }
    else {
        # --- Look up organizer ---
        $orgEmail = ''
        $orgName = ''
        if ($CalEvent.organizer -and $CalEvent.organizer.emailAddress) {
            $orgEmail = $CalEvent.organizer.emailAddress.address
            $orgName = $CalEvent.organizer.emailAddress.name
        }

        $organizerInfo = if (-not $NoLookup -and $orgEmail) {
            Get-UserInfo -Email $orgEmail -FallbackName $orgName -Cache $userCache
        }
        else {
            [PSCustomObject]@{ DisplayName = $orgName; JobTitle = ''; Department = '' }
        }

        # --- Build attendee rows ---
        # Collect all attendees from the event
        $CalEventAttendees = [System.Collections.Generic.List[PSCustomObject]]::new()
        if ($CalEvent.attendees) {
            foreach ($att in $CalEvent.attendees) {
                $attEmail = if ($att.emailAddress) { $att.emailAddress.address } else { '' }
                $attName = if ($att.emailAddress) { $att.emailAddress.name } else { '' }
                $attResponse = if ($att.status -and $att.status.response) { $att.status.response } else { 'none' }

                $attInfo = if (-not $NoLookup -and $attEmail) {
                    Get-UserInfo -Email $attEmail -FallbackName $attName -Cache $userCache
                }
                else {
                    [PSCustomObject]@{ DisplayName = $attName; JobTitle = ''; Department = '' }
                }

                $CalEventAttendees.Add([PSCustomObject]@{
                        DisplayName = $attInfo.DisplayName
                        JobTitle    = $attInfo.JobTitle
                        Department  = $attInfo.Department
                        Response    = Format-AttendeeResponse -Response $attResponse
                        Email       = $attEmail
                    })
            }
        }

        # Build final attendee list: organizer first (marked as "organizer"), then rest sorted by response
        $attendeeRows = [System.Collections.Generic.List[PSCustomObject]]::new()

        # Add organizer row
        $orgRowInList = $CalEventAttendees | Where-Object { $_.Email -ieq $orgEmail } | Select-Object -First 1
        if ($orgRowInList) {
            $attendeeRows.Add([PSCustomObject]@{
                    DisplayName = $orgRowInList.DisplayName
                    Email       = $orgRowInList.Email
                    JobTitle    = $orgRowInList.JobTitle
                    Department  = $orgRowInList.Department
                    Response    = 'organizer'
                })
        }
        else {
            # Organizer not in attendee list (e.g. external organizer) — add from lookup
            $attendeeRows.Add([PSCustomObject]@{
                    DisplayName = $organizerInfo.DisplayName
                    Email       = $orgEmail
                    JobTitle    = $organizerInfo.JobTitle
                    Department  = $organizerInfo.Department
                    Response    = 'organizer'
                })
        }

        # Add remaining attendees sorted by response priority
        $responsePriority = @{ 'accepted' = 0; 'tentative' = 1; 'none' = 2; 'declined' = 3 }
        $others = $CalEventAttendees |
        Where-Object { $_.Email -ine $orgEmail } |
        Sort-Object {
            $r = $_.Response
            if ($responsePriority.ContainsKey($r)) { $responsePriority[$r] } else { 2 }
        }
        foreach ($att in $others) {
            $attendeeRows.Add([PSCustomObject]@{
                    DisplayName = $att.DisplayName
                    Email       = $att.Email
                    JobTitle    = $att.JobTitle
                    Department  = $att.Department
                    Response    = $att.Response
                })
        }

        # --- Fetch event body ---
        $eventBody  = ''
        $eventLinks = @()
        try {
            $fullEvent = Get-MgCalendarEvent -Id $CalEvent.id
            if ($fullEvent.body -and $fullEvent.body.content) {
                if ($fullEvent.body.contentType -eq 'html') {
                    $extracted  = ConvertFrom-HtmlExtractLinks -Html $fullEvent.body.content
                    $eventLinks = $extracted.Links
                    $rawBody    = ConvertFrom-HtmlToPlainText -Html $extracted.Html
                }
                else {
                    $rawBody = $fullEvent.body.content.Trim()
                }
                $eventBody = Remove-TeamsMeetingBoilerplate -Text $rawBody
            }
        }
        catch {
            Write-Verbose "Could not fetch event body for '$($CalEvent.subject)': $_"
        }

        # --- Generate and write file ---
        $contentParams = @{
            CalEvent             = $CalEvent
            OrganizerInfo        = $organizerInfo
            OrganizerEmail       = $orgEmail
            AttendeeRows         = $attendeeRows
            Body                 = $eventBody
            Links                = $eventLinks
            Attachments          = $eventAttachments
            ConvertedAttachments = $inviteConversionMap
            AttachmentRelPrefix  = "attachments/$baseFilename/"
        }
        $content = New-MeetingNoteContent @contentParams

        if ($fileExists) {
            # Force-update: preserve ## Notes section and everything below it
            $existingContent = [System.IO.File]::ReadAllText($filePath, [System.Text.UTF8Encoding]::new($false))
            $notesMarker = '## Notes'
            $notesIndex = $existingContent.IndexOf($notesMarker)
            if ($notesIndex -ge 0) {
                $preservedNotes = $existingContent.Substring($notesIndex)
                $genNotesIndex = $content.IndexOf($notesMarker)
                $content = $content.Substring(0, $genNotesIndex) + $preservedNotes
            }
            [System.IO.File]::WriteAllText($filePath, $content, [System.Text.UTF8Encoding]::new($false))
            Write-Host "Updated: $filename" -ForegroundColor Cyan
            $countUpdated++
        }
        else {
            [System.IO.File]::WriteAllText($filePath, $content, [System.Text.UTF8Encoding]::new($false))
            Write-Host "Created: $filename" -ForegroundColor Green
            $countCreated++
        }

        & "$PSScriptRoot/Format-Markdown.ps1" -Path $filePath -Fix -InPlace -Quiet
    }

    # --- Export chat messages ---
    if ($CalEvent.isOnlineMeeting) {
        $msgWeekDir  = Join-Path $MessagesOutputPath "week$isoWeek"
        if (-not (Test-Path $msgWeekDir)) {
            New-Item -ItemType Directory -Path $msgWeekDir | Out-Null
        }
        $msgFilePath = Join-Path $msgWeekDir $filename
        $utf8NoBom   = [System.Text.UTF8Encoding]::new($false)

        $chat = Get-MgMeetingChat -EventId $CalEvent.id
        if (-not $chat) {
            Write-Verbose "No chat found for: $($CalEvent.subject)"
            $countChatsNotFound++
            continue
        }
        $chatId     = $chat.id
        $indexEntry = if ($chatIndex.chats.ContainsKey($chatId)) { $chatIndex.chats[$chatId] } else { $null }

        # Recover from stale index: canonical file missing on disk
        if ($indexEntry) {
            $testCanonicalPath = Join-Path $MessagesOutputPath $indexEntry.canonicalFile
            if (-not (Test-Path $testCanonicalPath)) {
                $bestOcc = @($indexEntry.occurrences |
                    Where-Object { Test-Path (Join-Path $MessagesOutputPath $_.file) } |
                    Sort-Object { $_.weekNumber }) | Select-Object -Last 1
                if ($bestOcc) {
                    $indexEntry.canonicalFile = $bestOcc.file
                    Write-Warning "Canonical file missing; promoted: $($bestOcc.file)"
                } else {
                    Write-Warning "Stale chat-index entry for ${chatId}: canonical and all occurrences missing. Reinitializing."
                    [void]$chatIndex.chats.Remove($chatId)
                    $indexEntry = $null
                }
            }
        }

        if ($indexEntry) {
            # --- Known recurring chat ---
            $canonicalRelPath  = $indexEntry.canonicalFile
            $canonicalFullPath = Join-Path $MessagesOutputPath $canonicalRelPath

            $canonicalWeekNum    = [int](($canonicalRelPath -split '/')[0] -replace '\D', '')
            $newCanonicalRelPath = "week$isoWeek/$filename"
            $isNewCanonical      = ($newCanonicalRelPath -ne $canonicalRelPath)

            if ($isoWeek -ge $canonicalWeekNum) {
                # Setup attachment directory
                if ($isNewCanonical -or $indexEntry.attachmentDir) {
                    $hash            = Get-ChatIdShortHash -ChatId $chatId
                    $sharedAttachDir = Join-Path $MessagesOutputPath "attachments/$hash"
                    if (-not (Test-Path $sharedAttachDir)) {
                        New-Item -ItemType Directory -Path $sharedAttachDir | Out-Null
                    }
                    $attachmentDir            = $sharedAttachDir
                    $attachRelPrefix          = "../attachments/$hash/"
                    $oldAttachDir             = $indexEntry.attachmentDir
                    $indexEntry.attachmentDir = "attachments/$hash"
                } else {
                    $attachmentDir   = Join-Path $msgWeekDir "attachments/$baseFilename"
                    $attachRelPrefix = "attachments/$baseFilename/"
                    $oldAttachDir    = $null
                }

                if ($isNewCanonical) {
                    # Moving canonical to a new week's file
                    $existing = Get-ExistingMessageIds -FilePath $canonicalFullPath
                    $knownIds = $existing.Ids
                    $latestDt = $existing.LatestDateTime

                    # Copy old canonical content to new file
                    if (-not (Test-Path $msgFilePath)) {
                        $oldContent = [System.IO.File]::ReadAllText($canonicalFullPath)
                        # Update eventId to this occurrence
                        $oldContent = [regex]::Replace($oldContent, '^> eventId: .+$',
                            "> eventId: $($CalEvent.id)",
                            [System.Text.RegularExpressions.RegexOptions]::Multiline)
                        # Rewrite per-week attachment paths to shared paths if transitioning
                        if (-not $oldAttachDir) {
                            $oldBase    = [System.IO.Path]::GetFileNameWithoutExtension($canonicalRelPath)
                            $oldContent = $oldContent.Replace("attachments/$oldBase/", $attachRelPrefix)
                        }
                        [System.IO.File]::WriteAllText($msgFilePath, $oldContent, $utf8NoBom)
                    }

                    # Migrate per-week attachments to shared dir (first time becoming recurring)
                    if (-not $oldAttachDir) {
                        $oldBase       = [System.IO.Path]::GetFileNameWithoutExtension($canonicalRelPath)
                        $oldWeekPart   = ($canonicalRelPath -split '/')[0]
                        $oldPerWeekDir = Join-Path $MessagesOutputPath "$oldWeekPart/attachments/$oldBase"
                        if (Test-Path $oldPerWeekDir) {
                            Get-ChildItem $oldPerWeekDir | ForEach-Object {
                                $dest = Join-Path $sharedAttachDir $_.Name
                                if (-not (Test-Path $dest)) { Move-Item $_.FullName $dest -ErrorAction SilentlyContinue }
                            }
                            $remaining = @(Get-ChildItem $oldPerWeekDir -ErrorAction SilentlyContinue)
                            if ($remaining.Count -eq 0) { Remove-Item $oldPerWeekDir -ErrorAction SilentlyContinue }
                        }
                    }

                    # Fetch and append new messages
                    $msgParams = @{ ChatId = $chatId; All = $true }
                    if ($latestDt) { $msgParams['After'] = $latestDt }
                    $fetchedMessages = Search-MgTeamsMessage @msgParams
                    $newMessages     = @($fetchedMessages | Where-Object { -not $knownIds.Contains($_.id) })
                    if ($newMessages.Count -gt 0) {
                        $newMessages = @($newMessages | Sort-Object {
                            [datetime]::Parse($_.createdDateTime, $null, [System.Globalization.DateTimeStyles]::RoundtripKind)
                        })
                        $appendBuilder = [System.Text.StringBuilder]::new()
                        foreach ($msg in $newMessages) {
                            $formatted = Format-ChatMessage -Message $msg -AttachmentDir $attachmentDir -AttachmentRelPrefix $attachRelPrefix
                            if ($formatted) {
                                [void]$appendBuilder.AppendLine($formatted)
                                $countMessagesExported++
                            }
                        }
                        if ($appendBuilder.Length -gt 0) {
                            [System.IO.File]::AppendAllText($msgFilePath, $appendBuilder.ToString(), $utf8NoBom)
                        }
                    }

                    # Get old canonical's eventId before overwriting it
                    $oldEventId = ''
                    foreach ($line in (Get-Content $canonicalFullPath -TotalCount 6 -ErrorAction SilentlyContinue)) {
                        if ($line -match '^> eventId: (.+)') { $oldEventId = $Matches[1].Trim(); break }
                    }

                    # Convert old canonical to stub
                    New-MessageFileStub -StubPath $canonicalFullPath -Subject $indexEntry.subject `
                        -EventId $oldEventId -ChatId $chatId -CanonicalRelPath $newCanonicalRelPath
                    $countCanonicalsMoved++

                    # Update all existing stubs to point to new canonical
                    foreach ($occ in $indexEntry.occurrences) {
                        if ($occ.file -eq $canonicalRelPath) { continue }
                        $occPath = Join-Path $MessagesOutputPath $occ.file
                        if (-not (Test-Path $occPath)) { continue }
                        $occEventId = ''; $isOccStub = $false
                        foreach ($line in (Get-Content $occPath -TotalCount 8 -ErrorAction SilentlyContinue)) {
                            if ($line -match '^>\s*canonical:') { $isOccStub = $true }
                            if ($line -match '^> eventId: (.+)') { $occEventId = $Matches[1].Trim() }
                        }
                        if (-not $isOccStub) { continue }
                        New-MessageFileStub -StubPath $occPath -Subject $indexEntry.subject `
                            -EventId $occEventId -ChatId $chatId -CanonicalRelPath $newCanonicalRelPath
                        $countStubsUpdated++
                    }

                    # Update index
                    $indexEntry.canonicalFile = $newCanonicalRelPath
                    if (-not ($indexEntry.occurrences | Where-Object { $_.file -eq $newCanonicalRelPath })) {
                        $indexEntry.occurrences += @{ eventId = $CalEvent.id; file = $newCanonicalRelPath; weekNumber = $isoWeek }
                    }
                    Write-Host "Canonical: $filename" -ForegroundColor Cyan

                } else {
                    # Re-running for same canonical week — append new messages only
                    $existing = Get-ExistingMessageIds -FilePath $msgFilePath
                    $knownIds = $existing.Ids
                    $latestDt = $existing.LatestDateTime

                    $msgParams = @{ ChatId = $chatId; All = $true }
                    if ($latestDt) { $msgParams['After'] = $latestDt }
                    $fetchedMessages = Search-MgTeamsMessage @msgParams
                    $newMessages     = @($fetchedMessages | Where-Object { -not $knownIds.Contains($_.id) })
                    if ($newMessages.Count -eq 0) {
                        Write-Verbose "No new messages for: $($CalEvent.subject)"
                        continue
                    }
                    $newMessages = @($newMessages | Sort-Object {
                        [datetime]::Parse($_.createdDateTime, $null, [System.Globalization.DateTimeStyles]::RoundtripKind)
                    })
                    $appendBuilder = [System.Text.StringBuilder]::new()
                    foreach ($msg in $newMessages) {
                        $formatted = Format-ChatMessage -Message $msg -AttachmentDir $attachmentDir -AttachmentRelPrefix $attachRelPrefix
                        if ($formatted) {
                            [void]$appendBuilder.AppendLine($formatted)
                            $countMessagesExported++
                        }
                    }
                    if ($appendBuilder.Length -gt 0) {
                        [System.IO.File]::AppendAllText($msgFilePath, $appendBuilder.ToString(), $utf8NoBom)
                        Write-Verbose "Appended messages to: $(Split-Path $msgFilePath -Leaf)"
                    }
                }

                # ConvertAttachments and Format-Markdown for the canonical file
                if ($ConvertAttachments -and (Test-Path $attachmentDir)) {
                    $conversionMap = ConvertFrom-DocumentAttachments -Directory $attachmentDir
                    if ($conversionMap.Count -gt 0) {
                        $countConverted += $conversionMap.Count
                        $content = [System.IO.File]::ReadAllText($msgFilePath)
                        foreach ($origName in $conversionMap.Keys) {
                            $mdName     = $conversionMap[$origName]
                            $searchStr  = "](${attachRelPrefix}$origName)"
                            $replaceStr = "$searchStr ([markdown](${attachRelPrefix}$mdName))"
                            if (-not $content.Contains($replaceStr)) {
                                $content = $content.Replace($searchStr, $replaceStr)
                            }
                        }
                        [System.IO.File]::WriteAllText($msgFilePath, $content, $utf8NoBom)
                    }
                }
                & "$PSScriptRoot/Format-Markdown.ps1" -Path $msgFilePath -Fix -InPlace -Quiet

            } else {
                # Older occurrence — create stub pointing to canonical
                if (-not (Test-Path $msgFilePath)) {
                    New-MessageFileStub -StubPath $msgFilePath -Subject $indexEntry.subject `
                        -EventId $CalEvent.id -ChatId $chatId -CanonicalRelPath $canonicalRelPath
                    $countStubsCreated++
                    Write-Host "Stub:    $filename" -ForegroundColor DarkCyan
                } else {
                    Write-Verbose "Stub already exists: $filename"
                }
                if (-not ($indexEntry.occurrences | Where-Object { $_.file -eq "week$isoWeek/$filename" })) {
                    $indexEntry.occurrences += @{ eventId = $CalEvent.id; file = "week$isoWeek/$filename"; weekNumber = $isoWeek }
                }
            }

        } else {
            # --- New chat - first occurrence ---
            $msgSubject      = if ($CalEvent.subject) { $CalEvent.subject } else { '(No Subject)' }
            $attachmentDir   = Join-Path $msgWeekDir "attachments/$baseFilename"
            $attachRelPrefix = "attachments/$baseFilename/"

            $existing = Get-ExistingMessageIds -FilePath $msgFilePath
            $knownIds = $existing.Ids
            $latestDt = $existing.LatestDateTime

            $msgParams = @{ ChatId = $chatId; All = $true }
            if ($latestDt) { $msgParams['After'] = $latestDt }
            $fetchedMessages = Search-MgTeamsMessage @msgParams
            $newMessages     = @($fetchedMessages | Where-Object { -not $knownIds.Contains($_.id) })

            if ($newMessages.Count -eq 0) {
                Write-Verbose "No new messages for: $($CalEvent.subject)"
                continue
            }

            $newMessages = @($newMessages | Sort-Object {
                [datetime]::Parse($_.createdDateTime, $null, [System.Globalization.DateTimeStyles]::RoundtripKind)
            })

            if (-not (Test-Path $msgFilePath)) {
                $header = New-MessageFileHeader -Subject $msgSubject -EventId $CalEvent.id -ChatId $chatId
                [System.IO.File]::WriteAllText($msgFilePath, $header, $utf8NoBom)
            }

            # Register in index only after the file exists on disk
            $chatIndex.chats[$chatId] = @{
                subject       = $msgSubject
                canonicalFile = "week$isoWeek/$filename"
                attachmentDir = $null
                occurrences   = @(@{ eventId = $CalEvent.id; file = "week$isoWeek/$filename"; weekNumber = $isoWeek })
            }

            $appendBuilder = [System.Text.StringBuilder]::new()
            foreach ($msg in $newMessages) {
                $formatted = Format-ChatMessage -Message $msg -AttachmentDir $attachmentDir -AttachmentRelPrefix $attachRelPrefix
                if ($formatted) {
                    [void]$appendBuilder.AppendLine($formatted)
                    $countMessagesExported++
                }
            }
            if ($appendBuilder.Length -gt 0) {
                [System.IO.File]::AppendAllText($msgFilePath, $appendBuilder.ToString(), $utf8NoBom)
                Write-Verbose "Appended messages to: $(Split-Path $msgFilePath -Leaf)"

                if ($ConvertAttachments -and (Test-Path $attachmentDir)) {
                    $conversionMap = ConvertFrom-DocumentAttachments -Directory $attachmentDir
                    if ($conversionMap.Count -gt 0) {
                        $countConverted += $conversionMap.Count
                        $content = [System.IO.File]::ReadAllText($msgFilePath)
                        foreach ($origName in $conversionMap.Keys) {
                            $mdName     = $conversionMap[$origName]
                            $searchStr  = "](${attachRelPrefix}$origName)"
                            $replaceStr = "$searchStr ([markdown](${attachRelPrefix}$mdName))"
                            if (-not $content.Contains($replaceStr)) {
                                $content = $content.Replace($searchStr, $replaceStr)
                            }
                        }
                        [System.IO.File]::WriteAllText($msgFilePath, $content, $utf8NoBom)
                    }
                }

                & "$PSScriptRoot/Format-Markdown.ps1" -Path $msgFilePath -Fix -InPlace -Quiet
            }
        }
    }
}

# Save updated chat index
Write-ChatIndex -MessagesPath $MessagesOutputPath -Index $chatIndex

# Summary
Write-Host ""
Write-Host "Summary" -ForegroundColor Cyan
Write-Host "  Created:  $countCreated" -ForegroundColor Green
Write-Host "  Updated:  $countUpdated (force-updated)" -ForegroundColor Cyan
if ($countMoved -gt 0) {
    Write-Host "  Moved:    $countMoved (rescheduled)" -ForegroundColor Magenta
}
Write-Host "  Skipped:  $countSkipped (already exist)" -ForegroundColor Yellow
Write-Host "  Filtered: $countFiltered (cancelled/declined/all-day/free/solo)" -ForegroundColor DarkGray
Write-Host "  Total:    $countFetched fetched" -ForegroundColor Cyan
Write-Host "  Messages:     $countMessagesExported exported" -ForegroundColor Green
Write-Host "  Attachments:  $countAttachmentsDownloaded downloaded" -ForegroundColor Green
if ($ConvertAttachments -and $countConverted -gt 0) {
    Write-Host "  Converted:    $countConverted attachment(s) to markdown" -ForegroundColor Green
}
if ($countChatsNotFound -gt 0) {
    Write-Host "  Chats not found: $countChatsNotFound" -ForegroundColor Yellow
}
if ($countStubsCreated -gt 0) {
    Write-Host "  Stubs created:   $countStubsCreated" -ForegroundColor DarkCyan
}
if ($countStubsUpdated -gt 0) {
    Write-Host "  Stubs updated:   $countStubsUpdated" -ForegroundColor DarkCyan
}
if ($countCanonicalsMoved -gt 0) {
    Write-Host "  Canonicals moved: $countCanonicalsMoved" -ForegroundColor Cyan
}

#endregion
