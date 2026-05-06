#Requires -Version 7.0
<#
.SYNOPSIS
Sync TASKS.md with Microsoft To Do via the Graph API.

.DESCRIPTION
Bidirectional sync between a local TASKS.md checkbox-list file and Microsoft To Do.
Maps three task sections (My Actions, Waiting On, Monitoring) to separate To Do lists.

Requires MSGraph.psm1 (loaded automatically by this script).
Requires a valid Microsoft Graph token with Tasks.ReadWrite scope — run
Connect-MgGraphToken before first use, or include Tasks.ReadWrite when generating
your token in Graph Explorer.

.PARAMETER TasksFile
Path to the TASKS.md file. Defaults to $env:NOTES_PATH\TASKS.md.

.PARAMETER Push
One-way sync: file to To Do only. Creates or updates To Do tasks to match the file.

.PARAMETER Pull
One-way sync: To Do to file only. Updates TASKS.md to reflect the current To Do state.

.PARAMETER Init
First-time setup. Parses the existing TASKS.md (table or checkbox format), rewrites it
as checkbox lists, creates three To Do lists, pushes all tasks, and embeds To Do IDs back.

.PARAMETER Prefer
Conflict resolution strategy when both sides have changed since the last sync.
  LastModified — whichever side was modified more recently wins (default).
  ToDo         — To Do always wins on conflict.
  File         — File always wins on conflict.

.PARAMETER Prune
When pushing: delete To Do tasks that have no corresponding file task (and were
previously synced). When pulling: remove file tasks that no longer exist in To Do.

.EXAMPLE
Sync-TodoTasks.ps1 -Init
First-time setup: migrates TASKS.md to checkbox format and pushes all tasks to To Do.

.EXAMPLE
Sync-TodoTasks.ps1
Bidirectional sync. Last-modified timestamp resolves conflicts.

.EXAMPLE
Sync-TodoTasks.ps1 -Push
One-way push from file to To Do.

.EXAMPLE
Sync-TodoTasks.ps1 -Pull -Prefer ToDo
Pull To Do state into the file; To Do always wins on conflict.

.EXAMPLE
Sync-TodoTasks.ps1 -WhatIf
Preview what would change without making any modifications.
#>
[CmdletBinding(DefaultParameterSetName = 'Sync', SupportsShouldProcess)]
param(
    [string]$TasksFile = (Join-Path $env:NOTES_PATH 'TASKS.md'),

    [Parameter(ParameterSetName = 'Push', Mandatory)]
    [switch]$Push,

    [Parameter(ParameterSetName = 'Pull', Mandatory)]
    [switch]$Pull,

    [Parameter(ParameterSetName = 'Init', Mandatory)]
    [switch]$Init,

    [ValidateSet('ToDo', 'File', 'LastModified')]
    [string]$Prefer = 'LastModified',

    [Parameter(ParameterSetName = 'Push')]
    [Parameter(ParameterSetName = 'Pull')]
    [Parameter(ParameterSetName = 'Sync')]
    [switch]$Prune
)

Import-Module "$PSScriptRoot/MSGraph.psm1" -Force

# ── Constants ──────────────────────────────────────────────────────────────────

$script:SyncStatePath = Join-Path $env:TEMP 'tasks-sync-state.clixml'
$script:MainSections   = @('My Actions', 'Waiting On', 'Monitoring')
$script:ApiNativeFields = @('Due', 'Remind', 'Repeat', 'Categories')

$script:SectionDescriptions = [ordered]@{
    'My Actions' = 'Tasks I own and need to drive forward.'
    'Waiting On' = 'Items blocked on someone else before I can move forward.'
    'Monitoring' = 'In progress or ongoing — not blocked but need to stay across these.'
    'Done'       = 'Completed tasks (moved here when pruning).'
}

# ── Helpers: hashing ──────────────────────────────────────────────────────────

function Get-ContentHash {
    param([string]$Content)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($Content ?? '')
        [Convert]::ToBase64String($sha.ComputeHash($bytes))
    }
    finally { $sha.Dispose() }
}

# ── Helpers: file parsing ─────────────────────────────────────────────────────

function Read-SectionListIds {
    <#
    .SYNOPSIS
    Parse TASKS.md section headers and return a hashtable of sectionName → listId.
    Section headers with embedded IDs look like: ## My Actions <!-- list:AAMk... -->
    Sections without an ID return $null for that key.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )
    $ids = [ordered]@{}
    if (-not (Test-Path $Path)) { return ,$ids }
    foreach ($line in (Get-Content $Path -Encoding UTF8)) {
        if ($line -match '^## (.+?)(?:\s+<!-- list:(\S+) -->)?\s*$') {
            $ids[$Matches[1].Trim()] = if ($Matches[2]) { $Matches[2] } else { $null }
        }
    }
    ,$ids
}

function Read-TasksFile {
    <#
    .SYNOPSIS
    Parse a TASKS.md checkbox-list file into task objects.
    Each task becomes a PSCustomObject with Section, Title, Completed, Fields, TodoId, LastModified.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Path
    )

    $tasks = [System.Collections.Generic.List[PSCustomObject]]::new()
    if (-not (Test-Path $Path)) { return ,$tasks }

    $currentSection = $null
    $currentTask    = $null

    foreach ($line in (Get-Content -Path $Path -Encoding UTF8)) {
        # Section header
        if ($line -match '^## (.+?)(?:\s+<!-- list:\S+ -->)?\s*$') {
            if ($currentTask) { $tasks.Add($currentTask); $currentTask = $null }
            $currentSection = $Matches[1].Trim()
            continue
        }

        # Task line: "- [ ] Title" or "- [x] ~~Title~~"
        if ($line -match '^- \[([ x])\] (.+)$') {
            if ($currentTask) { $tasks.Add($currentTask) }
            $checked = $Matches[1] -eq 'x'
            $title   = $Matches[2].Trim()
            if ($title -match '^~~(.+)~~$') { $title = $Matches[1] }  # strip strikethrough
            $importance = 'normal'
            if ($title -match '^⭐\s+(.+)$') { $importance = 'high'; $title = $Matches[1] }
            $currentTask = [PSCustomObject]@{
                Section      = $currentSection
                Title        = $title
                Completed    = $checked
                Importance   = $importance
                Fields       = [ordered]@{}
                TodoId       = $null
                LastModified = $null
            }
            continue
        }

        if (-not $currentTask) { continue }

        # Metadata field: "  - **Key:** Value"
        if ($line -match '^\s+- \*\*([^:]+):\*\* (.+)$') {
            $currentTask.Fields[$Matches[1].Trim()] = $Matches[2].Trim()
            continue
        }

        # HTML sync comment: "  <!-- todo:ID modified:datetime -->"
        if ($line -match '^\s*<!-- todo:(\S+) modified:(.+?) -->') {
            $currentTask.TodoId       = $Matches[1]
            $currentTask.LastModified = $Matches[2]
        }
    }

    if ($currentTask) { $tasks.Add($currentTask) }
    ,$tasks
}

function Read-TasksFileFromTables {
    <#
    .SYNOPSIS
    Parse a TASKS.md markdown-table file (legacy format) into task objects.
    Used only during -Init migration.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Path
    )

    $tasks = [System.Collections.Generic.List[PSCustomObject]]::new()
    if (-not (Test-Path $Path)) { return ,$tasks }

    $currentSection = $null
    $headers        = $null

    foreach ($line in (Get-Content -Path $Path -Encoding UTF8)) {
        if ($line -match '^## (.+)$') {
            $currentSection = $Matches[1].Trim()
            $headers        = $null
            continue
        }

        if ($line -notmatch '^\|' -or -not $currentSection) { continue }

        $cells = ($line -split '\|') |
            ForEach-Object { $_.Trim() } |
            Where-Object   { $_ -ne '' }
        if (-not $cells) { continue }

        # Separator row (e.g. |---|---|)
        if ([string]$cells[0] -match '^[-:]+$') { continue }

        # Header row (first table row)
        if (-not $headers) {
            $headers = @($cells)
            continue
        }

        # Data row
        $title = [string]$cells[0]
        if (-not $title) { continue }

        $fields = [ordered]@{}
        for ($i = 1; $i -lt [Math]::Min($cells.Count, $headers.Count); $i++) {
            $cellValue = [string]$cells[$i]
            if ($cellValue) { $fields[$headers[$i]] = $cellValue }
        }

        $tasks.Add([PSCustomObject]@{
            Section      = $currentSection
            Title        = $title
            Completed    = $false
            Importance   = 'normal'
            Fields       = $fields
            TodoId       = $null
            LastModified = $null
        })
    }

    ,$tasks
}

function Write-TasksFile {
    <#
    .SYNOPSIS
    Serialize task objects back to TASKS.md checkbox-list format (UTF-8, no BOM).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Path,

        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [AllowNull()]
        [object[]]$Tasks,

        [hashtable]$SectionListIds
    )

    if (-not $Tasks) { $Tasks = @() }
    $sb           = [System.Text.StringBuilder]::new()
    $hasDoneTasks = @($Tasks | Where-Object { $_.Section -eq 'Done' }).Count -gt 0

    $null = $sb.AppendLine('# Tasks')
    $null = $sb.AppendLine()
    $null = $sb.AppendLine("> Last synced: $(Get-Date -Format 'o')")
    $null = $sb.AppendLine()
    $null = $sb.AppendLine('---')

    $allSections = [System.Collections.Generic.List[string]]::new()
    $allSections.AddRange([string[]]$script:MainSections)
    if ($hasDoneTasks) { $allSections.Add('Done') }

    foreach ($section in $allSections) {
        $sectionTasks = @($Tasks | Where-Object { $_.Section -eq $section })

        $listId      = if ($SectionListIds -and $SectionListIds.Contains($section)) { $SectionListIds[$section] } else { $null }
        $listComment = if ($listId) { " <!-- list:$listId -->" } else { '' }
        $null = $sb.AppendLine()
        $null = $sb.AppendLine("## $section$listComment")
        $null = $sb.AppendLine()
        $null = $sb.AppendLine($script:SectionDescriptions[$section])

        foreach ($task in $sectionTasks) {
            $null      = $sb.AppendLine()
            $checkbox  = if ($task.Completed) { 'x' } else { ' ' }
            $isDone    = $task.Completed -and $task.Section -eq 'Done'
            $titleBase = $task.Title
            if (-not $isDone -and $task.Importance -eq 'high') { $titleBase = "⭐ $titleBase" }
            $titleText = if ($isDone) { "~~$($task.Title)~~" } else { $titleBase }
            $null = $sb.AppendLine("- [$checkbox] $titleText")

            # Emit API-native fields first (in canonical order), then remaining fields
            $nativeKeys    = $script:ApiNativeFields | Where-Object { $task.Fields.Contains($_) }
            $remainingKeys = $task.Fields.Keys | Where-Object { $_ -notin $script:ApiNativeFields }
            foreach ($key in (@($nativeKeys) + @($remainingKeys))) {
                $val = $task.Fields[$key]
                if ($null -ne $val -and $val -ne '') {
                    $null = $sb.AppendLine("  - **${key}:** $val")
                }
            }

            if ($task.TodoId) {
                $modStr = if ($task.LastModified -is [datetime]) {
                    $task.LastModified.ToString('o')
                } elseif ($task.LastModified) {
                    $task.LastModified
                } else {
                    Get-Date -Format 'o'
                }
                $null = $sb.AppendLine("  <!-- todo:$($task.TodoId) modified:$modStr -->")
            }
        }

        $null = $sb.AppendLine()
        $null = $sb.AppendLine('---')
    }

    $parentDir = Split-Path $Path -Parent
    if ($parentDir -and -not (Test-Path $parentDir)) {
        New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
    }

    $encoding = [System.Text.UTF8Encoding]::new($false)  # UTF-8 no BOM
    [System.IO.File]::WriteAllText($Path, $sb.ToString(), $encoding)
    Write-Verbose "Wrote $($Tasks.Count) tasks to '$Path'."
}

# ── Helpers: body conversion ──────────────────────────────────────────────────

function ConvertTo-TodoBody {
    <#
    .SYNOPSIS
    Serialize a Fields ordered dictionary to plain-text To Do body (one "Key: Value" per line).
    #>
    param([object]$Fields)
    if (-not $Fields -or $Fields.Count -eq 0) { return '' }
    ($Fields.Keys |
        Where-Object   { $_ -notin $script:ApiNativeFields -and $null -ne $Fields[$_] -and $Fields[$_] -ne '' } |
        ForEach-Object { "${_}: $($Fields[$_])" }) -join "`n"
}

function ConvertFrom-TodoBody {
    <#
    .SYNOPSIS
    Parse plain-text To Do body content back into an ordered Fields dictionary.
    #>
    param([string]$Body)
    $fields = [ordered]@{}
    if (-not $Body) { return $fields }
    foreach ($line in ($Body -split "`n")) {
        $line = ($line.Trim()) -replace '\r$', ''
        if ($line -match '^([^:]+): (.+)$') {
            $fields[$Matches[1].Trim()] = $Matches[2].Trim()
        }
    }
    $fields
}

function Get-PlainTextBody {
    <#
    .SYNOPSIS
    Extract plain text from a To Do task body object (handles text and HTML content types).
    #>
    param([PSObject]$Body)
    if (-not $Body -or -not $Body.content) { return '' }
    if ($Body.contentType -eq 'html') {
        $text = $Body.content
        $text = $text -replace '<br\s*/?>', "`n"
        $text = $text -replace '<[^>]+>', ''
        $text = $text -replace '&amp;', '&'
        $text = $text -replace '&lt;', '<'
        $text = $text -replace '&gt;', '>'
        $text = $text -replace '&nbsp;', ' '
        return $text.Trim()
    }
    return $Body.content.Trim()
}

# ── Helpers: sync state ───────────────────────────────────────────────────────

function Get-SyncState {
    if (Test-Path $script:SyncStatePath) {
        try {
            return Import-Clixml -Path $script:SyncStatePath
        }
        catch {
            Write-Warning "Could not load sync state from '$script:SyncStatePath': $($_.Exception.Message)"
        }
    }
    return @{
        LastSyncTime = [datetime]::MinValue
        Lists        = @{}
        Tasks        = @{}
    }
}

function Save-SyncState {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [hashtable]$State
    )
    try {
        $State | Export-Clixml -Path $script:SyncStatePath -Force
        Write-Verbose "Sync state saved to '$script:SyncStatePath'."
    }
    catch {
        Write-Warning "Could not save sync state: $($_.Exception.Message)"
    }
}

# ── Helpers: conflict resolution ─────────────────────────────────────────────

function Resolve-Conflict {
    [CmdletBinding()]
    param(
        [PSCustomObject]$FileTask,
        [PSObject]$TodoTask,
        [hashtable]$StateEntry,
        [string]$Prefer
    )

    if ($Prefer -eq 'ToDo') {
        Write-Verbose "Conflict '$($FileTask.Title)': -Prefer ToDo"
        return 'ToDo'
    }
    if ($Prefer -eq 'File') {
        Write-Verbose "Conflict '$($FileTask.Title)': -Prefer File"
        return 'File'
    }

    # LastModified: check if To Do changed since last sync
    $todoChanged = $true
    if ($StateEntry -and $StateEntry.Modified -and $TodoTask.lastModifiedDateTime) {
        $storedTime  = [datetime]::Parse($StateEntry.Modified)
        $todoTime    = [datetime]::Parse($TodoTask.lastModifiedDateTime)
        $todoChanged = $todoTime -gt $storedTime
    }

    # Check if file changed by comparing content hash
    $hash        = Get-TaskContentHash -Task $FileTask
    $fileChanged = -not $StateEntry -or ($StateEntry.ContentHash -ne $hash)

    if (-not $fileChanged) {
        Write-Verbose "Conflict '$($FileTask.Title)': only To Do changed — ToDo wins"
        return 'ToDo'
    }
    if (-not $todoChanged) {
        Write-Verbose "Conflict '$($FileTask.Title)': only file changed — File wins"
        return 'File'
    }

    # Both changed — compare actual modification timestamps
    if ($FileTask.LastModified -and $TodoTask.lastModifiedDateTime) {
        $fileTime = [datetime]::Parse($FileTask.LastModified)
        $todoTime = [datetime]::Parse($TodoTask.lastModifiedDateTime)
        $winner   = if ($todoTime -gt $fileTime) { 'ToDo' } else { 'File' }
        Write-Verbose "Conflict '$($FileTask.Title)': both changed — $winner wins (file=$fileTime, todo=$todoTime)"
        return $winner
    }

    Write-Verbose "Conflict '$($FileTask.Title)': timestamps unavailable — ToDo wins by default"
    return 'ToDo'
}

# ── Helpers: To Do field conversion ──────────────────────────────────────────

function ConvertTo-TodoStatus {
    param([string]$Section, [bool]$Completed)
    if ($Completed) { return 'completed' }
    switch ($Section) {
        'My Actions' { return 'notStarted' }
        'Waiting On' { return 'waitingOnOthers' }
        'Monitoring' { return 'inProgress' }
        'Done'       { return 'completed' }
        default      { return 'notStarted' }
    }
}

function ConvertTo-TaskImportance {
    param([PSCustomObject]$Task)
    return $Task.Importance ?? 'normal'
}

function Show-ActiveTasks {
    <#
    .SYNOPSIS
    Display tasks from the task list, grouped by section. Active tasks are shown
    per section; completed tasks are shown together at the end.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [AllowNull()]
        [object[]]$Tasks
    )

    Write-Host ''

    foreach ($section in $script:MainSections) {
        $sectionTasks = @($Tasks | Where-Object { -not $_.Completed -and $_.Section -eq $section })
        if ($sectionTasks.Count -eq 0) { continue }

        Write-Host "$section ($($sectionTasks.Count))" -ForegroundColor Cyan

        foreach ($task in $sectionTasks) {
            $prefix  = if ($task.Importance -eq 'high') { '  ⭐ ' } else { '  ' }
            $duePart = if ($task.Fields['Due']) { " (due: $($task.Fields['Due']))" } else { '' }
            Write-Host "$prefix$($task.Title)$duePart"
        }

        Write-Host ''
    }

    $completedTasks = @($Tasks | Where-Object { $_.Completed })
    if ($completedTasks.Count -gt 0) {
        Write-Host "Completed ($($completedTasks.Count))" -ForegroundColor DarkGray
        foreach ($task in $completedTasks) {
            Write-Host "  [x] $($task.Title)" -ForegroundColor DarkGray
        }
        Write-Host ''
    }
}

# ── Helpers: To Do task fetching ─────────────────────────────────────────────

function Get-AllTodoTasks {
    <#
    .SYNOPSIS
    Fetch all tasks from a To Do list, including completed tasks.
    The Graph API excludes completed tasks from the default response, so a
    second request is made with an explicit status filter and results are merged.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$ListId
    )

    $seen = [System.Collections.Generic.HashSet[string]]::new()
    $all  = [System.Collections.Generic.List[object]]::new()

    foreach ($t in (Get-MgTodoTask -ListId $ListId -All)) {
        if ($seen.Add($t.id)) { $all.Add($t) }
    }
    foreach ($t in (Get-MgTodoTask -ListId $ListId -Status completed -All)) {
        if ($seen.Add($t.id)) { $all.Add($t) }
    }

    $all
}

# ── Helpers: To Do list resolution ───────────────────────────────────────────

function Resolve-TodoList {
    <#
    .SYNOPSIS
    Return the ID of a named To Do list, creating it if it does not exist.
    Caches the result in the sync state's Lists hashtable.
    When $KnownId is supplied the list is fetched by ID first — this handles
    server-side renames. Name mismatches are reconciled according to $Prefer:
      File/LastModified — rename the To Do list to match TASKS.md.
      ToDo              — warn only; TASKS.md section header must be updated manually.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Name,

        [Parameter(Mandatory)]
        [hashtable]$State,

        [string]$KnownId,

        [ValidateSet('ToDo', 'File', 'LastModified')]
        [string]$Prefer = 'LastModified'
    )

    # ID-based lookup — bypasses name search and detects server-side renames
    if ($KnownId) {
        try {
            $listUri = "https://graph.microsoft.com/v1.0/me/todo/lists/$([Uri]::EscapeDataString($KnownId))"
            $listObj = Invoke-MgGraphRequest -Method GET -Uri $listUri -OutputType PSObject
            if ($listObj) {
                if ($listObj.displayName -ne $Name) {
                    if ($Prefer -eq 'ToDo') {
                        Write-Warning "List name mismatch: TASKS.md section '$Name', To Do list '$($listObj.displayName)'. Update the TASKS.md section header manually to match."
                    }
                    else {
                        Write-Host "Renaming To Do list '$($listObj.displayName)' → '$Name'" -ForegroundColor Yellow
                        Rename-MgTodoList -ListId $KnownId -DisplayName $Name
                    }
                }
                $State.Lists[$Name] = $KnownId
                Write-Verbose "Resolved list '$Name' by ID '$KnownId'"
                return $KnownId
            }
        }
        catch {
            Write-Verbose "List '$Name' not found by stored ID '$KnownId' — falling back to name lookup."
        }
    }

    if ($State.Lists[$Name]) { return $State.Lists[$Name] }

    $existing = Get-MgTodoList -All | Where-Object { $_.displayName -eq $Name } | Select-Object -First 1
    if ($existing) {
        $State.Lists[$Name] = $existing.id
        Write-Verbose "Found existing To Do list '$Name' (id: $($existing.id))"
        return $existing.id
    }

    Write-Host "Creating To Do list: '$Name'" -ForegroundColor Cyan
    $newList = New-MgTodoList -DisplayName $Name
    if ($newList) {
        $State.Lists[$Name] = $newList.id
        Write-Verbose "Created To Do list '$Name' (id: $($newList.id))"
        return $newList.id
    }

    Write-Error "Failed to create or find To Do list '$Name'."
    return $null
}

# ── Helpers: task push ────────────────────────────────────────────────────────

function Push-TaskToTodo {
    <#
    .SYNOPSIS
    Create a new To Do task from a file task object.
    Updates the task object in-place with the new TodoId and LastModified.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [PSCustomObject]$Task,

        [Parameter(Mandatory)]
        [string]$ListId,

        [Parameter(Mandatory)]
        [hashtable]$State,

        [string]$OrderHint
    )

    $body       = ConvertTo-TodoBody $Task.Fields
    $status     = ConvertTo-TodoStatus -Section $Task.Section -Completed $Task.Completed
    $importance = ConvertTo-TaskImportance -Task $Task

    $createSplat = @{
        ListId     = $ListId
        Title      = $Task.Title
        Status     = $status
        Importance = $importance
    }
    if ($body)      { $createSplat['Body']      = $body }
    if ($OrderHint) { $createSplat['OrderHint'] = $OrderHint }

    $apiSplat = Get-ApiNativeFieldSplat -Task $Task
    foreach ($k in $apiSplat.Keys) { $createSplat[$k] = $apiSplat[$k] }

    if (-not $PSCmdlet.ShouldProcess($Task.Title, 'Create To Do task')) { return }
    $created = New-MgTodoTask @createSplat
    if (-not $created) { return }

    $Task.TodoId       = $created.id
    $Task.LastModified = $created.lastModifiedDateTime

    # Create a linked resource for the Source field if it is an absolute-URL markdown link
    $source = $Task.Fields['Source']
    if ($source -and $source -match '^\[([^\]]+)\]\((https?://[^)]+)\)$') {
        $null = New-MgTodoLinkedResource -ListId $ListId -TaskId $created.id `
            -DisplayName $Matches[1] -WebUrl $Matches[2]
    }

    $State.Tasks[$created.id] = @{
        ListName    = $Task.Section
        ContentHash = Get-TaskContentHash -Task $Task
        Status      = $status
        Modified    = $created.lastModifiedDateTime
        OrderHint   = $OrderHint ?? ''
    }

    Write-Verbose "Created To Do task '$($Task.Title)' (id: $($created.id))"
}

# ── Helpers: API-native field extraction ─────────────────────────────────────

function Get-ApiNativeFieldSplat {
    <#
    .SYNOPSIS
    Extract API-native fields (Due, Remind, Repeat, Categories) from a task's Fields
    dictionary into a hashtable suitable for splatting to New-MgTodoTask / Update-MgTodoTask.
    #>
    param([PSCustomObject]$Task)

    $splat = @{}

    if ($Task.Fields['Due']) {
        $parsedDate = [datetime]::MinValue
        if ([datetime]::TryParse($Task.Fields['Due'], [ref]$parsedDate)) {
            $splat['DueDate'] = $parsedDate
        }
    }

    if ($Task.Fields['Remind']) {
        $parsedRemind = [datetime]::MinValue
        if ([datetime]::TryParse($Task.Fields['Remind'], [ref]$parsedRemind)) {
            $splat['ReminderDateTime'] = $parsedRemind
        }
    }

    if ($Task.Fields['Repeat']) {
        $repeat = $Task.Fields['Repeat'].ToLower().Trim()
        if ($repeat -in @('daily', 'weekdays', 'weekly', 'monthly', 'yearly')) {
            $splat['Recurrence'] = $repeat
        }
    }

    if ($Task.Fields['Categories']) {
        $cats = @($Task.Fields['Categories'] -split '\s*,\s*' | Where-Object { $_ })
        if ($cats.Count -gt 0) { $splat['Categories'] = $cats }
    }

    $splat
}

function Set-TaskFromTodoResponse {
    <#
    .SYNOPSIS
    Populate a file task's Importance property and API-native Fields
    (Due, Remind, Repeat, Categories) from a Graph API task response object.
    Removes fields from Fields when the corresponding API property is absent.
    #>
    param(
        [Parameter(Mandatory)]
        [PSCustomObject]$Task,

        [Parameter(Mandatory)]
        [PSObject]$TodoTask
    )

    # Importance
    $Task.Importance = if ($TodoTask.importance -and $TodoTask.importance -ne 'normal') {
        $TodoTask.importance
    }
    else { 'normal' }

    # Due date
    if ($TodoTask.dueDateTime -and $TodoTask.dueDateTime.dateTime) {
        $utc   = [datetime]::Parse($TodoTask.dueDateTime.dateTime)
        $local = [System.TimeZoneInfo]::ConvertTimeFromUtc($utc, [System.TimeZoneInfo]::Local)
        $Task.Fields['Due'] = $local.ToString('yyyy-MM-dd')
    }
    else { $null = $Task.Fields.Remove('Due') }

    # Reminder
    if ($TodoTask.isReminderOn -and $TodoTask.reminderDateTime -and $TodoTask.reminderDateTime.dateTime) {
        $utc   = [datetime]::Parse($TodoTask.reminderDateTime.dateTime)
        $local = [System.TimeZoneInfo]::ConvertTimeFromUtc($utc, [System.TimeZoneInfo]::Local)
        $Task.Fields['Remind'] = $local.ToString('yyyy-MM-dd HH:mm')
    }
    else { $null = $Task.Fields.Remove('Remind') }

    # Recurrence
    $repeatStr = ConvertFrom-MgRecurrence $TodoTask.recurrence
    if ($repeatStr) { $Task.Fields['Repeat'] = $repeatStr }
    else            { $null = $Task.Fields.Remove('Repeat') }

    # Categories
    if ($TodoTask.categories -and $TodoTask.categories.Count -gt 0) {
        $Task.Fields['Categories'] = $TodoTask.categories -join ', '
    }
    else { $null = $Task.Fields.Remove('Categories') }
}

function Get-TaskContentHash {
    <#
    .SYNOPSIS
    Compute a deterministic content hash for a file task object, including
    importance and all API-native fields.
    #>
    param([PSCustomObject]$Task)

    $body       = ConvertTo-TodoBody $Task.Fields
    $importance = $Task.Importance ?? 'normal'
    $due        = $Task.Fields['Due']        ?? ''
    $remind     = $Task.Fields['Remind']     ?? ''
    $repeat     = $Task.Fields['Repeat']     ?? ''
    $categories = $Task.Fields['Categories'] ?? ''
    Get-ContentHash "$($Task.Title)|$body|$($Task.Completed)|$importance|$due|$remind|$repeat|$categories"
}

function Get-TodoTaskContentHash {
    <#
    .SYNOPSIS
    Compute a deterministic content hash for a Graph API To Do task response object,
    including importance and all API-native fields.
    #>
    param([PSObject]$TodoTask)

    $plainBody  = Get-PlainTextBody $TodoTask.body
    $importance = $TodoTask.importance ?? 'normal'
    $due = if ($TodoTask.dueDateTime -and $TodoTask.dueDateTime.dateTime) {
        $utc = [datetime]::Parse($TodoTask.dueDateTime.dateTime)
        [System.TimeZoneInfo]::ConvertTimeFromUtc($utc, [System.TimeZoneInfo]::Local).ToString('yyyy-MM-dd')
    }
    else { '' }
    $remind = if ($TodoTask.isReminderOn -and $TodoTask.reminderDateTime -and $TodoTask.reminderDateTime.dateTime) {
        $utc = [datetime]::Parse($TodoTask.reminderDateTime.dateTime)
        [System.TimeZoneInfo]::ConvertTimeFromUtc($utc, [System.TimeZoneInfo]::Local).ToString('yyyy-MM-dd HH:mm')
    }
    else { '' }
    $repeat     = ConvertFrom-MgRecurrence $TodoTask.recurrence
    $categories = if ($TodoTask.categories) { $TodoTask.categories -join ', ' } else { '' }
    Get-ContentHash "$($TodoTask.title)|$plainBody|$($TodoTask.status -eq 'completed')|$importance|$due|$remind|$($repeat ?? '')|$categories"
}

# ── Main: -Init ───────────────────────────────────────────────────────────────

if ($Init) {
    Write-Host 'Initializing TASKS.md sync with Microsoft To Do...' -ForegroundColor Cyan
    Connect-MgGraphToken -Quiet

    $fileContent   = if (Test-Path $TasksFile) { Get-Content $TasksFile -Raw -Encoding UTF8 } else { '' }
    $isAlreadyInit = $fileContent -match '<!-- todo:'
    $isTableFormat = $fileContent -match '(?m)^\|'

    if ($isAlreadyInit) {
        Write-Warning 'TASKS.md already contains sync IDs — already initialized. Use the default sync mode to sync changes.'
        return
    }

    if ($isTableFormat) {
        Write-Host 'Detected table format — migrating to checkbox format.' -ForegroundColor Yellow
        $tasks = Read-TasksFileFromTables -Path $TasksFile
    }
    elseif (Test-Path $TasksFile) {
        Write-Host 'Parsing existing checkbox format.' -ForegroundColor Yellow
        $tasks = Read-TasksFile -Path $TasksFile
    }
    else {
        Write-Host 'TASKS.md not found — starting with empty task list.' -ForegroundColor Yellow
        $tasks = @()
    }

    Write-Host "Found $($tasks.Count) tasks to push." -ForegroundColor Cyan

    $state          = @{ LastSyncTime = [datetime]::MinValue; Lists = @{}; Tasks = @{} }
    $sectionListIds = Read-SectionListIds -Path $TasksFile

    foreach ($section in $script:MainSections) {
        $listId = Resolve-TodoList -Name $section -State $state -KnownId $sectionListIds[$section] -Prefer 'File'
        if (-not $listId) {
            Write-Error "Aborting: could not obtain To Do list '$section'."
            return
        }
    }
    foreach ($s in $script:MainSections) { $sectionListIds[$s] = $state.Lists[$s] }

    $pushed           = 0
    $mainSectionTasks = @($tasks | Where-Object { $_.Section -in $script:MainSections })

    foreach ($task in $mainSectionTasks) {
        $listId = $state.Lists[$task.Section]
        Push-TaskToTodo -Task $task -ListId $listId -State $state
        $pushed++
        $pct = [int](($pushed / [Math]::Max($mainSectionTasks.Count, 1)) * 100)
        Write-Progress -Activity 'Pushing tasks to To Do' `
            -Status "$pushed / $($mainSectionTasks.Count): $($task.Title)" `
            -PercentComplete $pct
    }
    Write-Progress -Activity 'Pushing tasks to To Do' -Completed

    Write-TasksFile -Path $TasksFile -Tasks $tasks -SectionListIds $sectionListIds
    $state.LastSyncTime = Get-Date
    Save-SyncState -State $state

    Write-Host "Init complete: $pushed tasks pushed to To Do. TASKS.md updated with sync IDs." -ForegroundColor Green
    return
}

# ── Main: -Push ───────────────────────────────────────────────────────────────

if ($Push) {
    Write-Host 'Push: file → To Do...' -ForegroundColor Cyan
    Connect-MgGraphToken -Quiet

    if (-not (Test-Path $TasksFile)) {
        Write-Warning "TASKS.md not found at '$TasksFile'."
        return
    }

    $tasks          = Read-TasksFile -Path $TasksFile
    $state          = Get-SyncState
    $sectionListIds = Read-SectionListIds -Path $TasksFile

    foreach ($section in $script:MainSections) {
        $null = Resolve-TodoList -Name $section -State $state -KnownId $sectionListIds[$section] -Prefer $Prefer
    }
    foreach ($s in $script:MainSections) { $sectionListIds[$s] = $state.Lists[$s] }

    $counts = @{ created = 0; updated = 0; skipped = 0; pruned = 0 }

    # Build title map from existing To Do tasks to prevent creating duplicates
    # when TASKS.md tasks are missing their TodoId comment.
    # Stores a list per title so duplicates can be detected and pruned.
    $todoByTitle  = @{}  # title → List[ @{ Id; Task; ListId } ]
    $todoListById = @{}  # todoId → actual server listId (used for precise prune DELETEs)
    foreach ($section in $script:MainSections) {
        $existingListId = $state.Lists[$section]
        if (-not $existingListId) { continue }
        foreach ($todoTask in (Get-AllTodoTasks -ListId $existingListId)) {
            if (-not $todoByTitle.ContainsKey($todoTask.title)) {
                $todoByTitle[$todoTask.title] = [System.Collections.Generic.List[hashtable]]::new()
            }
            $todoByTitle[$todoTask.title].Add(@{ Id = $todoTask.id; Task = $todoTask; ListId = $existingListId })
            $todoListById[$todoTask.id] = $existingListId
        }
    }

    # Pre-compute orderHint for each task based on its position within its section
    $sectionCounters = @{}
    $taskOrderHints  = @{}  # "Section|Title" → orderHint string
    foreach ($task in ($tasks | Where-Object { $_.Section -in $script:MainSections })) {
        if (-not $sectionCounters.ContainsKey($task.Section)) { $sectionCounters[$task.Section] = 0 }
        $sectionCounters[$task.Section]++
        $taskOrderHints["$($task.Section)|$($task.Title)"] = $sectionCounters[$task.Section].ToString('D6')
    }

    foreach ($task in ($tasks | Where-Object { $_.Section -in $script:MainSections })) {
        $listId     = $state.Lists[$task.Section]
        if (-not $listId) { $counts.skipped++; continue }

        $body       = ConvertTo-TodoBody $task.Fields
        $status     = ConvertTo-TodoStatus -Section $task.Section -Completed $task.Completed
        $importance = ConvertTo-TaskImportance -Task $task
        $hash       = Get-TaskContentHash -Task $task
        $orderHint  = $taskOrderHints["$($task.Section)|$($task.Title)"]
        $stateEntry = if ($task.TodoId) { $state.Tasks[$task.TodoId] } else { $null }

        if (-not $task.TodoId) {
            $matchList = $todoByTitle[$task.Title]
            if ($matchList -and $matchList.Count -gt 0) {
                $match = $matchList[0]
                # Link by title match instead of creating a duplicate
                $task.TodoId       = $match.Id
                $task.LastModified = $match.Task.lastModifiedDateTime
                $stateEntry        = $state.Tasks[$match.Id]
                Write-Verbose "Linked '$($task.Title)' to existing To Do task by title match"
            }
        }

        if (-not $task.TodoId) {
            Push-TaskToTodo -Task $task -ListId $listId -State $state -OrderHint $orderHint
            $counts.created++
        }
        elseif (-not $stateEntry -or $stateEntry.ContentHash -ne $hash -or $stateEntry.Status -ne $status -or $stateEntry.OrderHint -ne $orderHint) {
            $updateSplat = @{
                ListId     = $listId
                TaskId     = $task.TodoId
                Title      = $task.Title
                Status     = $status
                Importance = $importance
                OrderHint  = $orderHint
            }
            if ($body) { $updateSplat['Body'] = $body }
            $apiSplat = Get-ApiNativeFieldSplat -Task $task
            foreach ($k in $apiSplat.Keys) { $updateSplat[$k] = $apiSplat[$k] }
            if ($stateEntry -and -not $task.Fields['Remind']) { $updateSplat['ClearReminder']   = $true }
            if ($stateEntry -and -not $task.Fields['Repeat']) { $updateSplat['ClearRecurrence'] = $true }
            try {
                $result = Update-MgTodoTask @updateSplat
            }
            catch [System.Management.Automation.ItemNotFoundException] {
                Write-Verbose "Task '$($task.Title)' no longer exists in To Do — clearing stale ID"
                $state.Tasks.Remove($task.TodoId)
                $task.TodoId = $null
                $result = $null
            }
            if ($result) {
                $task.LastModified         = $result.lastModifiedDateTime
                $state.Tasks[$task.TodoId] = @{
                    ListName    = $task.Section
                    ContentHash = $hash
                    Status      = $status
                    Modified    = $result.lastModifiedDateTime
                    OrderHint   = $orderHint
                }
                $counts.updated++
                Write-Verbose "Updated '$($task.Title)'"
            }
        }
        else {
            $counts.skipped++
        }

    }

    if ($Prune) {
        $fileIds = [System.Collections.Generic.HashSet[string]]::new()
        foreach ($t in $tasks) { if ($t.TodoId) { $null = $fileIds.Add($t.TodoId) } }
        foreach ($todoId in @($state.Tasks.Keys)) {
            if ($fileIds.Contains($todoId)) { continue }
            $entry  = $state.Tasks[$todoId]
            $listId = $state.Lists[$entry.ListName]
            if ($listId -and $PSCmdlet.ShouldProcess($todoId, 'Delete To Do task (Prune)')) {
                try {
                    $pruneUri = "https://graph.microsoft.com/v1.0/me/todo/lists/$([Uri]::EscapeDataString($listId))/tasks/$([Uri]::EscapeDataString($todoId))"
                    Invoke-MgGraphRequest -Method DELETE -Uri $pruneUri | Out-Null
                    $state.Tasks.Remove($todoId)
                    $counts.pruned++
                    Write-Verbose "Pruned To Do task '$todoId'"
                }
                catch {
                    $statusCode = $null
                    if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode }
                    if ($statusCode -eq 404) {
                        $state.Tasks.Remove($todoId)
                        Write-Verbose "Task '$todoId' already gone from To Do — removed from state"
                    }
                    else { Write-Warning "Could not prune task '$todoId': $($_.Exception.Message)" }
                }
            }
        }

        # Deduplicate To Do tasks by title — keep the one linked to a file task, delete the rest
        foreach ($title in @($todoByTitle.Keys)) {
            $entries = $todoByTitle[$title]
            if ($entries.Count -le 1) { continue }
            $keepId  = ($tasks | Where-Object { $_.Title -eq $title -and $_.TodoId } | Select-Object -First 1).TodoId
            foreach ($entry in $entries) {
                if ($entry.Id -eq $keepId) { continue }
                if ($PSCmdlet.ShouldProcess("$title ($($entry.Id))", 'Delete duplicate To Do task (Prune)')) {
                    try {
                        $pruneUri = "https://graph.microsoft.com/v1.0/me/todo/lists/$([Uri]::EscapeDataString($entry.ListId))/tasks/$([Uri]::EscapeDataString($entry.Id))"
                        Invoke-MgGraphRequest -Method DELETE -Uri $pruneUri | Out-Null
                        $state.Tasks.Remove($entry.Id)
                        $counts.pruned++
                        Write-Verbose "Pruned duplicate To Do task '$title' ($($entry.Id))"
                    }
                    catch { Write-Warning "Could not prune duplicate task '$title': $($_.Exception.Message)" }
                }
            }
        }

        # Remove completed tasks from TASKS.md and delete from To Do
        $completedToRemove = @($tasks | Where-Object { $_.Completed })
        foreach ($task in $completedToRemove) {
            if ($PSCmdlet.ShouldProcess($task.Title, 'Remove completed task from TASKS.md and To Do (Prune)')) {
                $canRemove = $true
                if ($task.TodoId) {
                    $taskListId = $todoListById[$task.TodoId]
                    if ($null -eq $taskListId) { $taskListId = $state.Lists[$task.Section] }
                    if ($taskListId) {
                        try {
                            $deleteUri = "https://graph.microsoft.com/v1.0/me/todo/lists/$([Uri]::EscapeDataString($taskListId))/tasks/$([Uri]::EscapeDataString($task.TodoId))"
                            Invoke-MgGraphRequest -Method DELETE -Uri $deleteUri | Out-Null
                            Write-Verbose "Deleted completed To Do task '$($task.Title)'"
                        }
                        catch {
                            $statusCode = $null
                            if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode }
                            if ($statusCode -ne 404) {
                                Write-Warning "Could not delete completed task '$($task.Title)' from To Do: $($_.Exception.Message)"
                                $canRemove = $false
                            }
                        }
                    }
                    else { Write-Warning "Cannot delete To Do task for '$($task.Title)' — list ID not found in state. Removing from local state only." }
                    if ($canRemove) { $state.Tasks.Remove($task.TodoId) }
                }
                if ($canRemove) {
                    $null = $tasks.Remove($task)
                    $counts.pruned++
                    Write-Verbose "Pruned completed task '$($task.Title)'"
                }
            }
        }
    }

    Write-TasksFile -Path $TasksFile -Tasks $tasks -SectionListIds $sectionListIds
    $state.LastSyncTime = Get-Date
    Save-SyncState -State $state

    $pruneNote = if ($Prune) { ", $($counts.pruned) pruned" } else { '' }
    Write-Host "Push complete: $($counts.created) created, $($counts.updated) updated, $($counts.skipped) unchanged$pruneNote." -ForegroundColor Green
    return
}

# ── Main: -Pull ───────────────────────────────────────────────────────────────

if ($Pull) {
    Write-Host 'Pull: To Do → file...' -ForegroundColor Cyan
    Connect-MgGraphToken -Quiet

    $tasks = [System.Collections.Generic.List[PSCustomObject]]::new()
    if (Test-Path $TasksFile) {
        foreach ($t in (Read-TasksFile -Path $TasksFile)) { $tasks.Add($t) }
    }

    $state    = Get-SyncState
    $taskById    = @{}
    $taskByTitle = @{}  # title → unlinked file task (no TodoId)
    foreach ($t in $tasks) {
        if ($t.TodoId) { $taskById[$t.TodoId] = $t }
        elseif (-not $taskByTitle.ContainsKey($t.Title)) { $taskByTitle[$t.Title] = $t }
    }

    $sectionListIds = Read-SectionListIds -Path $TasksFile
    foreach ($section in $script:MainSections) {
        $null = Resolve-TodoList -Name $section -State $state -KnownId $sectionListIds[$section] -Prefer $Prefer
    }
    foreach ($s in $script:MainSections) { $sectionListIds[$s] = $state.Lists[$s] }

    $counts         = @{ updated = 0; added = 0; pruned = 0 }
    $seenIds        = [System.Collections.Generic.HashSet[string]]::new()
    $sectionApiOrder = @{}  # section → ordered list of todoIds from API response
    foreach ($s in $script:MainSections) {
        $sectionApiOrder[$s] = [System.Collections.Generic.List[string]]::new()
    }

    foreach ($section in $script:MainSections) {
        $listId = $state.Lists[$section]
        if (-not $listId) { continue }

        foreach ($todoTask in (Get-AllTodoTasks -ListId $listId)) {
            $null      = $seenIds.Add($todoTask.id)
            $sectionApiOrder[$section].Add($todoTask.id)
            $plainBody = Get-PlainTextBody $todoTask.body

            if ($taskById.ContainsKey($todoTask.id)) {
                $fileTask              = $taskById[$todoTask.id]
                $fileTask.Title        = $todoTask.title
                $fileTask.Completed    = $todoTask.status -eq 'completed'
                $fileTask.LastModified = $todoTask.lastModifiedDateTime
                $fileTask.Fields       = ConvertFrom-TodoBody $plainBody
                Set-TaskFromTodoResponse -Task $fileTask -TodoTask $todoTask
                $counts.updated++
            }
            elseif ($taskByTitle.ContainsKey($todoTask.title)) {
                # Link unlinked file task by title match instead of adding a duplicate
                $fileTask              = $taskByTitle[$todoTask.title]
                $fileTask.TodoId       = $todoTask.id
                $fileTask.Title        = $todoTask.title
                $fileTask.Completed    = $todoTask.status -eq 'completed'
                $fileTask.LastModified = $todoTask.lastModifiedDateTime
                $fileTask.Fields       = ConvertFrom-TodoBody $plainBody
                Set-TaskFromTodoResponse -Task $fileTask -TodoTask $todoTask
                $taskById[$todoTask.id] = $fileTask
                $counts.updated++
                Write-Verbose "Linked '$($todoTask.title)' to existing file task by title match"
            }
            else {
                $targetSection = $section
                $newTask = [PSCustomObject]@{
                    Section      = $targetSection
                    Title        = $todoTask.title
                    Completed    = $todoTask.status -eq 'completed'
                    Importance   = 'normal'
                    Fields       = ConvertFrom-TodoBody $plainBody
                    TodoId       = $todoTask.id
                    LastModified = $todoTask.lastModifiedDateTime
                }
                Set-TaskFromTodoResponse -Task $newTask -TodoTask $todoTask
                $tasks.Add($newTask)
                $taskById[$todoTask.id] = $newTask
                $counts.added++
                Write-Verbose "Added from To Do: '$($todoTask.title)'"
            }

            $state.Tasks[$todoTask.id] = @{
                ListName    = $section
                ContentHash = Get-TodoTaskContentHash -TodoTask $todoTask
                Status      = $todoTask.status
                Modified    = $todoTask.lastModifiedDateTime
            }
        }
    }

    # Reorder $tasks within each section to match the API response order
    $reordered = [System.Collections.Generic.List[PSCustomObject]]::new()
    foreach ($section in $script:MainSections) {
        $apiIds    = $sectionApiOrder[$section]
        $apiIdSet  = [System.Collections.Generic.HashSet[string]]::new($apiIds)
        foreach ($todoId in $apiIds) {
            $t = $taskById[$todoId]
            if ($t -and $t.Section -eq $section) {
                $reordered.Add($t)
            }
            elseif ($t) {
                Write-Warning "Task '$($t.Title)' is in To Do list '$section' but file section is '$($t.Section)'. Update the section in TASKS.md manually to resolve."
            }
        }
        # File tasks in this section with no API counterpart (keep in original relative order)
        foreach ($t in $tasks) {
            if ($t.Section -eq $section -and (-not $t.TodoId -or -not $apiIdSet.Contains($t.TodoId))) {
                $reordered.Add($t)
            }
        }
    }
    foreach ($t in $tasks) { if ($t.Section -eq 'Done') { $reordered.Add($t) } }
    $tasks = $reordered

    if ($Prune) {
        $toRemove = @($tasks | Where-Object { $_.TodoId -and -not $seenIds.Contains($_.TodoId) })
        foreach ($task in $toRemove) {
            if ($PSCmdlet.ShouldProcess($task.Title, 'Remove from TASKS.md (Prune)')) {
                $null = $tasks.Remove($task)
                if ($task.TodoId) { $state.Tasks.Remove($task.TodoId) }
                $counts.pruned++
                Write-Verbose "Pruned file task '$($task.Title)'"
            }
        }

        # Deduplicate file tasks by title — keep the one with a TodoId, remove the rest
        $titleGroups = $tasks | Group-Object -Property Title | Where-Object { $_.Count -gt 1 }
        foreach ($group in $titleGroups) {
            $keep        = $group.Group | Where-Object { $_.TodoId } | Select-Object -First 1
            if (-not $keep) { $keep = $group.Group | Select-Object -First 1 }
            $dupesToRemove = $group.Group | Where-Object { $_ -ne $keep }
            foreach ($task in $dupesToRemove) {
                if ($PSCmdlet.ShouldProcess($task.Title, 'Remove duplicate from TASKS.md (Prune)')) {
                    $null = $tasks.Remove($task)
                    if ($task.TodoId) { $state.Tasks.Remove($task.TodoId) }
                    $counts.pruned++
                    Write-Verbose "Pruned duplicate file task '$($task.Title)'"
                }
            }
        }

        # Remove completed tasks from TASKS.md
        $completedToRemove = @($tasks | Where-Object { $_.Completed })
        foreach ($task in $completedToRemove) {
            if ($PSCmdlet.ShouldProcess($task.Title, 'Remove completed task from TASKS.md (Prune)')) {
                $null = $tasks.Remove($task)
                if ($task.TodoId) { $state.Tasks.Remove($task.TodoId) }
                $counts.pruned++
                Write-Verbose "Pruned completed task '$($task.Title)'"
            }
        }
    }

    Write-TasksFile -Path $TasksFile -Tasks $tasks -SectionListIds $sectionListIds
    $state.LastSyncTime = Get-Date
    Save-SyncState -State $state

    $pruneNote = if ($Prune) { ", $($counts.pruned) pruned" } else { '' }
    Write-Host "Pull complete: $($counts.updated) updated, $($counts.added) added$pruneNote." -ForegroundColor Green
    return
}

# ── Main: Bidirectional sync ──────────────────────────────────────────────────

Write-Host 'Sync: bidirectional...' -ForegroundColor Cyan
Connect-MgGraphToken -Quiet

$tasks = [System.Collections.Generic.List[PSCustomObject]]::new()
if (Test-Path $TasksFile) {
    foreach ($t in (Read-TasksFile -Path $TasksFile)) { $tasks.Add($t) }
}

$state          = Get-SyncState
$sectionListIds = Read-SectionListIds -Path $TasksFile

foreach ($section in $script:MainSections) {
    $null = Resolve-TodoList -Name $section -State $state -KnownId $sectionListIds[$section] -Prefer $Prefer
}
foreach ($s in $script:MainSections) { $sectionListIds[$s] = $state.Lists[$s] }

# Index all To Do tasks across ALL lists.
# Tracked lists (the three main sections) map by their exact section name.
# Non-tracked lists map to 'My Actions' so their tasks surface in the file.
# Wellknown system lists (flaggedEmails) are skipped entirely.
# $todoEntry.ListId always carries the actual origin list, so updates go to the right place.
$todoTaskMap  = @{}  # todoId → @{ Task; ListName; ListId }
$todoByTitle  = @{}  # title  → todoId (for unlinked title-match fallback)
$todoListById = @{}  # todoId → actual server listId (used for precise prune DELETEs)

# Build a reverse map from list ID → section name for the three tracked lists
$listIdToSection = @{}
foreach ($s in $script:MainSections) {
    $lid = $state.Lists[$s]
    if ($lid) { $listIdToSection[$lid] = $s }
}

foreach ($list in (Get-MgTodoList -All)) {
    $section = $listIdToSection[$list.id]
    if (-not $section -and $list.wellknownListName -ne 'flaggedEmails') {
        # Non-tracked list — surface tasks under 'My Actions'
        $section = 'My Actions'
    }
    foreach ($todoTask in (Get-AllTodoTasks -ListId $list.id)) {
        if ($section) {
            $todoTaskMap[$todoTask.id] = @{ Task = $todoTask; ListName = $section; ListId = $list.id }
        }
        $todoListById[$todoTask.id] = $list.id
        if (-not $todoByTitle.ContainsKey($todoTask.title)) {
            $todoByTitle[$todoTask.title] = $todoTask.id
        }
    }
}

# Index file tasks
$fileTaskById    = @{}  # todoId → fileTask  (tasks that already have a To Do ID)
$fileTaskByTitle = @{}  # title  → fileTask  (unlinked tasks in main sections)

foreach ($t in $tasks) {
    if ($t.TodoId) {
        $fileTaskById[$t.TodoId] = $t
    }
    elseif ($script:MainSections -contains $t.Section) {
        if (-not $fileTaskByTitle.ContainsKey($t.Title)) { $fileTaskByTitle[$t.Title] = $t }
    }
}

$counts = @{ created = 0; updated = 0; completed = 0; skipped = 0; added = 0; pruned = 0; conflicted = 0 }

# ── Correlated tasks: file has a TodoId matching a To Do task ─────────────────

foreach ($todoId in @($fileTaskById.Keys)) {
    $fileTask = $fileTaskById[$todoId]

    if (-not $todoTaskMap.ContainsKey($todoId)) {
        # Stale ID — task may have been moved between lists (To Do delete+recreate gives a new ID).
        # Try matching by title to re-link automatically.
        Write-Verbose "─── STALE ID: '$($fileTask.Title)' (id='$todoId') not found in any To Do list — trying title match"
        $matchedId = $todoByTitle[$fileTask.Title]
        if ($matchedId -and $todoTaskMap.ContainsKey($matchedId)) {
            $matchedEntry = $todoTaskMap[$matchedId]
            $matchedTodo  = $matchedEntry.Task
            Write-Verbose "Re-linking '$($fileTask.Title)': moved '$($fileTask.Section)' → '$($matchedEntry.ListName)'"
            $fileTask.TodoId       = $matchedId
            $fileTask.Section      = $matchedEntry.ListName
            $fileTask.Title        = $matchedTodo.title
            $fileTask.Completed    = $matchedTodo.status -eq 'completed'
            $fileTask.LastModified = $matchedTodo.lastModifiedDateTime
            $fileTask.Fields       = ConvertFrom-TodoBody (Get-PlainTextBody $matchedTodo.body)
            Set-TaskFromTodoResponse -Task $fileTask -TodoTask $matchedTodo
            $state.Tasks.Remove($todoId)
            $state.Tasks[$matchedId] = @{
                ListName    = $matchedEntry.ListName
                ContentHash = Get-TaskContentHash -Task $fileTask
                Status      = $matchedTodo.status
                Modified    = $matchedTodo.lastModifiedDateTime
            }
            $todoTaskMap.Remove($matchedId)
            $counts.updated++
            continue
        }
        Write-Verbose "Task '$($fileTask.Title)' has stale TodoId '$todoId' — no matching To Do task."
        continue
    }

    $todoEntry  = $todoTaskMap[$todoId]
    $todoTask   = $todoEntry.Task
    $stateEntry = $state.Tasks[$todoId]

    $plainBody     = Get-PlainTextBody $todoTask.body
    $body          = ConvertTo-TodoBody $fileTask.Fields
    $status        = ConvertTo-TodoStatus -Section $fileTask.Section -Completed $fileTask.Completed
    $hash          = Get-TaskContentHash -Task $fileTask
    $wasCompleted  = $fileTask.Completed

    $fileChanged = -not $stateEntry -or $stateEntry.ContentHash -ne $hash -or $stateEntry.Status -ne $status
    $todoChanged = $true
    if ($stateEntry -and $stateEntry.Modified -and $todoTask.lastModifiedDateTime) {
        $todoChanged = [datetime]::Parse($todoTask.lastModifiedDateTime) -gt [datetime]::Parse($stateEntry.Modified)
    }
    $listChanged       = $todoEntry.ListName -ne $fileTask.Section
    $todoOrListChanged = $todoChanged -or $listChanged

    Write-Verbose "─── '$($fileTask.Title)'"
    Write-Verbose "    File:    Section='$($fileTask.Section)' Completed=$($fileTask.Completed)"
    Write-Verbose "    To Do:   ListName='$($todoEntry.ListName)' Status='$($todoTask.status)' lastModified='$($todoTask.lastModifiedDateTime)'"
    if ($stateEntry) {
        $stateHashSnip = if ($stateEntry.ContentHash -and $stateEntry.ContentHash.Length -ge 12) { "$($stateEntry.ContentHash.Substring(0,12))..." } else { "$($stateEntry.ContentHash)" }
        $currHashSnip  = if ($hash -and $hash.Length -ge 12) { "$($hash.Substring(0,12))..." } else { "$hash" }
        Write-Verbose "    State:   ListName='$($stateEntry.ListName)' Status='$($stateEntry.Status)' Modified='$($stateEntry.Modified)' Hash='$stateHashSnip'"
        Write-Verbose "    Computed:Hash='$currHashSnip' Status='$status'"
        Write-Verbose "    Changes: fileChanged=$fileChanged (hashMatch=$($stateEntry.ContentHash -eq $hash)) todoChanged=$todoChanged listChanged=$listChanged → winner will be determined"
    } else {
        $currHashSnip = if ($hash -and $hash.Length -ge 12) { "$($hash.Substring(0,12))..." } else { "$hash" }
        Write-Verbose "    State:   <no entry>"
        Write-Verbose "    Computed:Hash='$currHashSnip' Status='$status'"
        Write-Verbose "    Changes: fileChanged=$fileChanged todoChanged=$todoChanged listChanged=$listChanged"
    }

    $winner = if (-not $fileChanged -and -not $todoOrListChanged) {
        'NoChange'
    }
    elseif ($fileChanged -and $todoOrListChanged) {
        $counts.conflicted++
        Resolve-Conflict -FileTask $fileTask -TodoTask $todoTask -StateEntry $stateEntry -Prefer $Prefer
    }
    elseif ($fileChanged) {
        'File'
    }
    else {
        'ToDo'
    }

    Write-Verbose "    Winner:  $winner"

    switch ($winner) {
        'File' {
            $importance  = ConvertTo-TaskImportance -Task $fileTask
            $updateSplat = @{
                ListId     = $todoEntry.ListId
                TaskId     = $todoId
                Title      = $fileTask.Title
                Status     = $status
                Importance = $importance
            }
            if ($body) { $updateSplat['Body'] = $body }
            $apiSplat = Get-ApiNativeFieldSplat -Task $fileTask
            foreach ($k in $apiSplat.Keys) { $updateSplat[$k] = $apiSplat[$k] }
            if ($stateEntry -and -not $fileTask.Fields['Remind']) { $updateSplat['ClearReminder']   = $true }
            if ($stateEntry -and -not $fileTask.Fields['Repeat']) { $updateSplat['ClearRecurrence'] = $true }
            try {
                $result = Update-MgTodoTask @updateSplat
            }
            catch [System.Management.Automation.ItemNotFoundException] {
                Write-Verbose "Task '$($fileTask.Title)' no longer exists in To Do — clearing stale ID"
                $state.Tasks.Remove($todoId)
                $fileTask.TodoId = $null
                $result = $null
            }
            if ($result) {
                $fileTask.LastModified = $result.lastModifiedDateTime
                $state.Tasks[$todoId]  = @{
                    ListName    = $fileTask.Section
                    ContentHash = $hash
                    Status      = $status
                    Modified    = $result.lastModifiedDateTime
                }
                $counts.updated++
                Write-Verbose "Updated To Do from file: '$($fileTask.Title)'"
            }
        }
        'ToDo' {
            $fileTask.Section      = $todoEntry.ListName
            $fileTask.Title        = $todoTask.title
            $fileTask.Completed    = $todoTask.status -eq 'completed'
            $fileTask.LastModified = $todoTask.lastModifiedDateTime
            $fileTask.Fields       = ConvertFrom-TodoBody $plainBody
            Set-TaskFromTodoResponse -Task $fileTask -TodoTask $todoTask
            $newHash               = Get-TaskContentHash -Task $fileTask
            $state.Tasks[$todoId]  = @{
                ListName    = $fileTask.Section
                ContentHash = $newHash
                Status      = $todoTask.status
                Modified    = $todoTask.lastModifiedDateTime
            }
            $counts.updated++
            Write-Verbose "Updated file from To Do: '$($fileTask.Title)'"
        }
        default { $counts.skipped++ }
    }

    if ($fileTask.Completed -and -not $wasCompleted) { $counts.completed++ }

    $todoTaskMap.Remove($todoId)
}

# ── Unlinked file tasks: title-match first, then create new in To Do ──────────

foreach ($title in @($fileTaskByTitle.Keys)) {
    $fileTask = $fileTaskByTitle[$title]
    $listId   = $state.Lists[$fileTask.Section]
    if (-not $listId) { continue }

    $matchedId = $todoByTitle[$title]
    if ($matchedId -and $todoTaskMap.ContainsKey($matchedId)) {
        # Link by title match without creating a duplicate
        $matchedTodo           = $todoTaskMap[$matchedId].Task
        $fileTask.TodoId       = $matchedId
        $fileTask.LastModified = $matchedTodo.lastModifiedDateTime

        # Propagate completed status from To Do
        if ($matchedTodo.status -eq 'completed') { $fileTask.Completed = $true }
        Set-TaskFromTodoResponse -Task $fileTask -TodoTask $matchedTodo

        $hash                  = Get-TaskContentHash -Task $fileTask
        $state.Tasks[$matchedId] = @{
            ListName    = $fileTask.Section
            ContentHash = $hash
            Status      = $matchedTodo.status
            Modified    = $matchedTodo.lastModifiedDateTime
        }
        $todoTaskMap.Remove($matchedId)
        Write-Verbose "Linked '$title' to existing To Do task by title match."
        $counts.skipped++
    }
    else {
        Push-TaskToTodo -Task $fileTask -ListId $listId -State $state
        $counts.created++
    }
}

# ── Remaining To Do tasks not in file: add to file ───────────────────────────

foreach ($todoId in @($todoTaskMap.Keys)) {
    $todoEntry = $todoTaskMap[$todoId]
    $todoTask  = $todoEntry.Task

    $plainBody = Get-PlainTextBody $todoTask.body
    $newTask   = [PSCustomObject]@{
        Section      = $todoEntry.ListName
        Title        = $todoTask.title
        Completed    = $todoTask.status -eq 'completed'
        Importance   = 'normal'
        Fields       = ConvertFrom-TodoBody $plainBody
        TodoId       = $todoTask.id
        LastModified = $todoTask.lastModifiedDateTime
    }
    Set-TaskFromTodoResponse -Task $newTask -TodoTask $todoTask
    $tasks.Add($newTask)

    $hash = Get-TodoTaskContentHash -TodoTask $todoTask
    $state.Tasks[$todoTask.id] = @{
        ListName    = $todoEntry.ListName
        ContentHash = $hash
        Status      = $todoTask.status
        Modified    = $todoTask.lastModifiedDateTime
    }
    $counts.added++
    Write-Verbose "Added from To Do: '$($todoTask.title)'"
}

if ($Prune) {
    $completedToRemove = @($tasks | Where-Object { $_.Completed })
    foreach ($task in $completedToRemove) {
        if ($PSCmdlet.ShouldProcess($task.Title, 'Remove completed task from TASKS.md and To Do (Prune)')) {
            $canRemove = $true
            if ($task.TodoId) {
                $taskListId = $todoListById[$task.TodoId]
                if ($null -eq $taskListId) { $taskListId = $state.Lists[$task.Section] }
                if ($taskListId) {
                    try {
                        $deleteUri = "https://graph.microsoft.com/v1.0/me/todo/lists/$([Uri]::EscapeDataString($taskListId))/tasks/$([Uri]::EscapeDataString($task.TodoId))"
                        Invoke-MgGraphRequest -Method DELETE -Uri $deleteUri | Out-Null
                        Write-Verbose "Deleted completed To Do task '$($task.Title)'"
                    }
                    catch {
                        $statusCode = $null
                        if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode }
                        if ($statusCode -ne 404) {
                            Write-Warning "Could not delete completed task '$($task.Title)' from To Do: $($_.Exception.Message)"
                            $canRemove = $false
                        }
                    }
                }
                else { Write-Warning "Cannot delete To Do task for '$($task.Title)' — list ID not found in state. Removing from local state only." }
                if ($canRemove) { $state.Tasks.Remove($task.TodoId) }
            }
            if ($canRemove) {
                $null = $tasks.Remove($task)
                $counts.pruned++
                Write-Verbose "Pruned completed task '$($task.Title)'"
            }
        }
    }
}

Write-TasksFile -Path $TasksFile -Tasks $tasks -SectionListIds $sectionListIds
$state.LastSyncTime = Get-Date
Save-SyncState -State $state

$conflictNote   = if ($counts.conflicted -gt 0) { " ($($counts.conflicted) conflicts resolved)" } else { '' }
$pruneNote      = if ($Prune) { ", $($counts.pruned) pruned" } else { '' }
$completedNote  = if ($counts.completed -gt 0) { ", $($counts.completed) completed" } else { '' }
Write-Host "Sync complete: $($counts.created) created, $($counts.updated) updated, $($counts.added) added from To Do, $($counts.skipped) unchanged$completedNote$pruneNote$conflictNote." -ForegroundColor Green

Show-ActiveTasks -Tasks $tasks
