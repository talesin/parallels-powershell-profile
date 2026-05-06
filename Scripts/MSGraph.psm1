# Reference https://learn.microsoft.com/en-us/graph/api/overview
# Required scopes: Mail.Read, Calendars.Read, User.Read.All, Chat.Read, OnlineMeetings.Read, Tasks.ReadWrite, Sites.Read.All, ChannelMessage.Read.All

#region Helpers

$script:MgTokenExpiry = $null
$script:MgTokenCachePath = Join-Path $env:TEMP 'msgraph-token.clixml'
$script:MgCurrentUserId = $null

function Get-MgJwtExpiry {
    <#
    .SYNOPSIS
    Parse the expiry datetime from a Microsoft Graph JWT access token.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Token
    )

    $payload = $Token.Split('.')[1]
    # Base64URL → standard Base64: replace URL-safe characters before decoding
    $base64 = $payload -replace '-', '+' -replace '_', '/'
    $padded = $base64.PadRight(($base64.Length + 3) -band -4, '=')
    $json = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($padded)) | ConvertFrom-Json
    return [DateTimeOffset]::FromUnixTimeSeconds($json.exp).LocalDateTime
}

function Connect-MgGraphToken {
    <#
    .SYNOPSIS
    Authenticate to Microsoft Graph using a manually-obtained access token.
    Caches the token (DPAPI-encrypted via Export-Clixml) for reuse until expiry.
    #>
    [CmdletBinding()]
    param(
        [switch]$Force,
        [switch]$Quiet
    )

    if (-not $Force -and $script:MgTokenExpiry -and (Get-Date) -lt $script:MgTokenExpiry) {
        $context = Get-MgContext -ErrorAction SilentlyContinue
        if ($context) {
            if (-not $Quiet) {
                Write-Host "Already connected as $($context.Account) (token expires $($script:MgTokenExpiry.ToString('HH:mm')))." -ForegroundColor Cyan
            }
            return
        }
    }

    if (-not $Force -and (Test-Path $script:MgTokenCachePath)) {
        $cache = Import-Clixml -Path $script:MgTokenCachePath
        $cachedExpiry = [datetime]::Parse($cache.expiry)
        if ((Get-Date) -lt $cachedExpiry) {
            try {
                Connect-MgGraph -AccessToken $cache.token -NoWelcome -ErrorAction Stop
                $script:MgTokenExpiry = $cachedExpiry
                if (-not $Quiet) {
                    Write-Host "Connected to Microsoft Graph from cache (token expires $($script:MgTokenExpiry.ToString('HH:mm')))." -ForegroundColor Cyan
                }
                return
            }
            catch {
                Write-Verbose "Cached token rejected by Graph API, re-authenticating..."
            }
        }
    }

    Start-Process "https://developer.microsoft.com/en-us/graph/graph-explorer"
    $token = Read-Host -Prompt "Paste access token from Graph Explorer"
    $script:MgTokenExpiry = Get-MgJwtExpiry -Token $token
    $secureToken = $token | ConvertTo-SecureString -AsPlainText -Force
    Connect-MgGraph -AccessToken $secureToken -NoWelcome
    [pscustomobject]@{ token = $secureToken; expiry = $script:MgTokenExpiry.ToString('o') } | Export-Clixml -Path $script:MgTokenCachePath
    if (-not $Quiet) {
        Write-Host "Connected to Microsoft Graph (token expires $($script:MgTokenExpiry.ToString('HH:mm')))." -ForegroundColor Green
    }
}

function Test-MgGraphTokenValid {
    <#
    .SYNOPSIS
    Non-interactively checks whether the cached Microsoft Graph token is still usable.

    .DESCRIPTION
    Reads the disk cache at $env:TEMP\msgraph-token.clixml and checks whether the stored
    token has at least MinutesRemaining minutes left before expiry. If the cache is present
    and not near-expired, attempts to connect to Graph with the cached SecureString.

    Returns $true if the connection succeeds, $false in all other cases (no cache, expired,
    or rejected by the API). Never prompts the user or opens a browser.

    On success, sets the in-memory $script:MgTokenExpiry so subsequent Connect-MgGraphToken
    -Quiet calls inside export scripts hit the fast Tier-1 path.

    .PARAMETER MinutesRemaining
    Minimum minutes that must remain on the token for it to be considered valid.
    Defaults to 10 to avoid starting an export run with a token about to expire.

    .EXAMPLE
    if (-not (Test-MgGraphTokenValid -MinutesRemaining 10)) {
        Write-Output 'Token expired — skipping export.'
        exit 0
    }
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [ValidateRange(0, 60)]
        [int]$MinutesRemaining = 10
    )

    if (-not (Test-Path $script:MgTokenCachePath)) {
        Write-Verbose 'Test-MgGraphTokenValid: no cache file found.'
        return $false
    }

    try {
        $cache = Import-Clixml -Path $script:MgTokenCachePath -ErrorAction Stop
        $cachedExpiry = [datetime]::Parse($cache.expiry)

        if ((Get-Date).AddMinutes($MinutesRemaining) -ge $cachedExpiry) {
            Write-Verbose "Test-MgGraphTokenValid: token expires at $($cachedExpiry.ToString('HH:mm')) — insufficient time remaining."
            return $false
        }

        Connect-MgGraph -AccessToken $cache.token -NoWelcome -ErrorAction Stop
        $script:MgTokenExpiry = $cachedExpiry
        Write-Verbose "Test-MgGraphTokenValid: connected (token expires $($cachedExpiry.ToString('HH:mm')))."
        return $true
    }
    catch {
        Write-Verbose "Test-MgGraphTokenValid: failed — $_"
        return $false
    }
}

function ConvertTo-QueryString {
    <#
    .SYNOPSIS
    Convert an ordered hashtable of query parameters into a URL-encoded query string.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [System.Collections.Specialized.OrderedDictionary]$Params
    )
    ($Params.GetEnumerator() | ForEach-Object {
        "$($_.Key)=$([Uri]::EscapeDataString($_.Value.ToString()))"
    }) -join '&'
}

function Invoke-MgGraphPaginatedRequest {
    <#
    .SYNOPSIS
    Execute a paginated Microsoft Graph GET request, collecting results into a list.
    Wraps Invoke-MgGraphRequest with error handling for common HTTP status codes.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Uri,

        [hashtable]$Headers = @{},

        [switch]$All,

        [scriptblock]$FilterScript
    )

    $results = [System.Collections.Generic.List[object]]::new()
    do {
        try {
            $response = Invoke-MgGraphRequest -Method GET -Uri $Uri -Headers $Headers -OutputType PSObject
        }
        catch {
            $statusCode = $null
            if ($_.Exception.Response)             { $statusCode = [int]$_.Exception.Response.StatusCode }
            elseif ($null -ne $_.Exception.ResponseStatusCode) { $statusCode = [int]$_.Exception.ResponseStatusCode }
            switch ($statusCode) {
                400     {
                    $detail = if ($_.ErrorDetails.Message) { " — $($_.ErrorDetails.Message)" } else { ' — malformed URL or unsupported query parameter.' }
                    Write-Warning "Graph API: 400 Bad Request$detail"
                }
                401     { Write-Warning "Graph API: 401 Unauthorized — run Connect-MgGraphToken -Force to re-authenticate." }
                403     { throw "Graph API: 403 Forbidden — access denied (private channel or missing scope)." }
                429     { Write-Warning "Graph API: 429 Too Many Requests — try again later." }
                default {
                    $errMsg = $_.Exception.Message
                    if (-not $errMsg) { $errMsg = $_.ErrorDetails.Message }
                    if (-not $errMsg) { $errMsg = $_.ToString() }
                    Write-Warning "Graph API request failed: $errMsg"
                }
            }
            return $results
        }
        foreach ($item in $response.value) {
            if ($FilterScript -and -not (& $FilterScript $item)) { continue }
            $results.Add($item)
        }
        $Uri = if ($All -and $response.'@odata.nextLink') { $response.'@odata.nextLink' } else { $null }
    } while ($Uri)

    $results
}

#endregion

#region Mail

function Search-MgMail {
    <#
    .SYNOPSIS
    Search the authenticated user's mailbox using KQL search terms and OData filters.
    #>
    [OutputType([PSObject])]
    [CmdletBinding(DefaultParameterSetName = 'BySearch')]
    param(
        [Parameter(ParameterSetName = 'BySearch')]
        [string]$Text,

        [Parameter(ParameterSetName = 'BySearch')]
        [string]$From,

        [Parameter(ParameterSetName = 'BySearch')]
        [string]$Subject,

        [Parameter(ParameterSetName = 'BySearch')]
        [string]$To,

        [Parameter(ParameterSetName = 'BySearch')]
        [switch]$HasAttachments,

        [Parameter(ParameterSetName = 'BySearch')]
        [datetime]$After,

        [Parameter(ParameterSetName = 'BySearch')]
        [datetime]$Before,

        [Parameter(ParameterSetName = 'BySearch')]
        [switch]$Unread,

        [Parameter(ParameterSetName = 'BySearch')]
        [switch]$Important,

        [Parameter(ParameterSetName = 'ByRawQuery', Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$SearchQuery,

        [Parameter(ParameterSetName = 'ByRawQuery')]
        [string]$Filter,

        [ValidateRange(1, 999)]
        [int]$Top = 25,

        [string[]]$Select = @('subject', 'from', 'receivedDateTime', 'bodyPreview', 'hasAttachments', 'importance', 'isRead', 'webLink'),

        [switch]$All
    )

    Connect-MgGraphToken -Quiet

    $queryParams = [ordered]@{ '$top' = $Top.ToString(); '$select' = $Select -join ',' }

    if ($PSCmdlet.ParameterSetName -eq 'BySearch') {
        $searchTerms = @()
        if ($Text)           { $searchTerms += $Text }
        if ($From)           { $searchTerms += "from:$From" }
        if ($Subject)        { $searchTerms += "subject:$Subject" }
        if ($To)             { $searchTerms += "to:$To" }
        if ($HasAttachments) { $searchTerms += 'hasAttachments:true' }

        $filterClauses = @()
        if ($After)     { $filterClauses += "receivedDateTime ge $($After.ToUniversalTime().ToString('o'))" }
        if ($Before)    { $filterClauses += "receivedDateTime lt $($Before.ToUniversalTime().ToString('o'))" }
        if ($Unread)    { $filterClauses += 'isRead eq false' }
        if ($Important) { $filterClauses += "importance eq 'high'" }

        if (-not $searchTerms -and -not $filterClauses) {
            $PSCmdlet.ThrowTerminatingError(
                [System.Management.Automation.ErrorRecord]::new(
                    [System.Exception]::new("At least one search or filter parameter is required."),
                    'NoSearchCriteria',
                    [System.Management.Automation.ErrorCategory]::InvalidArgument,
                    $null
                )
            )
        }

        # Graph API does not support $search + $filter together on /me/messages.
        # When search terms are present, convert date/flag filters to KQL and merge into $search.
        if ($searchTerms -and $filterClauses) {
            if ($After)     { $searchTerms += "received>=$($After.ToString('yyyy-MM-dd'))" }
            if ($Before)    { $searchTerms += "received<$($Before.ToString('yyyy-MM-dd'))" }
            if ($Unread)    { $searchTerms += 'isread:false' }
            if ($Important) { $searchTerms += 'importance:high' }
            $filterClauses = @()
        }

        if ($searchTerms)    { $queryParams['$search']  = '"' + ($searchTerms -join ' ') + '"' }
        if ($filterClauses)  { $queryParams['$filter']  = $filterClauses -join ' and ' }
        if (-not $searchTerms) { $queryParams['$orderby'] = 'receivedDateTime desc' }
    }
    else {
        $queryParams['$search'] = '"' + $SearchQuery + '"'
        if ($Filter) { $queryParams['$filter'] = $Filter }
    }

    $uri = "https://graph.microsoft.com/v1.0/me/messages?$(ConvertTo-QueryString $queryParams)"
    Invoke-MgGraphPaginatedRequest -Uri $uri -All:$All
}

function Get-MgMailMessage {
    <#
    .SYNOPSIS
    Retrieve a single mail message by its ID, including the full body.
    #>
    [OutputType([PSObject])]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [string]$Id,

        [string[]]$Select = @(
            'subject', 'from', 'toRecipients', 'ccRecipients',
            'receivedDateTime', 'body', 'hasAttachments',
            'importance', 'isRead', 'webLink'
        ),

        [ValidateSet('html', 'text')]
        [string]$BodyType
    )

    Connect-MgGraphToken -Quiet

    $queryParams = [ordered]@{ '$select' = $Select -join ',' }
    $uri = "https://graph.microsoft.com/v1.0/me/messages/$([Uri]::EscapeDataString($Id))?$(ConvertTo-QueryString $queryParams)"

    $reqParams = @{
        Method     = 'GET'
        Uri        = $uri
        OutputType = 'PSObject'
    }
    if ($BodyType) {
        $reqParams['Headers'] = @{ Prefer = "outlook.body-content-type=""$BodyType""" }
    }

    try {
        Invoke-MgGraphRequest @reqParams
    }
    catch {
        $statusCode = $null
        if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode }
        switch ($statusCode) {
            401     { Write-Warning "Graph API: 401 Unauthorized — run Connect-MgGraphToken -Force to re-authenticate." }
            403     { Write-Warning "Graph API: 403 Forbidden — ensure the required scopes are granted." }
            404     { Write-Warning "Graph API: 404 Not Found — message '$Id' does not exist or is not accessible." }
            429     { Write-Warning "Graph API: 429 Too Many Requests — try again later." }
            default { Write-Warning "Graph API request failed: $($_.Exception.Message)" }
        }
    }
}

#endregion

#region Calendar

function Search-MgCalendarEvent {
    <#
    .SYNOPSIS
    Search the authenticated user's calendar by date range, subject, or OData filter.
    #>
    [OutputType([PSObject])]
    [CmdletBinding(DefaultParameterSetName = 'ByDateRange')]
    param(
        [Parameter(ParameterSetName = 'ByDateRange')]
        [datetime]$StartDate,

        [Parameter(ParameterSetName = 'ByDateRange')]
        [datetime]$EndDate,

        [Parameter(ParameterSetName = 'Today', Mandatory)]
        [switch]$Today,

        [Parameter(ParameterSetName = 'ThisWeek', Mandatory)]
        [switch]$ThisWeek,

        [Parameter(ParameterSetName = 'ByFilter', Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Filter,

        # Subject filter applies to date-range-based sets (ByDateRange, Today, ThisWeek)
        [Parameter(ParameterSetName = 'ByDateRange')]
        [Parameter(ParameterSetName = 'Today')]
        [Parameter(ParameterSetName = 'ThisWeek')]
        [string]$Subject,

        [ValidateRange(1, 999)]
        [int]$Top = 50,

        [string[]]$Select = @('id', 'subject', 'start', 'end', 'location', 'organizer', 'isAllDay', 'isCancelled', 'showAs', 'webLink', 'isOnlineMeeting', 'onlineMeeting'),

        [switch]$Detailed,

        [switch]$All,

        [string]$OrderBy = 'start/dateTime'
    )

    Connect-MgGraphToken -Quiet

    if ($Detailed) {
        $selectList = [System.Collections.Generic.List[string]]::new($Select)
        $selectList.AddRange([string[]]@('attendees', 'bodyPreview', 'responseStatus', 'recurrence'))
        $Select = $selectList.ToArray()
    }

    $now = Get-Date
    switch ($PSCmdlet.ParameterSetName) {
        'Today' {
            $StartDate = $now.Date
            $EndDate   = $now.Date.AddDays(1)
        }
        'ThisWeek' {
            $daysToMonday = [int]$now.DayOfWeek - 1
            if ($daysToMonday -lt 0) { $daysToMonday = 6 }
            $StartDate = $now.Date.AddDays(-$daysToMonday)
            $EndDate   = $StartDate.AddDays(7)
        }
        'ByDateRange' {
            if (-not $PSBoundParameters.ContainsKey('StartDate')) { $StartDate = $now.Date }
            if (-not $PSBoundParameters.ContainsKey('EndDate'))   { $EndDate = $StartDate.AddDays(7) }
        }
    }

    if ($PSCmdlet.ParameterSetName -ne 'ByFilter') {
        $queryParams = [ordered]@{
            'startDateTime' = $StartDate.ToUniversalTime().ToString('o')
            'endDateTime'   = $EndDate.ToUniversalTime().ToString('o')
            '$top'          = $Top.ToString()
            '$select'       = $Select -join ','
            '$orderby'      = $OrderBy
        }
        if ($Subject) {
            $queryParams['$filter'] = "contains(subject, '$($Subject -replace "'", "''")' )"
        }
        $uri = "https://graph.microsoft.com/v1.0/me/calendarView?$(ConvertTo-QueryString $queryParams)"
    }
    else {
        $queryParams = [ordered]@{
            '$filter'  = $Filter
            '$top'     = $Top.ToString()
            '$select'  = $Select -join ','
            '$orderby' = $OrderBy
        }
        $uri = "https://graph.microsoft.com/v1.0/me/events?$(ConvertTo-QueryString $queryParams)"
    }

    Invoke-MgGraphPaginatedRequest -Uri $uri -All:$All
}

function Get-MgCalendarEvent {
    <#
    .SYNOPSIS
    Retrieve a single calendar event by its ID.
    #>
    [OutputType([PSObject])]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [string]$Id,

        [string[]]$Select = @(
            'subject', 'start', 'end', 'location', 'organizer',
            'isAllDay', 'isCancelled', 'showAs', 'webLink',
            'isOnlineMeeting', 'onlineMeeting',
            'body', 'bodyPreview', 'attendees',
            'recurrence', 'responseStatus',
            'categories', 'importance', 'sensitivity', 'type'
        )
    )

    Connect-MgGraphToken -Quiet

    $queryParams = [ordered]@{ '$select' = $Select -join ',' }
    $uri = "https://graph.microsoft.com/v1.0/me/events/$([Uri]::EscapeDataString($Id))?$(ConvertTo-QueryString $queryParams)"

    try {
        Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject
    }
    catch {
        $statusCode = $null
        if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode }
        switch ($statusCode) {
            401     { Write-Warning "Graph API: 401 Unauthorized — run Connect-MgGraphToken -Force to re-authenticate." }
            403     { Write-Warning "Graph API: 403 Forbidden — ensure the required scopes are granted." }
            404     { Write-Warning "Graph API: 404 Not Found — event '$Id' does not exist or is not accessible." }
            429     { Write-Warning "Graph API: 429 Too Many Requests — try again later." }
            default { Write-Warning "Graph API request failed: $($_.Exception.Message)" }
        }
    }
}

#endregion

#region Users

function Search-MgUser {
    <#
    .SYNOPSIS
    Search for users in the organization via Microsoft Graph.
    #>
    [OutputType([PSObject])]
    [CmdletBinding(DefaultParameterSetName = 'BySearch')]
    param(
        [Parameter(ParameterSetName = 'BySearch')]
        [string]$DisplayName,

        [Parameter(ParameterSetName = 'BySearch')]
        [string]$Mail,

        [Parameter(ParameterSetName = 'BySearch')]
        [string]$Department,

        [Parameter(ParameterSetName = 'BySearch')]
        [string]$JobTitle,

        [Parameter(ParameterSetName = 'ByRawQuery')]
        [string]$SearchQuery,

        [Parameter(ParameterSetName = 'ByRawQuery')]
        [string]$Filter,

        [ValidateRange(1, 999)]
        [int]$Top = 25,

        [string[]]$Select = @('displayName', 'mail', 'userPrincipalName', 'jobTitle', 'department', 'officeLocation', 'mobilePhone', 'accountEnabled', 'id'),

        [switch]$All,

        [string]$OrderBy = 'displayName'
    )

    Connect-MgGraphToken -Quiet

    $queryParams = [ordered]@{ '$top' = $Top.ToString(); '$select' = $Select -join ','; '$orderby' = $OrderBy }
    $useSearch = $false

    if ($PSCmdlet.ParameterSetName -eq 'BySearch') {
        $searchTerms   = @()
        $filterClauses = @()

        if ($DisplayName) { $searchTerms   += '"displayName:' + $DisplayName + '"' }
        if ($Mail)        { $searchTerms   += '"mail:' + $Mail + '"' }
        if ($Department)  { $filterClauses += "department eq '$($Department -replace "'", "''")'" }
        if ($JobTitle)    { $filterClauses += "jobTitle eq '$($JobTitle -replace "'", "''")'" }

        if (-not $searchTerms -and -not $filterClauses) {
            $PSCmdlet.ThrowTerminatingError(
                [System.Management.Automation.ErrorRecord]::new(
                    [System.Exception]::new("At least one search or filter parameter is required."),
                    'NoSearchCriteria',
                    [System.Management.Automation.ErrorCategory]::InvalidArgument,
                    $null
                )
            )
        }

        if ($searchTerms)   { $queryParams['$search'] = $searchTerms -join ' AND '; $useSearch = $true }
        if ($filterClauses) { $queryParams['$filter'] = $filterClauses -join ' and ' }
    }
    else {
        if (-not $SearchQuery -and -not $Filter) {
            $PSCmdlet.ThrowTerminatingError(
                [System.Management.Automation.ErrorRecord]::new(
                    [System.Exception]::new("At least one of -SearchQuery or -Filter is required."),
                    'NoSearchCriteria',
                    [System.Management.Automation.ErrorCategory]::InvalidArgument,
                    $null
                )
            )
        }
        if ($SearchQuery) { $queryParams['$search'] = $SearchQuery; $useSearch = $true }
        if ($Filter)      { $queryParams['$filter'] = $Filter }
    }

    if ($useSearch) { $queryParams['$count'] = 'true' }

    $uri     = "https://graph.microsoft.com/v1.0/users?$(ConvertTo-QueryString $queryParams)"
    $headers = if ($useSearch) { @{ 'ConsistencyLevel' = 'eventual' } } else { @{} }

    Invoke-MgGraphPaginatedRequest -Uri $uri -Headers $headers -All:$All
}

function Get-MgUserManager {
    <#
    .SYNOPSIS
    Retrieve the manager of a user via Microsoft Graph.
    #>
    [OutputType([PSObject])]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [string]$UserId,

        [string[]]$Select = @('displayName', 'mail', 'userPrincipalName', 'jobTitle', 'department', 'officeLocation', 'mobilePhone', 'id')
    )

    Connect-MgGraphToken -Quiet

    $queryParams = [ordered]@{ '$select' = $Select -join ',' }
    $uri = "https://graph.microsoft.com/v1.0/users/$([Uri]::EscapeDataString($UserId))/manager?$(ConvertTo-QueryString $queryParams)"

    try {
        Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject
    }
    catch {
        $statusCode = $null
        if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode }
        switch ($statusCode) {
            401     { Write-Warning "Graph API: 401 Unauthorized — run Connect-MgGraphToken -Force to re-authenticate." }
            403     { Write-Warning "Graph API: 403 Forbidden — ensure the required scopes are granted." }
            404     { Write-Warning "Graph API: 404 Not Found — user '$UserId' has no manager or does not exist." }
            429     { Write-Warning "Graph API: 429 Too Many Requests — try again later." }
            default { Write-Warning "Graph API request failed: $($_.Exception.Message)" }
        }
    }
}

function Get-MgUserDirectReports {
    <#
    .SYNOPSIS
    Retrieve the direct reports of a user via Microsoft Graph.
    #>
    [OutputType([PSObject])]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [string]$UserId,

        [ValidateRange(1, 999)]
        [int]$Top = 50,

        [string[]]$Select = @('displayName', 'mail', 'userPrincipalName', 'jobTitle', 'department', 'officeLocation', 'mobilePhone', 'accountEnabled', 'id'),

        [switch]$All
    )

    Connect-MgGraphToken -Quiet

    $queryParams = [ordered]@{ '$top' = $Top.ToString(); '$select' = $Select -join ',' }
    $uri = "https://graph.microsoft.com/v1.0/users/$([Uri]::EscapeDataString($UserId))/directReports/microsoft.graph.user?$(ConvertTo-QueryString $queryParams)"

    Invoke-MgGraphPaginatedRequest -Uri $uri -All:$All
}

#endregion

#region Teams

function Get-MgChat {
    <#
    .SYNOPSIS
    List the authenticated user's Teams chats.
    #>
    [OutputType([PSObject])]
    [CmdletBinding()]
    param(
        [ValidateSet('oneOnOne', 'group', 'meeting')]
        [string]$ChatType,

        [ValidateRange(1, 999)]
        [int]$Top = 25,

        [string[]]$Select = @('id', 'chatType', 'topic', 'createdDateTime', 'lastUpdatedDateTime', 'onlineMeetingInfo'),

        [switch]$ExpandMembers,

        [switch]$All
    )

    Connect-MgGraphToken -Quiet

    $queryParams = [ordered]@{ '$top' = $Top.ToString(); '$select' = $Select -join ',' }
    if ($ChatType)      { $queryParams['$filter'] = "chatType eq '$ChatType'" }
    if ($ExpandMembers) { $queryParams['$expand'] = 'members' }

    $uri = "https://graph.microsoft.com/v1.0/me/chats?$(ConvertTo-QueryString $queryParams)"
    Invoke-MgGraphPaginatedRequest -Uri $uri -All:$All
}

function Get-MgMeetingChat {
    <#
    .SYNOPSIS
    Resolve the Teams meeting chat for a calendar event or join URL.
    Tries /me/onlineMeetings (primary, requires OnlineMeetings.Read and must be organizer),
    then falls back to iterating /me/chats?chatType=meeting (works for any attended meeting).
    #>
    [OutputType([PSObject])]
    [CmdletBinding(DefaultParameterSetName = 'ByEventId')]
    param(
        [Parameter(Mandatory, Position = 0, ParameterSetName = 'ByEventId')]
        [ValidateNotNullOrEmpty()]
        [string]$EventId,

        [Parameter(Mandatory, ParameterSetName = 'ByJoinUrl')]
        [ValidateNotNullOrEmpty()]
        [string]$JoinUrl,

        [switch]$IncludeMessages,

        [ValidateRange(1, 999)]
        [int]$MessageCount = 25
    )

    Connect-MgGraphToken -Quiet

    # Resolve JoinUrl from EventId if needed
    if ($PSCmdlet.ParameterSetName -eq 'ByEventId') {
        Write-Verbose "Fetching event '$EventId' to resolve join URL..."
        $qs     = '$select=' + [Uri]::EscapeDataString('id,subject,isOnlineMeeting,onlineMeeting')
        $evtUri = "https://graph.microsoft.com/v1.0/me/events/$([Uri]::EscapeDataString($EventId))?$qs"
        try {
            $calEvent = Invoke-MgGraphRequest -Method GET -Uri $evtUri -OutputType PSObject
        }
        catch {
            $statusCode = $null
            if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode }
            switch ($statusCode) {
                401     { Write-Warning "Graph API: 401 Unauthorized — run Connect-MgGraphToken -Force to re-authenticate." }
                403     { Write-Warning "Graph API: 403 Forbidden — ensure the required scopes are granted." }
                404     { Write-Warning "Graph API: 404 Not Found — event '$EventId' does not exist or is not accessible." }
                429     { Write-Warning "Graph API: 429 Too Many Requests — try again later." }
                default { Write-Warning "Graph API request failed: $($_.Exception.Message)" }
            }
            return
        }
        if (-not $calEvent.isOnlineMeeting -or -not $calEvent.onlineMeeting.joinUrl) {
            Write-Warning "Event '$($calEvent.subject)' is not an online meeting or has no join URL."
            return
        }
        $JoinUrl = $calEvent.onlineMeeting.joinUrl
        Write-Verbose "Resolved join URL: $JoinUrl"
    }

    $normalizedJoinUrl = $JoinUrl.TrimEnd('/')
    $usingEventId      = $PSCmdlet.ParameterSetName -eq 'ByEventId'

    # Primary route: /me/onlineMeetings?$filter=JoinWebUrl eq '...'
    $chatId = $null
    Write-Verbose "Trying primary route: /me/onlineMeetings filter by JoinWebUrl..."
    $escapedUrl = $normalizedJoinUrl -replace "'", "''"
    $omUri      = "https://graph.microsoft.com/v1.0/me/onlineMeetings?`$filter=" + [Uri]::EscapeDataString("JoinWebUrl eq '$escapedUrl'")
    try {
        $omResponse = Invoke-MgGraphRequest -Method GET -Uri $omUri -OutputType PSObject
        $omMeeting  = $omResponse.value | Select-Object -First 1
        if ($omMeeting -and $omMeeting.chatInfo.threadId) {
            $chatId = $omMeeting.chatInfo.threadId
            Write-Verbose "Primary route succeeded. Chat ID: $chatId"
        }
        else {
            Write-Verbose "Primary route returned no matching meeting. Falling back to chat iteration."
        }
    }
    catch {
        $statusCode = $null
        if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode }
        if ($statusCode -eq 403) {
            Write-Verbose "Primary route returned 403 (OnlineMeetings.Read scope missing or meeting not organized by you). Falling back."
        }
        else {
            Write-Verbose "Primary route failed (HTTP $statusCode). Falling back to chat iteration."
        }
    }

    # Fallback: iterate meeting chats and match by calendarEventId or join URL
    if (-not $chatId) {
        Write-Verbose "Fallback: fetching all meeting chats and matching by calendarEventId or join URL..."
        $meetingChats = Get-MgChat -ChatType meeting -All
        $matched = $meetingChats | Where-Object {
            ($usingEventId -and $_.onlineMeetingInfo.calendarEventId -eq $EventId) -or
            ($_.onlineMeetingInfo.joinWebUrl -and $_.onlineMeetingInfo.joinWebUrl.TrimEnd('/') -eq $normalizedJoinUrl)
        } | Select-Object -First 1
        if ($matched) {
            $chatId = $matched.id
            Write-Verbose "Fallback matched chat: $chatId"
        }
    }

    if (-not $chatId) {
        Write-Warning "No Teams meeting chat found for the specified event/join URL."
        return
    }

    # Fetch full chat details with members expanded
    Write-Verbose "Fetching chat details for '$chatId'..."
    $chatUri = "https://graph.microsoft.com/v1.0/me/chats/$([Uri]::EscapeDataString($chatId))?`$expand=members"
    try {
        $chat = Invoke-MgGraphRequest -Method GET -Uri $chatUri -OutputType PSObject
    }
    catch {
        $statusCode = $null
        if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode }
        switch ($statusCode) {
            401     { Write-Warning "Graph API: 401 Unauthorized — run Connect-MgGraphToken -Force to re-authenticate." }
            403     { Write-Warning "Graph API: 403 Forbidden — ensure the required scopes are granted." }
            404     { Write-Warning "Graph API: 404 Not Found — chat '$chatId' does not exist or is not accessible." }
            429     { Write-Warning "Graph API: 429 Too Many Requests — try again later." }
            default { Write-Warning "Graph API request failed: $($_.Exception.Message)" }
        }
        return
    }

    # Optionally fetch recent messages
    if ($IncludeMessages) {
        Write-Verbose "Fetching last $MessageCount messages from chat '$chatId'..."
        $msgParams = [ordered]@{ '$top' = $MessageCount.ToString() }
        $msgUri    = "https://graph.microsoft.com/v1.0/me/chats/$([Uri]::EscapeDataString($chatId))/messages?$(ConvertTo-QueryString $msgParams)"
        $messages  = Invoke-MgGraphPaginatedRequest -Uri $msgUri
        $chat | Add-Member -NotePropertyName 'messages' -NotePropertyValue ($messages | Where-Object { $_.messageType -eq 'message' }) -Force
    }

    $chat
}

function Search-MgTeamsMessage {
    <#
    .SYNOPSIS
    Search Teams chat messages by text, sender, or date range.
    Searches a specific chat (via -ChatId) or all chats if omitted.
    Note: Graph does not support server-side full-text search on chat messages;
    -Text and -From filtering is performed client-side.
    #>
    [OutputType([PSObject])]
    [CmdletBinding()]
    param(
        [string]$ChatId,

        [string]$Text,

        [string]$From,

        [datetime]$After,

        [datetime]$Before,

        [ValidateRange(1, 999)]
        [int]$Top = 25,

        [switch]$MentionsMe,

        [switch]$All
    )

    Connect-MgGraphToken -Quiet

    if (-not $ChatId) {
        Write-Warning "No -ChatId specified — fetching messages from all chats. This may be slow and consume many API calls."
    }

    $filterClauses = @()
    if ($After)  { $filterClauses += "createdDateTime ge $($After.ToUniversalTime().ToString('o'))" }
    if ($Before) { $filterClauses += "createdDateTime lt $($Before.ToUniversalTime().ToString('o'))" }

    $chatIds = if ($ChatId) { @($ChatId) } else { (Get-MgChat -All).id }
    $myId = if ($MentionsMe) { Get-MgCurrentUserId } else { $null }

    $results = [System.Collections.Generic.List[object]]::new()

    foreach ($id in $chatIds) {
        $queryParams = [ordered]@{ '$top' = $Top.ToString() }
        if ($filterClauses) { $queryParams['$filter'] = $filterClauses -join ' and ' }

        $uri = "https://graph.microsoft.com/v1.0/me/chats/$([Uri]::EscapeDataString($id))/messages?$(ConvertTo-QueryString $queryParams)"

        $pageResults = Invoke-MgGraphPaginatedRequest -Uri $uri -All:$All
        foreach ($item in $pageResults) {
            if ($item.messageType -ne 'message') { continue }
            if ($Text -and $item.body.content -notlike "*$Text*") { continue }
            if ($From -and $item.from.user.displayName -notlike "*$From*" -and $item.from.user.mail -notlike "*$From*") { continue }
            if ($MentionsMe) {
                $mentioned = $item.mentions | Where-Object { $_.mentioned.user.id -eq $myId }
                if (-not $mentioned) { continue }
            }
            $results.Add($item)
        }
    }

    $results
}

function Get-MgCurrentUserId {
    <#
    .SYNOPSIS
    Return the authenticated user's Graph object ID, cached for the session.
    #>
    [OutputType([string])]
    [CmdletBinding()]
    param()

    Connect-MgGraphToken -Quiet

    if (-not $script:MgCurrentUserId) {
        $me = Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/me?$select=id' -OutputType PSObject
        $script:MgCurrentUserId = $me.id
    }
    $script:MgCurrentUserId
}

function Get-MgJoinedTeam {
    <#
    .SYNOPSIS
    List the Teams the authenticated user is a member of.
    #>
    [OutputType([PSObject])]
    [CmdletBinding()]
    param(
        [switch]$All
    )

    Connect-MgGraphToken -Quiet

    # Use HashTable output for deterministic response handling — PSObject output can return
    # IEnumerable wrapper types (e.g. OrderedDictionary) that cause IEnumerable checks to misfire.
    $results = [System.Collections.Generic.List[object]]::new()
    $uri = 'https://graph.microsoft.com/v1.0/me/joinedTeams'

    do {
        $raw = $null
        try {
            $raw = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType HashTable
        }
        catch {
            $statusCode = $null
            if ($_.Exception.Response)                     { $statusCode = [int]$_.Exception.Response.StatusCode }
            elseif ($null -ne $_.Exception.ResponseStatusCode) { $statusCode = [int]$_.Exception.ResponseStatusCode }
            switch ($statusCode) {
                401     { Write-Warning "Graph API: 401 Unauthorized — run Connect-MgGraphToken -Force to re-authenticate." }
                403     { Write-Warning "Graph API: 403 Forbidden — ensure the required scopes are granted." }
                429     { Write-Warning "Graph API: 429 Too Many Requests — try again later." }
                default { Write-Warning "Graph API request failed: $($_.Exception.Message)" }
            }
            return $results
        }

        $items = if ($raw -is [hashtable] -and $raw.ContainsKey('value')) {
            $raw['value']
        } elseif ($raw -is [System.Collections.IEnumerable] -and $raw -isnot [string]) {
            $raw
        } else {
            @($raw)
        }

        foreach ($item in $items) {
            if ($null -ne $item) { $results.Add([PSCustomObject]$item) }
        }

        $uri = if ($All -and $raw -is [hashtable] -and $raw.ContainsKey('@odata.nextLink')) {
            $raw['@odata.nextLink']
        } else { $null }
    } while ($uri)

    $results
}

function Get-MgTeamChannel {
    <#
    .SYNOPSIS
    List channels in a Teams team.
    #>
    [OutputType([PSObject])]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$TeamId,

        [switch]$All
    )

    Connect-MgGraphToken -Quiet

    $encodedTeamId = [Uri]::EscapeDataString($TeamId)
    $results = [System.Collections.Generic.List[object]]::new()
    $uri = "https://graph.microsoft.com/v1.0/teams/$encodedTeamId/channels"

    do {
        $raw = $null
        try {
            $raw = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType HashTable
        }
        catch {
            $statusCode = $null
            if ($_.Exception.Response)                     { $statusCode = [int]$_.Exception.Response.StatusCode }
            elseif ($null -ne $_.Exception.ResponseStatusCode) { $statusCode = [int]$_.Exception.ResponseStatusCode }
            switch ($statusCode) {
                401     { Write-Warning "Graph API: 401 Unauthorized — run Connect-MgGraphToken -Force to re-authenticate." }
                403     { Write-Warning "Graph API: 403 Forbidden — ensure the required scopes are granted." }
                429     { Write-Warning "Graph API: 429 Too Many Requests — try again later." }
                default { Write-Warning "Graph API request failed: $($_.Exception.Message)" }
            }
            return $results
        }

        $items = if ($raw -is [hashtable] -and $raw.ContainsKey('value')) {
            $raw['value']
        } elseif ($raw -is [System.Collections.IEnumerable] -and $raw -isnot [string]) {
            $raw
        } else {
            @($raw)
        }

        foreach ($item in $items) {
            if ($null -ne $item) { $results.Add([PSCustomObject]$item) }
        }

        $uri = if ($All -and $raw -is [hashtable] -and $raw.ContainsKey('@odata.nextLink')) {
            $raw['@odata.nextLink']
        } else { $null }
    } while ($uri)

    $results
}

function Search-MgChannelMessage {
    <#
    .SYNOPSIS
    Get messages from a Teams channel, with optional date filtering and reply fetching.
    #>
    [OutputType([PSObject])]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$TeamId,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$ChannelId,

        [datetime]$After,

        [datetime]$Before,

        [ValidateRange(1, 999)]
        [int]$Top = 50,

        [switch]$IncludeReplies,

        [switch]$All
    )

    Connect-MgGraphToken -Quiet

    $encodedTeamId    = [Uri]::EscapeDataString($TeamId)
    $encodedChannelId = [Uri]::EscapeDataString($ChannelId)

    $queryParams = [ordered]@{ '$top' = $Top.ToString() }

    # Note: the channel messages endpoint does not support $filter on createdDateTime.
    # Date filtering is applied client-side in the filter scriptblock below.
    $afterUtc  = if ($PSBoundParameters.ContainsKey('After'))  { $After.ToUniversalTime()  } else { $null }
    $beforeUtc = if ($PSBoundParameters.ContainsKey('Before')) { $Before.ToUniversalTime() } else { $null }

    $uri = "https://graph.microsoft.com/v1.0/teams/$encodedTeamId/channels/$encodedChannelId/messages?$(ConvertTo-QueryString $queryParams)"

    $results = [System.Collections.Generic.List[object]]::new()

    $filter = {
        param($item)
        if ($item.messageType -ne 'message') { return $false }
        if ($null -ne $afterUtc) {
            $ts = [datetime]::Parse($item.createdDateTime, $null, [System.Globalization.DateTimeStyles]::RoundtripKind)
            if ($ts -lt $afterUtc) { return $false }
        }
        if ($null -ne $beforeUtc) {
            $ts = [datetime]::Parse($item.createdDateTime, $null, [System.Globalization.DateTimeStyles]::RoundtripKind)
            if ($ts -ge $beforeUtc) { return $false }
        }
        return $true
    }

    $messages = Invoke-MgGraphPaginatedRequest -Uri $uri -All:$All -FilterScript $filter

    foreach ($msg in $messages) {
        if ($IncludeReplies) {
            $repliesUri = "https://graph.microsoft.com/v1.0/teams/$encodedTeamId/channels/$encodedChannelId/messages/$([Uri]::EscapeDataString($msg.id))/replies?`$top=50"
            $replies = Invoke-MgGraphPaginatedRequest -Uri $repliesUri -All
            $replies = @($replies | Where-Object { $_.messageType -eq 'message' })
            $msg | Add-Member -NotePropertyName 'replies' -NotePropertyValue $replies -Force
        }
        $results.Add($msg)
    }

    $results
}

#endregion

#region Tasks

function Get-MgTodoList {
    <#
    .SYNOPSIS
    List the authenticated user's Microsoft To Do task lists.
    #>
    [OutputType([PSObject])]
    [CmdletBinding()]
    param(
        [string]$DisplayName,

        [ValidateRange(1, 999)]
        [int]$Top = 50,

        [switch]$All
    )

    Connect-MgGraphToken -Quiet

    $queryParams = [ordered]@{ '$top' = $Top.ToString() }
    $uri = "https://graph.microsoft.com/v1.0/me/todo/lists?$(ConvertTo-QueryString $queryParams)"

    $results = Invoke-MgGraphPaginatedRequest -Uri $uri -All:$All
    if ($DisplayName) {
        $results | Where-Object { $_.displayName -eq $DisplayName }
    }
    else {
        $results
    }
}

function New-MgTodoList {
    <#
    .SYNOPSIS
    Create a new Microsoft To Do task list.
    #>
    [OutputType([PSObject])]
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$DisplayName
    )

    Connect-MgGraphToken -Quiet

    if (-not $PSCmdlet.ShouldProcess($DisplayName, 'Create To Do list')) { return }

    $uri = 'https://graph.microsoft.com/v1.0/me/todo/lists'
    try {
        Invoke-MgGraphRequest -Method POST -Uri $uri -Body @{ displayName = $DisplayName } -OutputType PSObject
    }
    catch {
        $statusCode = $null
        if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode }
        switch ($statusCode) {
            401     { Write-Warning "Graph API: 401 Unauthorized — run Connect-MgGraphToken -Force to re-authenticate." }
            403     { Write-Warning "Graph API: 403 Forbidden — ensure Tasks.ReadWrite scope is granted." }
            409     { Write-Warning "Graph API: 409 Conflict — a list named '$DisplayName' may already exist." }
            429     { Write-Warning "Graph API: 429 Too Many Requests — try again later." }
            default { Write-Warning "Graph API request failed: $($_.Exception.Message)" }
        }
    }
}

function Rename-MgTodoList {
    <#
    .SYNOPSIS
    Rename a Microsoft To Do task list by its ID.
    #>
    [OutputType([PSObject])]
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$ListId,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$DisplayName
    )

    Connect-MgGraphToken -Quiet

    if (-not $PSCmdlet.ShouldProcess($DisplayName, 'Rename To Do list')) { return }

    $uri = "https://graph.microsoft.com/v1.0/me/todo/lists/$([Uri]::EscapeDataString($ListId))"
    try {
        Invoke-MgGraphRequest -Method PATCH -Uri $uri -Body @{ displayName = $DisplayName } -OutputType PSObject
    }
    catch {
        $statusCode = $null
        if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode }
        switch ($statusCode) {
            401     { Write-Warning "Graph API: 401 Unauthorized — run Connect-MgGraphToken -Force to re-authenticate." }
            403     { Write-Warning "Graph API: 403 Forbidden — ensure Tasks.ReadWrite scope is granted." }
            404     { Write-Warning "Graph API: 404 Not Found — list '$ListId' does not exist." }
            429     { Write-Warning "Graph API: 429 Too Many Requests — try again later." }
            default { Write-Warning "Graph API request failed: $($_.Exception.Message)" }
        }
    }
}

function Get-MgTodoTask {
    <#
    .SYNOPSIS
    List tasks in a Microsoft To Do task list.
    #>
    [OutputType([PSObject])]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$ListId,

        [ValidateSet('notStarted', 'inProgress', 'completed', 'waitingOnOthers', 'deferred')]
        [string]$Status,

        [ValidateRange(1, 999)]
        [int]$Top = 50,

        [switch]$All
    )

    Connect-MgGraphToken -Quiet

    $queryParams = [ordered]@{ '$top' = $Top.ToString() }
    if ($Status) { $queryParams['$filter'] = "status eq '$Status'" }
    $uri = "https://graph.microsoft.com/v1.0/me/todo/lists/$([Uri]::EscapeDataString($ListId))/tasks?$(ConvertTo-QueryString $queryParams)"

    Invoke-MgGraphPaginatedRequest -Uri $uri -All:$All
}

function ConvertTo-MgRecurrenceBody {
    <#
    .SYNOPSIS
    Build a Graph API recurrence body object from a simple pattern string.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateSet('daily', 'weekdays', 'weekly', 'monthly', 'yearly')]
        [string]$Pattern
    )
    $recurrencePattern = switch ($Pattern) {
        'daily'    { @{ type = 'daily'; interval = 1 } }
        'weekdays' { @{ type = 'weekly'; interval = 1; daysOfWeek = @('monday', 'tuesday', 'wednesday', 'thursday', 'friday') } }
        'weekly'   { @{ type = 'weekly'; interval = 1 } }
        'monthly'  { @{ type = 'absoluteMonthly'; interval = 1 } }
        'yearly'   { @{ type = 'absoluteYearly'; interval = 1 } }
    }
    @{
        pattern = $recurrencePattern
        range   = @{ type = 'noEnd'; startDate = (Get-Date -Format 'yyyy-MM-dd') }
    }
}

function ConvertFrom-MgRecurrence {
    <#
    .SYNOPSIS
    Convert a Graph API recurrence object to a simple string (daily, weekdays, weekly, monthly, yearly).
    Returns $null if the recurrence object is empty or unrecognized.
    #>
    [CmdletBinding()]
    param([PSObject]$Recurrence)

    if (-not $Recurrence -or -not $Recurrence.pattern) { return $null }
    $p = $Recurrence.pattern
    switch ($p.type) {
        'daily'           { return 'daily' }
        'absoluteMonthly' { return 'monthly' }
        'relativeMonthly' { return 'monthly' }
        'absoluteYearly'  { return 'yearly' }
        'relativeYearly'  { return 'yearly' }
        'weekly' {
            $days           = @($p.daysOfWeek)
            $weekdays       = @('monday', 'tuesday', 'wednesday', 'thursday', 'friday')
            $missingWeekday = ($weekdays | Where-Object { $_ -notin $days }).Count -gt 0
            $hasWeekend     = ($days | Where-Object { $_ -in @('saturday', 'sunday') }).Count -gt 0
            if (-not $missingWeekday -and -not $hasWeekend) { return 'weekdays' }
            return 'weekly'
        }
        default { return $null }
    }
}

function New-MgTodoTask {
    <#
    .SYNOPSIS
    Create a new task in a Microsoft To Do task list.
    #>
    [OutputType([PSObject])]
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$ListId,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Title,

        [string]$Body,

        [ValidateSet('text', 'html')]
        [string]$BodyContentType = 'text',

        [ValidateSet('notStarted', 'inProgress', 'completed', 'waitingOnOthers', 'deferred')]
        [string]$Status = 'notStarted',

        [ValidateSet('low', 'normal', 'high')]
        [string]$Importance = 'normal',

        [datetime]$DueDate,

        [datetime]$ReminderDateTime,

        [ValidateSet('daily', 'weekdays', 'weekly', 'monthly', 'yearly')]
        [string]$Recurrence,

        [string[]]$Categories,

        [string]$OrderHint
    )

    Connect-MgGraphToken -Quiet

    if (-not $PSCmdlet.ShouldProcess($Title, 'Create To Do task')) { return }

    $taskBody = [ordered]@{
        title      = $Title
        status     = $Status
        importance = $Importance
    }
    if ($Body)    { $taskBody['body']        = @{ content = $Body; contentType = $BodyContentType } }
    if ($DueDate) { $taskBody['dueDateTime'] = @{ dateTime = $DueDate.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss.fffZ'); timeZone = 'UTC' } }
    if ($PSBoundParameters.ContainsKey('ReminderDateTime')) {
        $taskBody['reminderDateTime'] = @{ dateTime = $ReminderDateTime.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss.fffZ'); timeZone = 'UTC' }
        $taskBody['isReminderOn']     = $true
    }
    if ($PSBoundParameters.ContainsKey('Recurrence')) { $taskBody['recurrence']  = ConvertTo-MgRecurrenceBody -Pattern $Recurrence }
    if ($PSBoundParameters.ContainsKey('Categories'))  { $taskBody['categories']  = @($Categories) }
    if ($PSBoundParameters.ContainsKey('OrderHint'))   { $taskBody['orderHint']   = $OrderHint }

    $uri = "https://graph.microsoft.com/v1.0/me/todo/lists/$([Uri]::EscapeDataString($ListId))/tasks"
    try {
        Invoke-MgGraphRequest -Method POST -Uri $uri -Body $taskBody -OutputType PSObject
    }
    catch {
        $statusCode = $null
        if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode }
        switch ($statusCode) {
            401     { Write-Warning "Graph API: 401 Unauthorized — run Connect-MgGraphToken -Force to re-authenticate." }
            403     { Write-Warning "Graph API: 403 Forbidden — ensure Tasks.ReadWrite scope is granted." }
            404     { Write-Warning "Graph API: 404 Not Found — list '$ListId' does not exist." }
            429     { Write-Warning "Graph API: 429 Too Many Requests — try again later." }
            default { Write-Warning "Graph API request failed: $($_.Exception.Message)" }
        }
    }
}

function Update-MgTodoTask {
    <#
    .SYNOPSIS
    Update an existing task in a Microsoft To Do task list.
    Only fields explicitly passed are included in the PATCH body.
    #>
    [OutputType([PSObject])]
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$ListId,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$TaskId,

        [string]$Title,

        [string]$Body,

        [ValidateSet('text', 'html')]
        [string]$BodyContentType = 'text',

        [ValidateSet('notStarted', 'inProgress', 'completed', 'waitingOnOthers', 'deferred')]
        [string]$Status,

        [ValidateSet('low', 'normal', 'high')]
        [string]$Importance,

        [datetime]$DueDate,

        [datetime]$ReminderDateTime,

        [ValidateSet('daily', 'weekdays', 'weekly', 'monthly', 'yearly')]
        [string]$Recurrence,

        [string[]]$Categories,

        [switch]$ClearReminder,

        [switch]$ClearRecurrence,

        [string]$OrderHint
    )

    Connect-MgGraphToken -Quiet

    if (-not $PSCmdlet.ShouldProcess($TaskId, 'Update To Do task')) { return }

    $patch = [ordered]@{}
    if ($PSBoundParameters.ContainsKey('Title'))      { $patch['title']       = $Title }
    if ($PSBoundParameters.ContainsKey('Status'))     { $patch['status']      = $Status }
    if ($PSBoundParameters.ContainsKey('Importance')) { $patch['importance']  = $Importance }
    if ($PSBoundParameters.ContainsKey('Body'))       { $patch['body']        = @{ content = $Body; contentType = $BodyContentType } }
    if ($PSBoundParameters.ContainsKey('DueDate'))    { $patch['dueDateTime'] = @{ dateTime = $DueDate.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss.fffZ'); timeZone = 'UTC' } }
    if ($PSBoundParameters.ContainsKey('ReminderDateTime')) {
        $patch['reminderDateTime'] = @{ dateTime = $ReminderDateTime.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss.fffZ'); timeZone = 'UTC' }
        $patch['isReminderOn']     = $true
    }
    if ($ClearReminder)                                    { $patch['isReminderOn'] = $false; $patch['reminderDateTime'] = $null }
    if ($PSBoundParameters.ContainsKey('Recurrence'))      { $patch['recurrence']   = ConvertTo-MgRecurrenceBody -Pattern $Recurrence }
    if ($ClearRecurrence)                                  { $patch['recurrence']   = $null }
    if ($PSBoundParameters.ContainsKey('Categories'))      { $patch['categories']   = @($Categories) }
    if ($PSBoundParameters.ContainsKey('OrderHint'))       { $patch['orderHint']    = $OrderHint }

    if ($patch.Count -eq 0) {
        Write-Warning 'Update-MgTodoTask: no fields specified — nothing to update.'
        return
    }

    $uri = "https://graph.microsoft.com/v1.0/me/todo/lists/$([Uri]::EscapeDataString($ListId))/tasks/$([Uri]::EscapeDataString($TaskId))"
    try {
        Invoke-MgGraphRequest -Method PATCH -Uri $uri -Body $patch -OutputType PSObject
    }
    catch {
        $statusCode = $null
        if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode }
        switch ($statusCode) {
            401     { Write-Warning "Graph API: 401 Unauthorized — run Connect-MgGraphToken -Force to re-authenticate." }
            403     { Write-Warning "Graph API: 403 Forbidden — ensure Tasks.ReadWrite scope is granted." }
            404     {
                        $ex = [System.Management.Automation.ItemNotFoundException]::new("Graph API: 404 Not Found — task '$TaskId' in list '$ListId' does not exist.")
                        $er = [System.Management.Automation.ErrorRecord]::new($ex, 'TaskNotFound', [System.Management.Automation.ErrorCategory]::ObjectNotFound, $TaskId)
                        $PSCmdlet.ThrowTerminatingError($er)
                    }
            429     { Write-Warning "Graph API: 429 Too Many Requests — try again later." }
            default { Write-Warning "Graph API request failed: $($_.Exception.Message)" }
        }
    }
}

function New-MgTodoLinkedResource {
    <#
    .SYNOPSIS
    Add a linked resource (external URL reference) to a Microsoft To Do task.
    #>
    [OutputType([PSObject])]
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$ListId,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$TaskId,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$DisplayName,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$WebUrl,

        [string]$ApplicationName = 'TASKS.md'
    )

    Connect-MgGraphToken -Quiet

    if (-not $PSCmdlet.ShouldProcess($DisplayName, 'Add linked resource to To Do task')) { return }

    $uri  = "https://graph.microsoft.com/v1.0/me/todo/lists/$([Uri]::EscapeDataString($ListId))/tasks/$([Uri]::EscapeDataString($TaskId))/linkedResources"
    $body = [ordered]@{
        webUrl          = $WebUrl
        applicationName = $ApplicationName
        displayName     = $DisplayName
    }
    try {
        Invoke-MgGraphRequest -Method POST -Uri $uri -Body $body -OutputType PSObject
    }
    catch {
        $statusCode = $null
        if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode }
        switch ($statusCode) {
            401     { Write-Warning "Graph API: 401 Unauthorized — run Connect-MgGraphToken -Force to re-authenticate." }
            403     { Write-Warning "Graph API: 403 Forbidden — ensure Tasks.ReadWrite scope is granted." }
            404     { Write-Warning "Graph API: 404 Not Found — task '$TaskId' in list '$ListId' does not exist." }
            429     { Write-Warning "Graph API: 429 Too Many Requests — try again later." }
            default { Write-Warning "Graph API request failed: $($_.Exception.Message)" }
        }
    }
}

#endregion

#region SharePoint / Drive

function ConvertTo-MgSharingToken {
    <#
    .SYNOPSIS
    Encode a SharePoint URL as a base64url sharing token for /shares/{token} Graph endpoints.

    .EXAMPLE
    ConvertTo-MgSharingToken -Url 'https://craneww0.sharepoint.com/teams/Eng/Shared Documents/doc.pdf'
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Url
    )
    $base64 = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($Url))
    "u!$($base64.TrimEnd('=') -replace '/', '_' -replace '\+', '-')"
}

function ConvertTo-SharePointCanonicalUrl {
    <#
    .SYNOPSIS
    Convert the OneDrive "Shared with me" viewer URL (?id=...&listurl=...) to a canonical item URL.
    Returns the input unchanged if it is already canonical.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Url
    )
    $parsedUri = [Uri]$Url
    if ([string]::IsNullOrEmpty($parsedUri.Query)) { return $Url }

    $queryDict = @{}
    foreach ($pair in $parsedUri.Query.TrimStart('?') -split '&') {
        $kv = $pair -split '=', 2
        if ($kv.Count -eq 2) {
            # Decode both percent-encoding and +-as-space (form-encoded query strings use + for spaces)
            $queryDict[[Uri]::UnescapeDataString($kv[0])] = ([Uri]::UnescapeDataString($kv[1])) -replace '\+', ' '
        }
    }
    $id      = $queryDict['id']
    $listurl = $queryDict['listurl']
    if ($id -and $listurl) {
        $base = [Uri]$listurl
        return "$($base.Scheme)://$($base.Host)$id"
    }
    return $Url
}

function Get-MgDriveItem {
    <#
    .SYNOPSIS
    Resolve a SharePoint file or folder URL to a Microsoft Graph driveItem object.

    .DESCRIPTION
    Accepts a SharePoint URL (including the messy ?id=...&listurl=... viewer form) or a
    driveId+itemId pair. Returns the driveItem with id, name, size, folder/file facets,
    parentReference.driveId, @microsoft.graph.downloadUrl, and webUrl.

    .EXAMPLE
    Get-MgDriveItem -Url 'https://craneww0.sharepoint.com/teams/Eng/Shared Documents/doc.pdf'

    .EXAMPLE
    Get-MgDriveItem -DriveId $driveId -ItemId $itemId
    #>
    [OutputType([PSObject])]
    [CmdletBinding(DefaultParameterSetName = 'ByUrl')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'ByUrl')]
        [ValidateNotNullOrEmpty()]
        [string]$Url,

        [Parameter(Mandatory, ParameterSetName = 'ById')]
        [ValidateNotNullOrEmpty()]
        [string]$DriveId,

        [Parameter(Mandatory, ParameterSetName = 'ById')]
        [ValidateNotNullOrEmpty()]
        [string]$ItemId
    )

    Connect-MgGraphToken -Quiet

    $select = '$select=id,name,size,file,folder,parentReference,webUrl,@microsoft.graph.downloadUrl'
    if ($PSCmdlet.ParameterSetName -eq 'ByUrl') {
        $canonicalUrl = ConvertTo-SharePointCanonicalUrl -Url $Url
        $token = ConvertTo-MgSharingToken -Url $canonicalUrl
        $uri = "https://graph.microsoft.com/v1.0/shares/$token/driveItem?$select"
    }
    else {
        $uri = "https://graph.microsoft.com/v1.0/drives/$([Uri]::EscapeDataString($DriveId))/items/$([Uri]::EscapeDataString($ItemId))?$select"
    }

    try {
        Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject
    }
    catch {
        $statusCode = $null
        if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode }
        switch ($statusCode) {
            401     { Write-Warning "Graph API: 401 Unauthorized — run Connect-MgGraphToken -Force to re-authenticate." }
            403     { Write-Warning "Graph API: 403 Forbidden — ensure Sites.Read.All scope is granted." }
            404     { Write-Warning "Graph API: 404 Not Found — item not found or not accessible at this URL." }
            429     { Write-Warning "Graph API: 429 Too Many Requests — try again later." }
            default { Write-Warning "Graph API request failed: $($_.Exception.Message)" }
        }
    }
}

function Get-MgDriveItemChildren {
    <#
    .SYNOPSIS
    List children of a SharePoint folder, optionally recursing into subfolders.

    .DESCRIPTION
    Returns driveItem objects for all children of the specified folder. Each item is
    augmented with a RelativePath property (relative to the root folder) so that
    Save-MgDriveItem -PreserveFolders can mirror the source tree locally.

    .PARAMETER Url
    SharePoint folder URL (any form accepted by Get-MgDriveItem).

    .PARAMETER DriveId
    Drive ID (from driveItem.parentReference.driveId).

    .PARAMETER ItemId
    Item ID (from driveItem.id).

    .PARAMETER Recurse
    Walk into subfolders (breadth-first).

    .PARAMETER FilesOnly
    Exclude folder entries from output.

    .PARAMETER NameFilter
    Wildcard pattern matched against item names (e.g. '*.pdf').

    .EXAMPLE
    Get-MgDriveItemChildren -Url 'https://craneww0.sharepoint.com/...' -FilesOnly

    .EXAMPLE
    Get-MgDriveItemChildren -Url $folderUrl -Recurse -NameFilter '*.pdf' -FilesOnly |
        Save-MgDriveItem -DestDir C:\docs -PreserveFolders
    #>
    [OutputType([PSObject])]
    [CmdletBinding(DefaultParameterSetName = 'ByUrl')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'ByUrl')]
        [ValidateNotNullOrEmpty()]
        [string]$Url,

        [Parameter(Mandatory, ParameterSetName = 'ById')]
        [ValidateNotNullOrEmpty()]
        [string]$DriveId,

        [Parameter(Mandatory, ParameterSetName = 'ById')]
        [ValidateNotNullOrEmpty()]
        [string]$ItemId,

        [switch]$Recurse,
        [switch]$FilesOnly,
        [string]$NameFilter
    )

    Connect-MgGraphToken -Quiet

    if ($PSCmdlet.ParameterSetName -eq 'ByUrl') {
        $root = Get-MgDriveItem -Url $Url
    }
    else {
        $root = Get-MgDriveItem -DriveId $DriveId -ItemId $ItemId
    }
    if (-not $root) { return }

    $rootDriveId = $root.parentReference.driveId
    $rootItemId  = $root.id
    if (-not $rootDriveId -or -not $rootItemId) {
        Write-Warning "Get-MgDriveItemChildren: could not resolve driveId/itemId from the provided input."
        return
    }

    $queue = [System.Collections.Generic.Queue[hashtable]]::new()
    $queue.Enqueue(@{ DriveId = $rootDriveId; ItemId = $rootItemId; RelativeDir = '' })

    while ($queue.Count -gt 0) {
        $current = $queue.Dequeue()
        $childSelect = '$select=id,name,size,file,folder,parentReference,webUrl,@microsoft.graph.downloadUrl'
        $uri = "https://graph.microsoft.com/v1.0/drives/$([Uri]::EscapeDataString($current.DriveId))/items/$([Uri]::EscapeDataString($current.ItemId))/children?$childSelect"
        $children = Invoke-MgGraphPaginatedRequest -Uri $uri -All

        foreach ($child in $children) {
            $relPath = if ($current.RelativeDir) { Join-Path $current.RelativeDir $child.name } else { $child.name }
            $child | Add-Member -NotePropertyName RelativePath -NotePropertyValue $relPath -Force

            $isFolder = $null -ne $child.folder
            if ($isFolder -and $Recurse) {
                # Cross-drive shortcuts are not followed; propagate the same driveId.
                $queue.Enqueue(@{ DriveId = $current.DriveId; ItemId = $child.id; RelativeDir = $relPath })
            }
            if ($FilesOnly -and $isFolder) { continue }
            if ($NameFilter -and $child.name -notlike $NameFilter) { continue }

            Write-Output $child
        }
    }
}

function Save-MgDriveItem {
    <#
    .SYNOPSIS
    Download a SharePoint driveItem to a local directory.

    .DESCRIPTION
    Accepts pipeline input from Get-MgDriveItem or Get-MgDriveItemChildren, or a direct -Url
    for ad-hoc single-file downloads. Skips files that already exist unless -Force is specified.
    Returns the local file path for each downloaded file.

    .PARAMETER InputObject
    A driveItem object (from Get-MgDriveItem / Get-MgDriveItemChildren). Accepted from pipeline.

    .PARAMETER Url
    SharePoint file URL — alternative to piping a driveItem object.

    .PARAMETER DestDir
    Local directory where the file will be saved.

    .PARAMETER Filename
    Override the filename (defaults to driveItem.name).

    .PARAMETER Force
    Overwrite existing files.

    .PARAMETER PreserveFolders
    Mirror the source folder structure using each item's RelativePath property.

    .EXAMPLE
    Save-MgDriveItem -Url 'https://craneww0.sharepoint.com/.../doc.pdf' -DestDir C:\temp

    .EXAMPLE
    Get-MgDriveItemChildren -Url $folderUrl -Recurse -FilesOnly |
        Save-MgDriveItem -DestDir C:\docs -PreserveFolders
    #>
    [OutputType([string])]
    [CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'ByObject')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'ByObject', ValueFromPipeline)]
        [ValidateNotNull()]
        [PSObject]$InputObject,

        [Parameter(Mandatory, ParameterSetName = 'ByUrl')]
        [ValidateNotNullOrEmpty()]
        [string]$Url,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$DestDir,

        [string]$Filename,

        [switch]$Force,

        [switch]$PreserveFolders
    )

    begin {
        Connect-MgGraphToken -Quiet
    }

    process {
        if ($PSCmdlet.ParameterSetName -eq 'ByUrl') {
            $InputObject = Get-MgDriveItem -Url $Url
            if (-not $InputObject) { return }
        }

        $name = if ($Filename) { $Filename } else { $InputObject.name }
        if ([string]::IsNullOrWhiteSpace($name)) {
            Write-Warning "Could not determine filename for driveItem '$($InputObject.id)'."
            return
        }

        $destBase = $DestDir
        if ($PreserveFolders -and $InputObject.PSObject.Properties['RelativePath'] -and $InputObject.RelativePath) {
            $relDir = Split-Path $InputObject.RelativePath -Parent
            if ($relDir) { $destBase = Join-Path $DestDir $relDir }
        }
        $destPath = Join-Path $destBase $name

        if (-not $Force -and (Test-Path $destPath)) {
            Write-Verbose "Skipping existing file: $destPath"
            Write-Output $destPath
            return
        }

        $downloadUrl = $InputObject.'@microsoft.graph.downloadUrl'
        if ([string]::IsNullOrWhiteSpace($downloadUrl)) {
            $driveId = $InputObject.parentReference.driveId
            $itemId  = $InputObject.id
            if ($driveId -and $itemId) {
                $refreshed   = Get-MgDriveItem -DriveId $driveId -ItemId $itemId
                $downloadUrl = $refreshed.'@microsoft.graph.downloadUrl'
            }
        }
        if ([string]::IsNullOrWhiteSpace($downloadUrl)) {
            Write-Warning "No download URL available for '$name'."
            return
        }

        if (-not $PSCmdlet.ShouldProcess($destPath, 'Download')) { return }

        New-Item -ItemType Directory -Path $destBase -Force | Out-Null

        Write-Verbose "Downloading: $name → $destPath"
        try {
            Invoke-WebRequest -Uri $downloadUrl -OutFile $destPath -UseBasicParsing -ErrorAction Stop
            Write-Output $destPath
        }
        catch {
            Write-Warning "Failed to download '$name': $_"
        }
    }
}

#endregion

Export-ModuleMember -Function Connect-MgGraphToken, Test-MgGraphTokenValid, Search-MgMail, Get-MgMailMessage, Search-MgCalendarEvent, Get-MgCalendarEvent, Search-MgUser, Get-MgUserManager, Get-MgUserDirectReports, Get-MgChat, Get-MgMeetingChat, Search-MgTeamsMessage, Get-MgCurrentUserId, Get-MgJoinedTeam, Get-MgTeamChannel, Search-MgChannelMessage, Get-MgTodoList, New-MgTodoList, Rename-MgTodoList, Get-MgTodoTask, New-MgTodoTask, Update-MgTodoTask, New-MgTodoLinkedResource, ConvertFrom-MgRecurrence, ConvertTo-MgSharingToken, Get-MgDriveItem, Get-MgDriveItemChildren, Save-MgDriveItem
