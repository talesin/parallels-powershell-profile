# Script-level constants
$script:MENU_CANCELLED = -1
$script:MENU_CREATE_NEW = -2
$script:MENU_REMOVE_OFFSET = -1000

# Compiled regex patterns for performance
$script:InvalidFolderCharsRegex = [regex]::new('[/\\:*?"<>|]', [System.Text.RegularExpressions.RegexOptions]::Compiled)
$script:PathTraversalRegex = [regex]::new('[\\/]|\.\.', [System.Text.RegularExpressions.RegexOptions]::Compiled)

# Helper function to convert UNC paths to mapped drive paths
function ConvertTo-MappedPath {
    <#
    .SYNOPSIS
        Converts UNC paths to mapped drive letter paths.

    .DESCRIPTION
        Attempts to convert a UNC path (e.g., \\Mac\Home\Documents) to a mapped drive
        letter path (e.g., Z:\Documents) by finding network drives that map to the same
        UNC share root. Prefers the current working directory's drive if applicable.

    .PARAMETER InputPath
        The path to convert. Can be a UNC path or already a local drive path.

    .EXAMPLE
        ConvertTo-MappedPath -InputPath "\\Mac\Home\Documents\PowerShell"
        Returns "Z:\Documents\PowerShell" if Z: is mapped to \\Mac\Home

    .OUTPUTS
        System.String
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param (
        [Parameter(Mandatory=$true)]
        [ValidateNotNullOrEmpty()]
        [string]$InputPath
    )

    # Normalize the path - handle both forward slashes and backslashes
    $normalizedPath = $InputPath -replace '/', '\'

    # If it's already a local path (e.g., C:\, Z:\), return as-is
    if ($normalizedPath -match '^[A-Z]:\\') {
        return $normalizedPath
    }

    # Ensure UNC path starts with \\
    if (-not $normalizedPath.StartsWith('\\')) {
        $normalizedPath = '\\' + $normalizedPath
    }

    # Extract the share root (e.g., \\Mac\Home)
    $pathParts = $normalizedPath -split '\\' -ne ''
    if ($pathParts.Count -lt 2) {
        return $normalizedPath
    }

    $shareRoot = '\\' + ($pathParts[0..1] -join '\')

    # Find all mapped drives that match this UNC root
    $allMappedDrives = Get-PSDrive -PSProvider FileSystem | Where-Object {
        $_.DisplayRoot -and $_.DisplayRoot.TrimEnd('\').TrimEnd([char]0) -ieq $shareRoot.TrimEnd('\')
    }

    # Prefer the drive from $env:REPOSITORIES if it maps to the same share
    $mapped = $null
    $preferredRoot = $env:REPOSITORIES
    if ($preferredRoot -and $preferredRoot -match '^([A-Z]):') {
        $preferredDrive = $matches[1]
        $mapped = $allMappedDrives | Where-Object { $_.Name -eq $preferredDrive } | Select-Object -First 1
    }

    # If no match from the preferred root, prefer the current working directory's drive letter
    if (-not $mapped) {
        $currentDrive = (Get-Location).Drive.Name
        $mapped = $allMappedDrives | Where-Object { $_.Name -eq $currentDrive } | Select-Object -First 1
    }

    # If current drive doesn't match, use the first one alphabetically
    if (-not $mapped) {
        $mapped = $allMappedDrives | Sort-Object Name | Select-Object -First 1
    }

    if ($mapped) {
        # Replace the UNC share root with the mapped drive letter
        $relativePath = $normalizedPath.Substring($shareRoot.Length).TrimStart('\')
        return Join-Path "$($mapped.Name):" $relativePath
    }

    # No mapped drive found, return original path
    return $normalizedPath
}

# Helper function to convert branch names to safe folder names
function ConvertTo-SafeFolderName {
    <#
    .SYNOPSIS
        Converts a branch name to a safe folder name.

    .DESCRIPTION
        Sanitizes a Git branch name by replacing invalid file system characters with hyphens,
        removing leading/trailing hyphens and spaces, and collapsing multiple consecutive hyphens.

    .PARAMETER BranchName
        The branch name to sanitize.

    .EXAMPLE
        ConvertTo-SafeFolderName -BranchName "feature/add-new-feature"
        Returns "feature-add-new-feature"

    .OUTPUTS
        System.String
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param (
        [Parameter(Mandatory=$true)]
        [ValidateNotNullOrEmpty()]
        [string]$BranchName
    )

    # Replace invalid folder name characters with hyphens using compiled regex
    $safeName = $script:InvalidFolderCharsRegex.Replace($BranchName, '-')

    # Remove leading/trailing hyphens and spaces
    $safeName = $safeName.Trim('-').Trim()

    # Replace multiple consecutive hyphens with a single hyphen
    $safeName = $safeName -replace '-+', '-'

    return $safeName
}

# Helper function to get all available Git locations (repositories and worktrees)
function Get-GitLocations {
    <#
    .SYNOPSIS
        Gets all available Git repositories and worktrees.

    .DESCRIPTION
        Discovers all Git repositories and worktrees as immediate subfolders of the base
        path, plus the extra repositories listed in $env:GIT_EXTRA_LOCATIONS
        (semicolon-separated) and $env:PROFILE_HOME. Each location containing a .git entry
        is classified by its Type: Repository when .git is a directory, Worktree when
        .git is a file. Returns objects with Name (folder name), Path (full path), and
        Type properties, sorted by Name.

    .PARAMETER BasePath
        The base directory to search for Git repositories and worktrees. Defaults to
        $env:REPOSITORIES. If it is not set or the path does not exist, only the
        extra locations are returned.

    .EXAMPLE
        Get-GitLocations
        Returns all repositories and worktrees from the default location.

    .EXAMPLE
        Get-GitLocations -BasePath "C:\Projects"
        Returns all repositories and worktrees from C:\Projects.

    .OUTPUTS
        PSCustomObject[] - Array of objects with Name, Path, and Type properties.
    #>
    [CmdletBinding()]
    [OutputType([PSCustomObject[]])]
    param (
        [Parameter(Mandatory=$false)]
        [string]$BasePath = $env:REPOSITORIES
    )

    $locations = @(
        # Every subfolder of BasePath with a .git entry is a location: a directory
        # means a repository, a file means a worktree (worktrees are always created
        # as siblings of their repository in the same base path).
        if ($BasePath -and (Test-Path $BasePath)) {
            Get-ChildItem -Path $BasePath -Directory | ForEach-Object {
                $gitPath = Join-Path $_.FullName ".git"
                if (Test-Path $gitPath) {
                    $type = if (Test-Path $gitPath -PathType Container) { "Repository" } else { "Worktree" }
                    [PSCustomObject]@{ Name = $_.Name; Path = $_.FullName; Type = $type }
                }
            }
        }

        # Extra git repositories outside the base path, named by their folder
        foreach ($extraPath in @($env:GIT_EXTRA_LOCATIONS -split ';') + @($env:PROFILE_HOME)) {
            if (-not $extraPath) { continue }
            $gitPath = Join-Path $extraPath ".git"
            if (Test-Path $gitPath) {
                $type = if (Test-Path $gitPath -PathType Container) { "Repository" } else { "Worktree" }
                [PSCustomObject]@{ Name = Split-Path -Leaf $extraPath; Path = $extraPath; Type = $type }
            }
        }
    )

    $locations | Sort-Object Name -Unique
}

# Helper function to get the current repository's worktrees
function Get-GitWorktrees {
    <#
    .SYNOPSIS
        Gets the worktrees of the Git repository containing the current directory.

    .DESCRIPTION
        Runs 'git worktree list --porcelain' and parses the output into objects
        interchangeable with Get-GitLocations entries. The first entry (always the
        main worktree) is typed Repository; the rest are typed Worktree. Returns an
        empty array when git is unavailable or the current directory is not inside
        a git repository.

    .EXAMPLE
        Get-GitWorktrees
        Returns the current repository's worktrees, or an empty array outside a repository.

    .OUTPUTS
        PSCustomObject[] - Array of objects with Name, Path, Type, Branch, and Commit properties.
    #>
    [CmdletBinding()]
    [OutputType([PSCustomObject[]])]
    param ()

    if (-not (Get-Command git -ErrorAction SilentlyContinue)) {
        return @()
    }

    $worktreeOutput = git worktree list --porcelain 2>$null
    if ($LASTEXITCODE -ne 0) {
        return @()
    }

    $worktrees = @()
    $currentWorktree = @{}

    foreach ($line in $worktreeOutput) {
        if ($line -match '^worktree (.+)$') {
            if ($currentWorktree.Count -gt 0) {
                $worktrees += [PSCustomObject]$currentWorktree
                $currentWorktree = @{}
            }
            $currentWorktree['Path'] = $matches[1]
            # git reports paths with forward slashes; Split-Path handles both separators
            $currentWorktree['Name'] = Split-Path -Leaf $matches[1]
            $currentWorktree['Type'] = if ($worktrees.Count -eq 0) { 'Repository' } else { 'Worktree' }
        }
        elseif ($line -match '^HEAD (.+)$') {
            $currentWorktree['Commit'] = $matches[1].Substring(0, [Math]::Min(7, $matches[1].Length))
        }
        elseif ($line -match '^branch (.+)$') {
            # Extract just the branch name from refs/heads/branch-name
            $currentWorktree['Branch'] = $matches[1] -replace '^refs/heads/', ''
        }
        elseif ($line -match '^detached$') {
            $currentWorktree['Branch'] = '(detached HEAD)'
        }
    }

    # Add the last worktree
    if ($currentWorktree.Count -gt 0) {
        $worktrees += [PSCustomObject]$currentWorktree
    }

    return $worktrees
}

# Helper function to resolve a folder name or branch name to a git location
function Resolve-GitLocation {
    <#
    .SYNOPSIS
        Resolves a folder name or branch name to a Git repository or worktree.

    .DESCRIPTION
        Looks up a location by exact, case-insensitive match in this order: the folder
        name of a worktree in the current repository, the branch checked out in a worktree
        of the current repository, then the folder name of any known repository or worktree.
        A folder name takes precedence over a branch name. Branch lookup is scoped to the
        current repository's worktrees.

    .PARAMETER Name
        The folder name or branch name to resolve.

    .OUTPUTS
        System.Management.Automation.PSCustomObject - The matching location, or $null
        when nothing matches.
    #>
    [CmdletBinding()]
    [OutputType([PSCustomObject])]
    param (
        [Parameter(Mandatory)]
        [string]$Name
    )

    $worktrees = @(Get-GitWorktrees)

    $match = $worktrees | Where-Object { $_.Name -eq $Name } | Select-Object -First 1
    if ($match) { return $match }

    $match = $worktrees | Where-Object {
        $_.PSObject.Properties['Branch'] -and $_.Branch -and
        $_.Branch -ne '(detached HEAD)' -and $_.Branch -eq $Name
    } | Select-Object -First 1
    if ($match) { return $match }

    return Get-GitLocations | Where-Object { $_.Name -eq $Name } | Select-Object -First 1
}

# Function to switch directly to a Git repository or worktree by name
function Set-GitLocation {
    <#
    .SYNOPSIS
        Switches to a Git repository or worktree by folder name or branch name, or shows interactive menu.

    .DESCRIPTION
        Unified function for git navigation. When called with a name, switches directly
        to that repository or worktree using tab completion. When called without arguments,
        shows an interactive menu for selection.

        With -New or -Remove, creates or removes a worktree of the repository containing
        the current directory without prompting.

    .PARAMETER Name
        The folder name of the repository or worktree to switch to. A branch name
        checked out in one of the current repository's worktrees is also accepted;
        a folder name takes precedence when both match.
        Supports tab completion for available locations.
        If not provided, shows an interactive menu.

    .PARAMETER New
        Branch to create a worktree for. An existing branch is checked out; otherwise
        the branch is created from -From.

    .PARAMETER From
        Existing local branch that a new branch starts from. Defaults to the branch
        checked out in the main worktree. Not used when the -New branch already exists.

    .PARAMETER Folder
        Folder name for the new worktree, created beside the main worktree. Defaults to
        the repository folder name followed by the sanitized branch name.

    .PARAMETER NoInit
        Skips restoring the new worktree's dependencies.

    .PARAMETER NoSwitch
        Leaves the current directory unchanged after creating the worktree.

    .PARAMETER Remove
        Folder name or checked-out branch of the current repository's worktree to remove.
        A folder name takes precedence when both match. The main worktree cannot be removed.

    .PARAMETER Force
        Removes the worktree even when it has uncommitted changes.

    .EXAMPLE
        Set-GitLocation
        Shows the interactive menu to select a repository or worktree.

    .EXAMPLE
        Set-GitLocation my-repo
        Switches to the my-repo repository.

    .EXAMPLE
        Set-GitLocation my-repo-feature-branch
        Switches to the my-repo-feature-branch worktree.

    .EXAMPLE
        Set-GitLocation develop
        From inside any my-repo worktree, switches to the worktree with develop checked out.

    .EXAMPLE
        Set-GitLocation -New feature/login -From develop -NoSwitch
        Creates a worktree for feature/login, branched from develop, and stays in the
        current directory.

    .EXAMPLE
        Set-GitLocation -Remove feature/login -Force
        Removes the worktree that has feature/login checked out, discarding uncommitted changes.

    .NOTES
        Press Tab to autocomplete available repository and worktree names.
        Inside a repository with linked worktrees, completion lists only that
        repository and its worktrees; elsewhere it lists all known locations.
        Inside a repository, branch names checked out in its worktrees are also
        offered. The tooltip shows the full path for each option.

    .OUTPUTS
        None. Changes the current directory to the specified location.
    #>
    [CmdletBinding(DefaultParameterSetName='Switch')]
    [OutputType([void])]
    param (
        [Parameter(Mandatory=$false, Position=0, ParameterSetName='Switch')]
        [ArgumentCompleter({
            param($commandName, $parameterName, $wordToComplete, $commandAst, $fakeBoundParameters)

            # Inside a repo with linked worktrees, complete only that repo's worktrees;
            # with just the main checkout (or outside a repo), fall back to the full list
            $worktrees = @(Get-GitWorktrees)
            $locations = $worktrees
            if ($locations.Count -le 1) { $locations = Get-GitLocations }
            $locations | Where-Object { $_.Name -like "$wordToComplete*" } | ForEach-Object {
                $tooltip = "[$($_.Type)] $($_.Path)"  # Tooltip shows type and full path
                if ($_.PSObject.Properties['Branch'] -and $_.Branch) {
                    $tooltip += " ($($_.Branch))"
                }
                [System.Management.Automation.CompletionResult]::new(
                    $_.Name,
                    $_.Name,
                    'ParameterValue',
                    $tooltip
                )
            }

            # Branch names checked out in the current repository's worktrees
            $worktrees | Where-Object {
                $_.PSObject.Properties['Branch'] -and $_.Branch -and
                $_.Branch -ne '(detached HEAD)' -and
                $_.Branch -ne $_.Name -and
                $_.Branch -like "$wordToComplete*"
            } | ForEach-Object {
                [System.Management.Automation.CompletionResult]::new(
                    $_.Branch,
                    $_.Branch,
                    'ParameterValue',
                    "[Branch] $($_.Path) ($($_.Name))"
                )
            }
        })]
        [ValidateScript({
            if ([string]::IsNullOrWhiteSpace($_)) { return $true }
            if (Resolve-GitLocation -Name $_) { return $true }
            $locations = Get-GitLocations
            if (-not $locations -or $locations.Count -eq 0) {
                if ($env:REPOSITORIES) {
                    throw "No git locations found under $env:REPOSITORIES - is REPOSITORIES set correctly?"
                }
                else {
                    throw "REPOSITORIES is not set - cannot discover git locations."
                }
            }
            throw "Unknown git location or branch: $_. Use tab completion to see available options."
        })]
        [string]$Name,

        [Parameter(Mandatory=$true, ParameterSetName='New')]
        [ValidateNotNullOrEmpty()]
        [string]$New,

        [Parameter(ParameterSetName='New')]
        [ArgumentCompleter({
            param($commandName, $parameterName, $wordToComplete, $commandAst, $fakeBoundParameters)

            git branch --format='%(refname:short)' 2>$null |
                Where-Object { $_ -like "$wordToComplete*" } |
                ForEach-Object {
                    [System.Management.Automation.CompletionResult]::new($_, $_, 'ParameterValue', "[Branch] $_")
                }
        })]
        [ValidateNotNullOrEmpty()]
        [string]$From,

        [Parameter(ParameterSetName='New')]
        [ValidateNotNullOrEmpty()]
        [string]$Folder,

        [Parameter(ParameterSetName='New')]
        [switch]$NoInit,

        [Parameter(ParameterSetName='New')]
        [switch]$NoSwitch,

        [Parameter(Mandatory=$true, ParameterSetName='Remove')]
        [ArgumentCompleter({
            param($commandName, $parameterName, $wordToComplete, $commandAst, $fakeBoundParameters)

            # Linked worktrees only: the main worktree (first) cannot be removed
            Get-GitWorktrees | Select-Object -Skip 1 | ForEach-Object {
                if ($_.Name -like "$wordToComplete*") {
                    [System.Management.Automation.CompletionResult]::new(
                        $_.Name, $_.Name, 'ParameterValue', "[Worktree] $($_.Path)")
                }
                if ($_.PSObject.Properties['Branch'] -and $_.Branch -and
                    $_.Branch -ne '(detached HEAD)' -and
                    $_.Branch -ne $_.Name -and
                    $_.Branch -like "$wordToComplete*") {
                    [System.Management.Automation.CompletionResult]::new(
                        $_.Branch, $_.Branch, 'ParameterValue', "[Branch] $($_.Path) ($($_.Name))")
                }
            }
        })]
        [ValidateNotNullOrEmpty()]
        [string]$Remove,

        [Parameter(ParameterSetName='Remove')]
        [switch]$Force
    )

    if ($PSCmdlet.ParameterSetName -ne 'Switch') {
        $worktrees = @(Get-GitWorktrees)
        if ($worktrees.Count -eq 0) {
            Write-Error "Not in a git repository. Run this from inside the repository whose worktrees you want to change."
            return
        }

        if ($PSCmdlet.ParameterSetName -eq 'New') {
            # No confirmation prompts from any cmdlet run while creating the worktree
            $ConfirmPreference = 'None'

            $createArgs = @{
                BaseWorktree   = $worktrees[0]
                RepositoryRoot = ConvertTo-MappedPath -InputPath $worktrees[0].Path
                Branch         = $New
                NoInit         = $NoInit
                NoSwitch       = $NoSwitch
            }
            if ($From) { $createArgs['BaseBranch'] = $From }
            if ($Folder) { $createArgs['Folder'] = $Folder }
            New-GitWorktree @createArgs
            return
        }

        # A folder name takes precedence over a branch name
        $removeIndex = -1
        for ($i = 0; $i -lt $worktrees.Count; $i++) {
            if ($worktrees[$i].Name -eq $Remove) { $removeIndex = $i; break }
        }
        for ($i = 0; $removeIndex -lt 0 -and $i -lt $worktrees.Count; $i++) {
            $wt = $worktrees[$i]
            if ($wt.PSObject.Properties['Branch'] -and $wt.Branch -and
                $wt.Branch -ne '(detached HEAD)' -and $wt.Branch -eq $Remove) {
                $removeIndex = $i
            }
        }
        if ($removeIndex -lt 0) {
            Write-Error "No worktree of this repository matches folder or branch: $Remove"
            return
        }

        Remove-GitWorktree -SelectedWorktree $worktrees[$removeIndex] -AllWorktrees $worktrees `
            -SelectedIndex $removeIndex -NoPrompt -Force:$Force
        return
    }

    # If no name provided, show interactive menu
    if ([string]::IsNullOrWhiteSpace($Name)) {
        Select-GitWorktree
        return
    }

    $location = Resolve-GitLocation -Name $Name

    if (-not $location) {
        Write-Error "Location not found: $Name"
        return
    }

    $targetPath = ConvertTo-MappedPath -InputPath $location.Path
    Set-Location $targetPath

    # Approve dotenv directory
    try {
        if (Get-Command Approve-DotenvDir -ErrorAction SilentlyContinue) {
            Approve-DotenvDir -Path $targetPath -ErrorAction SilentlyContinue | Out-Null
            Write-Verbose "Approved dotenv directory: $targetPath"
        }
    }
    catch {
        Write-Debug "Could not approve dotenv directory '$targetPath': $_"
    }

    Write-Host "Switched to: " -NoNewline -ForegroundColor Green
    Write-Host "$targetPath" -ForegroundColor White

    # Show branch info
    try {
        $branch = git branch --show-current 2>$null
        if ($LASTEXITCODE -eq 0 -and $branch) {
            Write-Host "Branch: " -NoNewline -ForegroundColor Gray
            Write-Host "$branch" -ForegroundColor Green
        }
    }
    catch {
        Write-Debug "Could not get branch info: $_"
    }
}

# Function to display an interactive menu with arrow key navigation
function Show-InteractiveMenu {
    <#
    .SYNOPSIS
        Displays an interactive menu with arrow key navigation.

    .DESCRIPTION
        Shows a terminal-based menu allowing users to navigate with arrow keys, select items
        with Enter, cancel with Esc, and optionally create/remove items with +/- keys.

    .PARAMETER Items
        Array of menu items to display. Each item should have a 'Display' property.

    .PARAMETER Title
        Title to display above the menu. Default is "Select an option:".

    .PARAMETER DefaultIndex
        Index of the initially selected item. Default is 0.

    .PARAMETER EnableWorktreeOps
        Enable worktree operations (+ to create, - to remove). Default is $false.

    .EXAMPLE
        $items = @(
            [PSCustomObject]@{ Display = "Option 1"; Value = 1 }
            [PSCustomObject]@{ Display = "Option 2"; Value = 2 }
        )
        $selection = Show-InteractiveMenu -Items $items -Title "Choose:"

    .OUTPUTS
        System.Int32 - Returns the selected index, or -1 if cancelled, -2 for create new,
        or -(1000 + index) for remove operation.
    #>
    [CmdletBinding()]
    [OutputType([int])]
    param (
        [Parameter(Mandatory=$true)]
        [ValidateNotNull()]
        [ValidateCount(1, [int]::MaxValue)]
        [array]$Items,

        [Parameter(Mandatory=$false)]
        [string]$Title = "Select an option:",

        [Parameter(Mandatory=$false)]
        [ValidateRange(0, [int]::MaxValue)]
        [int]$DefaultIndex = 0,

        [Parameter(Mandatory=$false)]
        [bool]$EnableWorktreeOps = $false
    )

    $selectedIndex = [int]$DefaultIndex
    $totalItems = $Items.Count
    $lastDisplayLines = 0  # Initialize explicitly

    # Save original cursor state and hide cursor during menu display
    $originalCursorVisible = [Console]::CursorVisible
    [Console]::CursorVisible = $false

    try {
        while ($true) {
            # Clear the menu area (move cursor up and clear lines)
            if ($lastDisplayLines -gt 0) {
                for ($i = 0; $i -lt $lastDisplayLines; $i++) {
                    Write-Host "`r$(' ' * [Console]::WindowWidth)" -NoNewline
                    [Console]::SetCursorPosition(0, [Console]::CursorTop - 1)
                }
                [Console]::SetCursorPosition(0, [Console]::CursorTop)
            }

            # Display title
            Write-Host $Title -ForegroundColor Cyan
            $displayLines = 1

            # Display menu items
            for ($i = 0; $i -lt $totalItems; $i++) {
                $item = $Items[$i]
                $prefix = if ($i -eq $selectedIndex) { ">" } else { " " }

                if ($i -eq $selectedIndex) {
                    Write-Host "$prefix [$i] " -NoNewline -ForegroundColor Yellow
                    Write-Host "$($item.Display)" -ForegroundColor Black -BackgroundColor White
                } else {
                    Write-Host "$prefix [$i] $($item.Display)" -ForegroundColor Gray
                }
                $displayLines++
            }

            # Display help text
            if ($EnableWorktreeOps) {
                Write-Host "`nUse Arrow Keys to navigate, Enter to select, + to create new, - to remove, Esc to cancel" -ForegroundColor DarkGray
            } else {
                Write-Host "`nUse Arrow Keys to navigate, Enter to select, Esc to cancel" -ForegroundColor DarkGray
            }
            $displayLines += 2

            $lastDisplayLines = $displayLines

            # Read key input
            $key = $host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")

            switch ($key.VirtualKeyCode) {
                38 {  # Up Arrow
                    $selectedIndex = if ($selectedIndex -gt 0) { $selectedIndex - 1 } else { $totalItems - 1 }
                }
                40 {  # Down Arrow
                    $selectedIndex = if ($selectedIndex -lt ($totalItems - 1)) { $selectedIndex + 1 } else { 0 }
                }
                13 {  # Enter
                    [Console]::CursorVisible = $originalCursorVisible
                    return $selectedIndex
                }
                27 {  # Escape
                    [Console]::CursorVisible = $originalCursorVisible
                    return $script:MENU_CANCELLED
                }
                107 {  # Numpad Plus (+) - Create new worktree
                    if ($EnableWorktreeOps) {
                        [Console]::CursorVisible = $originalCursorVisible
                        return $script:MENU_CREATE_NEW
                    }
                }
                187 {  # Equals key (Shift + = makes +) - Create new worktree
                    if ($EnableWorktreeOps) {
                        [Console]::CursorVisible = $originalCursorVisible
                        return $script:MENU_CREATE_NEW
                    }
                }
                189 {  # Minus key (-) - Remove worktree
                    if ($EnableWorktreeOps) {
                        [Console]::CursorVisible = $originalCursorVisible
                        return $script:MENU_REMOVE_OFFSET - $selectedIndex
                    }
                }
                109 {  # Numpad Minus (-) - Remove worktree
                    if ($EnableWorktreeOps) {
                        [Console]::CursorVisible = $originalCursorVisible
                        return $script:MENU_REMOVE_OFFSET - $selectedIndex
                    }
                }
                default {
                    # Get the character
                    $char = $key.Character

                    # Check for '+' character FIRST (highest priority) - Create new worktree
                    if ($EnableWorktreeOps -and $char -eq '+') {
                        [Console]::CursorVisible = $originalCursorVisible
                        return $script:MENU_CREATE_NEW
                    }
                    # Check for '-' character - Remove worktree
                    elseif ($EnableWorktreeOps -and $char -eq '-') {
                        [Console]::CursorVisible = $originalCursorVisible
                        return $script:MENU_REMOVE_OFFSET - $selectedIndex
                    }
                    # Check for 'c' or 'C' to cancel
                    elseif ($char -eq 'c' -or $char -eq 'C') {
                        [Console]::CursorVisible = $originalCursorVisible
                        return $script:MENU_CANCELLED
                    }
                    # Check if it's a numeric hotkey (0-9)
                    elseif ($char -match '^\d$') {
                        $hotkeyIndex = [int]$char
                        if ($hotkeyIndex -ge 0 -and $hotkeyIndex -lt $totalItems) {
                            [Console]::CursorVisible = $originalCursorVisible
                            return $hotkeyIndex
                        }
                    }
                    # Check if it's a letter hotkey (a-z for indices 10+)
                    elseif ($char -match '^[a-z]$') {
                        $hotkeyIndex = 10 + ([int][char]$char - 97)
                        if ($hotkeyIndex -ge 0 -and $hotkeyIndex -lt $totalItems) {
                            [Console]::CursorVisible = $originalCursorVisible
                            return $hotkeyIndex
                        }
                    }
                }
            }
        }
    }
    finally {
        # Always restore original cursor visibility
        [Console]::CursorVisible = $originalCursorVisible
    }
}

# Function to list and select from available Git repositories
function Select-GitRepository {
    <#
    .SYNOPSIS
        Lists and allows selection from available Git repositories.

    .DESCRIPTION
        Searches for Git repositories (excluding worktrees) in the specified base path and
        presents an interactive menu for selection. Switches to the selected repository and
        shows current branch information.

    .PARAMETER BasePath
        The base directory to search for Git repositories. Defaults to $env:REPOSITORIES.

    .EXAMPLE
        Select-GitRepository
        Searches for repositories in the default location.

    .EXAMPLE
        Select-GitRepository -BasePath "C:\Projects"
        Searches for repositories in C:\Projects.

    .OUTPUTS
        None. Changes the current directory to the selected repository.
    #>
    [CmdletBinding()]
    [OutputType([void])]
    param (
        [Parameter(Mandatory=$false)]
        [string]$BasePath = $env:REPOSITORIES
    )

    # Check if a base path could be resolved at all
    if (-not $BasePath) {
        Write-Error "REPOSITORIES is not set - cannot locate git repositories."
        return
    }

    # Check if base path exists
    if (-not (Test-Path $BasePath)) {
        Write-Error "Base path does not exist: $BasePath"
        return
    }

    # Find all main repositories (worktrees are excluded)
    Write-Host "`nSearching for Git repositories in $BasePath..." -ForegroundColor Cyan
    $gitRepos = Get-GitLocations -BasePath $BasePath | Where-Object Type -eq 'Repository'

    if ($gitRepos.Count -eq 0) {
        Write-Error "No Git repositories found in $BasePath"
        return
    }

    # Display header
    Write-Host "`nAvailable Git Repositories:" -ForegroundColor Cyan
    Write-Host ("=" * 80) -ForegroundColor Cyan

    # Build menu items
    $menuItems = @()
    for ($i = 0; $i -lt $gitRepos.Count; $i++) {
        $repo = $gitRepos[$i]
        $displayPath = $repo.Path

        # Try to get current branch for this repo
        $branch = ""
        try {
            # Approve dotenv directories before Push-Location to prevent warnings
            try {
                if (Get-Command Approve-DotenvDir -ErrorAction SilentlyContinue) {
                    # Approve the repository directory
                    Approve-DotenvDir -Path $repo.Path -ErrorAction SilentlyContinue | Out-Null

                    # Also approve any worktrees of this repository
                    $wtOutput = git -C $repo.Path worktree list --porcelain 2>$null
                    if ($LASTEXITCODE -eq 0 -and $wtOutput) {
                        foreach ($wtLine in $wtOutput) {
                            if ($wtLine -match '^worktree (.+)$') {
                                Approve-DotenvDir -Path $matches[1] -ErrorAction SilentlyContinue | Out-Null
                            }
                        }
                    }
                }
            }
            catch {
                Write-Debug "Could not approve dotenv directories for '$($repo.Path)': $_"
            }

            Push-Location $repo.Path
            $branchOutput = git branch --show-current 2>$null
            $gitExitCode = $LASTEXITCODE
            if ($gitExitCode -eq 0 -and $branchOutput) {
                $branch = $branchOutput
            }
        }
        catch {
            Write-Debug "Failed to get branch for $($repo.Path): $_"
        }
        finally {
            if ((Get-Location -Stack -ErrorAction SilentlyContinue).Count -gt 0) {
                Pop-Location
            }
        }

        # Display formatted information
        Write-Host "[$i] " -NoNewline -ForegroundColor Yellow
        Write-Host "$($repo.Name)" -ForegroundColor White
        Write-Host "    Path: " -NoNewline -ForegroundColor Gray
        Write-Host "$displayPath" -ForegroundColor DarkGray
        if ($branch) {
            Write-Host "    Branch: " -NoNewline -ForegroundColor Gray
            Write-Host "$branch" -ForegroundColor Green
        }

        # Create menu item for interactive selection
        $branchInfo = if ($branch) { " - Branch: $branch" } else { "" }
        $menuItems += [PSCustomObject]@{
            Display = "$($repo.Name)$branchInfo"
            Index = $i
            Repository = $repo
        }
    }

    Write-Host ("=" * 80) -ForegroundColor Cyan
    Write-Host ""

    # Use interactive menu for selection
    $selection = Show-InteractiveMenu -Items $menuItems -Title "Select a repository:" -DefaultIndex 0

    # Handle Cancel
    if ($selection -eq $script:MENU_CANCELLED) {
        Write-Host "Cancelled" -ForegroundColor Yellow
        return
    }

    # Switch to selected repository
    $selectedRepo = $gitRepos[$selection]
    $targetPath = $selectedRepo.Path

    Set-Location $targetPath
    Write-Host "`nSwitched to: " -NoNewline -ForegroundColor Green
    Write-Host "$targetPath" -ForegroundColor White

    # Approve dotenv directory for this repository
    try {
        if (Get-Command Approve-DotenvDir -ErrorAction SilentlyContinue) {
            Approve-DotenvDir -Path $targetPath -ErrorAction SilentlyContinue | Out-Null
            Write-Verbose "Approved dotenv directory: $targetPath"
        }
    }
    catch {
        Write-Debug "Could not approve dotenv directory '$targetPath': $_"
    }

    # Show current branch if available
    try {
        $branch = git branch --show-current 2>$null
        $gitExitCode = $LASTEXITCODE
        if ($gitExitCode -eq 0 -and $branch) {
            Write-Host "Branch: " -NoNewline -ForegroundColor Gray
            Write-Host "$branch" -ForegroundColor Green
        }
    }
    catch {
        Write-Debug "Could not get branch info: $_"
    }
}

# Function to initialize a git worktree with dependencies
function Initialize-GitWorktree {
    <#
    .SYNOPSIS
        Initializes a Git worktree by restoring all project dependencies.

    .DESCRIPTION
        Automatically detects and restores various project dependencies including:
        - .NET local tools (dotnet tool restore)
        - Paket dependencies (dotnet paket restore)
        - NuGet packages (dotnet restore)
        - NPM packages (npm install)

    .PARAMETER WorktreePath
        The path to the worktree to initialize.

    .EXAMPLE
        Initialize-GitWorktree -WorktreePath "C:\Projects\MyRepo-feature"
        Initializes all dependencies for the specified worktree.

    .OUTPUTS
        None. Displays status messages during initialization.
    #>
    [CmdletBinding()]
    [OutputType([void])]
    param (
        [Parameter(Mandatory=$true)]
        [ValidateNotNullOrEmpty()]
        [ValidateScript({ Test-Path $_ -PathType Container })]
        [string]$WorktreePath
    )

    Write-Host "`n" -NoNewline
    Write-Host ("=" * 80) -ForegroundColor Cyan
    Write-Host "Initializing Worktree Dependencies" -ForegroundColor Cyan
    Write-Host ("=" * 80) -ForegroundColor Cyan
    Write-Host ""

    $originalLocation = Get-Location

    try {
        Set-Location $WorktreePath

        $hasErrors = $false

        # 1. Restore .NET tools
        if (Test-Path ".config/dotnet-tools.json") {
            Write-Host "🔧 Restoring .NET tools..." -ForegroundColor Cyan
            try {
                $output = dotnet tool restore 2>&1
                $exitCode = $LASTEXITCODE
                if ($exitCode -eq 0) {
                    Write-Host "✅ Restored .NET tools" -ForegroundColor Green
                    Write-Verbose ($output | Out-String)
                } else {
                    Write-Host "⚠️  Warning: dotnet tool restore failed (exit code: $exitCode)" -ForegroundColor Yellow
                    Write-Verbose ($output | Out-String)
                    $hasErrors = $true
                }
            }
            catch {
                Write-Host "⚠️  Warning: Failed to restore .NET tools: $_" -ForegroundColor Yellow
                $hasErrors = $true
            }
        }

        # 2. Restore Paket dependencies
        if ((Test-Path "paket.dependencies") -or (Test-Path ".paket")) {
            Write-Host "🔧 Restoring Paket dependencies..." -ForegroundColor Cyan
            try {
                $output = dotnet paket restore 2>&1
                $exitCode = $LASTEXITCODE
                if ($exitCode -eq 0) {
                    Write-Host "✅ Restored Paket dependencies" -ForegroundColor Green
                    Write-Verbose ($output | Out-String)
                } else {
                    Write-Host "⚠️  Warning: dotnet paket restore failed (exit code: $exitCode)" -ForegroundColor Yellow
                    Write-Verbose ($output | Out-String)
                    $hasErrors = $true
                }
            }
            catch {
                Write-Host "⚠️  Warning: Failed to restore Paket dependencies: $_" -ForegroundColor Yellow
                $hasErrors = $true
            }
        }

        # 3. Restore solution/NuGet packages
        $solutionFiles = Get-ChildItem -Path . -Filter "*.sln" -File
        if ($solutionFiles.Count -gt 0) {
            $solutionName = $solutionFiles[0].Name
            Write-Host "🔧 Restoring solution: $solutionName..." -ForegroundColor Cyan
            try {
                $output = dotnet restore $solutionName 2>&1
                $exitCode = $LASTEXITCODE
                if ($exitCode -eq 0) {
                    Write-Host "✅ Restored solution packages" -ForegroundColor Green
                    Write-Verbose ($output | Out-String)
                } else {
                    Write-Host "⚠️  Warning: dotnet restore failed (exit code: $exitCode)" -ForegroundColor Yellow
                    Write-Verbose ($output | Out-String)
                    $hasErrors = $true
                }
            }
            catch {
                Write-Host "⚠️  Warning: Failed to restore solution: $_" -ForegroundColor Yellow
                $hasErrors = $true
            }
        }

        # 4. Install npm dependencies (for websites)
        if (Test-Path "package.json") {
            Write-Host "🔧 Installing npm dependencies..." -ForegroundColor Cyan
            try {
                $output = npm install 2>&1
                $exitCode = $LASTEXITCODE
                if ($exitCode -eq 0) {
                    Write-Host "✅ Installed npm dependencies" -ForegroundColor Green
                    Write-Verbose ($output | Out-String)
                } else {
                    Write-Host "⚠️  Warning: npm install failed (exit code: $exitCode)" -ForegroundColor Yellow
                    Write-Verbose ($output | Out-String)
                    $hasErrors = $true
                }
            }
            catch {
                Write-Host "⚠️  Warning: Failed to install npm dependencies: $_" -ForegroundColor Yellow
                $hasErrors = $true
            }
        }

        Write-Host ""
        if (-not $hasErrors) {
            Write-Host "✅ All dependencies initialized successfully!" -ForegroundColor Green
        } else {
            Write-Host "⚠️  Initialization completed with some warnings" -ForegroundColor Yellow
        }
        Write-Host ""
    }
    finally {
        Set-Location $originalLocation
    }
}

# Helper: fetch and fast-forward the source branch before creating a worktree
function Update-SourceBranchFromOrigin {
    [CmdletBinding()]
    [OutputType([bool])]
    param (
        [Parameter(Mandatory=$true)]
        [ValidateNotNullOrEmpty()]
        [string]$RepositoryRoot,

        [Parameter(Mandatory=$true)]
        [ValidateNotNullOrEmpty()]
        [string]$BranchName,

        # Output of Get-GitWorktrees for this repository; read from RepositoryRoot when omitted
        [Parameter(Mandatory=$false)]
        [array]$Worktrees
    )

    Write-Host "Fetching origin..." -ForegroundColor Cyan
    git -C "$RepositoryRoot" fetch origin 2>&1 | Out-Null
    if ($LASTEXITCODE -ne 0) {
        Write-Warning "git fetch origin failed — cannot verify source branch is current."
        return $false
    }

    # Check whether origin/<branch> exists
    git -C "$RepositoryRoot" rev-parse --verify --quiet "refs/remotes/origin/$BranchName" 2>&1 | Out-Null
    if ($LASTEXITCODE -ne 0) {
        Write-Host "Branch '$BranchName' has no origin counterpart — proceeding without sync." -ForegroundColor DarkGray
        return $true
    }

    # origin/<branch> exists: determine relationship.
    # exit 0 means origin IS an ancestor of local → local is equal-to or strictly ahead of origin.
    git -C "$RepositoryRoot" merge-base --is-ancestor "refs/remotes/origin/$BranchName" $BranchName 2>&1 | Out-Null
    $originIsAncestorOfLocal = $LASTEXITCODE -eq 0

    if ($originIsAncestorOfLocal) {
        Write-Host "Source branch '$BranchName' is up-to-date with origin." -ForegroundColor Green
        return $true
    }

    # exit 0 means local IS an ancestor of origin → local is strictly behind.
    git -C "$RepositoryRoot" merge-base --is-ancestor $BranchName "refs/remotes/origin/$BranchName" 2>&1 | Out-Null
    $localIsAncestorOfOrigin = $LASTEXITCODE -eq 0

    if ($localIsAncestorOfOrigin) {
        Write-Host "Fast-forwarding '$BranchName' to origin/$BranchName..." -ForegroundColor Cyan
        if (-not $Worktrees) {
            Push-Location -LiteralPath $RepositoryRoot
            try { $Worktrees = @(Get-GitWorktrees) }
            finally { Pop-Location }
        }

        # A merge moves whatever a worktree has checked out, so it has to run where the branch is.
        # Without a worktree list, RepositoryRoot is assumed to have the branch checked out.
        $holder = $Worktrees | Where-Object { $_.Branch -ceq $BranchName } | Select-Object -First 1
        if ($holder -or -not $Worktrees) {
            $mergePath = if ($holder) { $holder.Path } else { $RepositoryRoot }
            git -C "$mergePath" merge --ff-only "origin/$BranchName" 2>&1 | Out-Null
            $failureHint = "The working tree at '$mergePath' may have uncommitted changes in the way."
        }
        else {
            # Not checked out anywhere: update the ref itself; git refuses a non-fast-forward
            git -C "$RepositoryRoot" fetch . "refs/remotes/origin/${BranchName}:refs/heads/$BranchName" 2>&1 | Out-Null
            $failureHint = "A rebase or bisect of the branch may be in progress in a worktree."
        }
        if ($LASTEXITCODE -eq 0) {
            Write-Host "Source branch '$BranchName' fast-forwarded to origin." -ForegroundColor Green
            return $true
        }
        Write-Warning "Could not fast-forward '$BranchName' to origin/$BranchName. $failureHint"
        return $false
    }

    # Neither is ancestor of the other: diverged
    Write-Warning "Branch '$BranchName' has diverged from origin/$BranchName. Resolve divergence before creating a worktree."
    return $false
}

# Helper: revert npm-induced package-lock.json changes so the new worktree starts clean
function Reset-WorktreeLockFile {
    [CmdletBinding()]
    [OutputType([void])]
    param (
        [Parameter(Mandatory=$true)]
        [ValidateNotNullOrEmpty()]
        [string]$WorktreePath
    )

    # Single-quoted glob so git (not PowerShell) expands it; catches root and sub-folder lock files.
    # Stderr is intentionally not merged so warning lines don't appear as file paths.
    $statusOutput = git -C "$WorktreePath" status --porcelain -- '*package-lock.json'
    if ($LASTEXITCODE -ne 0) {
        Write-Warning "git status failed in new worktree — skipping lock-file revert."
        return
    }
    if (-not $statusOutput) {
        return
    }

    $reverted = $false
    foreach ($line in $statusOutput) {
        if ($line.Length -lt 3) { continue }
        $filePath = $line.Substring(3).Trim()
        git -C "$WorktreePath" checkout -- "$filePath" 2>&1 | Out-Null
        if ($LASTEXITCODE -eq 0) {
            $reverted = $true
        } else {
            Write-Warning "Could not revert '$filePath' in new worktree — continuing anyway."
        }
    }

    if ($reverted) {
        Write-Host "Reverted package-lock.json to match source branch." -ForegroundColor Green
    }
}

# Function to create a new git worktree
function New-GitWorktree {
    <#
    .SYNOPSIS
        Creates a new Git worktree from a base worktree.

    .DESCRIPTION
        Creates a new Git worktree with a new or existing branch, prompting for the
        branch and folder names unless -Branch is given. Automatically copies
        configuration files (.env, CLAUDE.md, .claude) and initializes project
        dependencies in the new worktree.

    .PARAMETER BaseWorktree
        The base worktree object containing branch information.

    .PARAMETER RepositoryRoot
        The root path of the Git repository.

    .PARAMETER Branch
        Branch for the worktree. An existing branch is checked out; otherwise it is
        created from the base branch. When given, nothing is prompted for.

    .PARAMETER BaseBranch
        Existing local branch to create a new branch from, in place of the branch of
        BaseWorktree.

    .PARAMETER Folder
        Folder name for the worktree. Path separators and '..' are rejected.

    .PARAMETER NoInit
        Skips dependency initialization and the lock-file revert that follows it.

    .PARAMETER NoSwitch
        Leaves the current directory unchanged.

    .EXAMPLE
        New-GitWorktree -BaseWorktree $worktree -RepositoryRoot "C:\Projects\MyRepo"
        Creates a new worktree based on the specified base worktree.

    .EXAMPLE
        New-GitWorktree -BaseWorktree $worktree -RepositoryRoot "C:\Projects\MyRepo" -Branch feature/login
        Creates a worktree for feature/login without prompting.

    .OUTPUTS
        None. Creates a new worktree directory and, without -NoSwitch, switches to it.
    #>
    [CmdletBinding()]
    [OutputType([void])]
    param (
        [Parameter(Mandatory=$true)]
        [ValidateNotNull()]
        [PSCustomObject]$BaseWorktree,

        [Parameter(Mandatory=$true)]
        [ValidateNotNullOrEmpty()]
        [ValidateScript({ Test-Path $_ -PathType Container })]
        [string]$RepositoryRoot,

        [Parameter(Mandatory=$false)]
        [ValidateNotNullOrEmpty()]
        [string]$Branch,

        [Parameter(Mandatory=$false)]
        [ValidateNotNullOrEmpty()]
        [string]$BaseBranch,

        [Parameter(Mandatory=$false)]
        [ValidateNotNullOrEmpty()]
        [string]$Folder,

        [switch]$NoInit,

        [switch]$NoSwitch
    )

    Write-Host "`n" -NoNewline
    Write-Host ("=" * 80) -ForegroundColor Cyan
    Write-Host "Create New Git Worktree" -ForegroundColor Cyan
    Write-Host ("=" * 80) -ForegroundColor Cyan

    # Get base branch
    if ($BaseBranch) {
        git -C "$RepositoryRoot" show-ref --verify --quiet "refs/heads/$BaseBranch"
        if ($LASTEXITCODE -ne 0) {
            Write-Error "Base branch is not a local branch: $BaseBranch"
            return
        }
    }
    $sourceBranch = if ($BaseBranch) { $BaseBranch } else { $BaseWorktree.Branch }
    if (-not $sourceBranch -or $sourceBranch -eq '(detached HEAD)') {
        Write-Error "Cannot create a new worktree from a detached HEAD. Please checkout a branch first using: git checkout <branch-name>"
        return
    }

    Write-Host "Base branch: " -NoNewline -ForegroundColor Gray
    Write-Host "$sourceBranch" -ForegroundColor Green
    Write-Host ""

    # Ensure the source branch is current with origin before creating the worktree.
    # Also causes the subsequent git branch -a check to see fresh remote refs.
    $syncOk = Update-SourceBranchFromOrigin -RepositoryRoot $RepositoryRoot -BranchName $sourceBranch -Worktrees @(Get-GitWorktrees)
    if (-not $syncOk) {
        Write-Error "Aborting worktree creation: source branch '$sourceBranch' could not be synced with origin."
        return
    }
    Write-Host ""

    # Prompt for the new branch name unless one was passed
    $newBranch = if ($Branch) { $Branch } else { Read-Host "Enter new branch name" }
    if ([string]::IsNullOrWhiteSpace($newBranch)) {
        Write-Host "Cancelled: No branch name provided" -ForegroundColor Yellow
        return
    }

    # Check if branch already exists
    $branchExists = $false
    try {
        $existingBranches = git -C "$RepositoryRoot" branch -a 2>&1
        $gitExitCode = $LASTEXITCODE
        if ($gitExitCode -eq 0) {
            $branchMatch = $existingBranches | Where-Object {
                $_ -match "^\s*[*+]?\s*$([regex]::Escape($newBranch))$" -or
                $_ -match "remotes/.+/$([regex]::Escape($newBranch))$"
            }
            if ($branchMatch) {
                $branchExists = $true
                Write-Host "Branch '$newBranch' already exists. Will create worktree for existing branch." -ForegroundColor Yellow
                if ($BaseBranch) {
                    Write-Host "Base branch '$BaseBranch' is not used for an existing branch." -ForegroundColor Yellow
                }
            }
        }
    }
    catch {
        Write-Debug "Could not verify if branch exists: $_"
    }

    # Generate default folder name from sanitized branch name, prefixed with repo name
    $repoFolderName = Split-Path -Leaf $RepositoryRoot
    $safeBranchName = ConvertTo-SafeFolderName -BranchName $newBranch
    $defaultFolderName = "$repoFolderName-$safeBranchName"
    Write-Host "Default folder name: " -NoNewline -ForegroundColor Gray
    Write-Host "$defaultFolderName" -ForegroundColor DarkGray
    Write-Host ""

    # Prompt for the folder name unless it or the branch was passed
    $folderNameInput = if ($Folder) { $Folder }
                       elseif (-not $Branch) { Read-Host "Enter folder name (press Enter to use default)" }
    $folderName = if ([string]::IsNullOrWhiteSpace($folderNameInput)) {
        $defaultFolderName
    } else {
        # Path injection protection: no path separators or traversal sequences
        if ($script:PathTraversalRegex.IsMatch($folderNameInput)) {
            Write-Error "Folder name cannot contain path separators or '..' sequences"
            return
        }
        # Sanitize through safe folder name function
        ConvertTo-SafeFolderName -BranchName $folderNameInput
    }

    # Determine parent directory (same directory as the repository root)
    $parentDir = Split-Path -Parent $RepositoryRoot
    $newWorktreePath = Join-Path $parentDir $folderName

    # Convert to mapped path if applicable
    $displayPath = ConvertTo-MappedPath -InputPath $newWorktreePath

    Write-Host ""
    Write-Host "Creating worktree:" -ForegroundColor Cyan
    Write-Host "  Branch: " -NoNewline -ForegroundColor Gray
    Write-Host "$newBranch" -ForegroundColor White
    Write-Host "  Path: " -NoNewline -ForegroundColor Gray
    Write-Host "$displayPath" -ForegroundColor White
    if (-not $branchExists) {
        Write-Host "  From: " -NoNewline -ForegroundColor Gray
        Write-Host "$sourceBranch" -ForegroundColor Green
    }
    Write-Host ""

    # Create the worktree (let git handle path conflicts)
    try {
        if ($branchExists) {
            # Branch exists, checkout existing branch
            $output = git -C "$RepositoryRoot" worktree add $newWorktreePath $newBranch 2>&1
        } else {
            # Branch doesn't exist, create new branch from base
            $output = git -C "$RepositoryRoot" worktree add -b $newBranch $newWorktreePath $sourceBranch 2>&1
        }

        $gitExitCode = $LASTEXITCODE
        if ($gitExitCode -ne 0) {
            if ($output -match 'already exists') {
                Write-Error "Folder already exists at: $displayPath"
            } else {
                Write-Error "Failed to create worktree: $output"
            }
            return
        }

        Write-Host "Worktree created successfully!" -ForegroundColor Green
        Write-Host ""

        # Copy .env file from base worktree if it exists
        $baseEnvFile = Join-Path $RepositoryRoot ".env"
        $newEnvFile = Join-Path $newWorktreePath ".env"

        if (Test-Path $baseEnvFile) {
            try {
                Copy-Item -Path $baseEnvFile -Destination $newEnvFile -Force
                Write-Host "Copied .env file to new worktree" -ForegroundColor Green
            }
            catch {
                Write-Warning "Could not copy .env file: $_"
            }
        }

        # Copy CLAUDE.md from base worktree if it exists
        $baseClaudeMd = Join-Path $RepositoryRoot "CLAUDE.md"
        $newClaudeMd = Join-Path $newWorktreePath "CLAUDE.md"

        if (Test-Path $baseClaudeMd) {
            try {
                Copy-Item -Path $baseClaudeMd -Destination $newClaudeMd -Force
                Write-Host "Copied CLAUDE.md to new worktree" -ForegroundColor Green
            }
            catch {
                Write-Warning "Could not copy CLAUDE.md: $_"
            }
        }

        # Copy .claude directory from base worktree if it exists
        $baseClaudeDir = Join-Path $RepositoryRoot ".claude"
        $newClaudeDir = Join-Path $newWorktreePath ".claude"

        if (Test-Path $baseClaudeDir) {
            try {
                Copy-Item -Path $baseClaudeDir -Destination $newClaudeDir -Recurse -Force
                Write-Host "Copied .claude directory to new worktree" -ForegroundColor Green
            }
            catch {
                Write-Warning "Could not copy .claude directory: $_"
            }
        }

        # Approve dotenv directory for the new worktree
        try {
            if (Get-Command Approve-DotenvDir -ErrorAction SilentlyContinue) {
                $mappedPath = ConvertTo-MappedPath -InputPath $newWorktreePath
                Approve-DotenvDir -Path $mappedPath -ErrorAction SilentlyContinue | Out-Null
                Write-Verbose "Approved dotenv directory: $mappedPath"
            }
        }
        catch {
            Write-Debug "Could not approve dotenv directory '$mappedPath': $_"
        }

        if (-not $NoInit) {
            # Initialize the worktree with dependencies
            Initialize-GitWorktree -WorktreePath $displayPath

            # Revert any package-lock.json churn introduced by npm install
            Reset-WorktreeLockFile -WorktreePath $displayPath
        }

        if (-not $NoSwitch) {
            # Switch to the new worktree
            Set-Location $displayPath
            Write-Host "Switched to: " -NoNewline -ForegroundColor Green
            Write-Host "$displayPath" -ForegroundColor White
            Write-Host "Branch: " -NoNewline -ForegroundColor Gray
            Write-Host "$newBranch" -ForegroundColor Green
        }
    }
    catch {
        Write-Error "Failed to create worktree: $_"
        return
    }
}

# Helper: confirm a worktree folder still has its .git link and git resolves it as its own work tree
function Test-GitWorktreeIntact {
    [CmdletBinding()]
    [OutputType([bool])]
    param (
        [Parameter(Mandatory=$true)]
        [ValidateNotNullOrEmpty()]
        [string]$Path
    )

    # The .git entry is required: without it git walks up and answers on behalf of an ancestor repository.
    if (-not (Test-Path -LiteralPath (Join-Path $Path '.git'))) {
        return $false
    }

    git -C $Path rev-parse --is-inside-work-tree *> $null
    return ($LASTEXITCODE -eq 0)
}

# Helper: find processes whose executable or command line references a worktree path
function Get-WorktreeLockCandidates {
    [CmdletBinding()]
    [OutputType([PSCustomObject[]])]
    param (
        [Parameter(Mandatory=$true)]
        [ValidateNotNullOrEmpty()]
        [string]$Path
    )

    try {
        $needles = @(($Path -replace '/', '\'), ($Path -replace '\\', '/')) | Select-Object -Unique
        $found = foreach ($proc in (Get-CimInstance -ClassName Win32_Process -ErrorAction Stop)) {
            if ($proc.ProcessId -eq $PID) { continue }
            $hit = $false
            foreach ($needle in $needles) {
                foreach ($text in @($proc.ExecutablePath, $proc.CommandLine)) {
                    if ($text -and $text.IndexOf($needle, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
                        $hit = $true
                    }
                }
            }
            if ($hit) {
                [PSCustomObject]@{ Name = $proc.Name; ProcessId = [int]$proc.ProcessId }
            }
        }
        return @($found)
    }
    catch {
        Write-Verbose "Could not query processes: $_"
        return @()
    }
}

# Helper: delete a folder with a plain attempt, then a retry after clearing read-only attributes
function Remove-WorktreeTombstone {
    [CmdletBinding()]
    [OutputType([bool])]
    param (
        [Parameter(Mandatory=$true)]
        [ValidateNotNullOrEmpty()]
        [string]$Path
    )

    try {
        Remove-Item -LiteralPath $Path -Recurse -Force -ErrorAction Stop
        return $true
    }
    catch {
        Write-Verbose "First removal attempt failed: $_"
        Write-Host "Retrying with additional permissions..." -ForegroundColor Yellow
    }

    try {
        Get-ChildItem -LiteralPath $Path -Recurse -Force | ForEach-Object {
            if ($_.Attributes -band [System.IO.FileAttributes]::ReadOnly) {
                $_.Attributes = $_.Attributes -bxor [System.IO.FileAttributes]::ReadOnly
            }
        }
        Remove-Item -LiteralPath $Path -Recurse -Force -ErrorAction Stop
        return $true
    }
    catch {
        Write-Verbose "Second removal attempt failed: $_"
        return $false
    }
}

# Function to remove a git worktree
function Remove-GitWorktree {
    <#
    .SYNOPSIS
        Removes a Git worktree after validation.

    .DESCRIPTION
        Safely removes a Git worktree. It refuses the main worktree, then checks the
        worktree for uncommitted changes and asks for confirmation. The worktree folder
        is renamed to a sibling tombstone before anything is deleted; Windows refuses the
        rename while a process uses the folder, so removal either happens completely or
        leaves everything untouched, and the user can retry or cancel. After the rename
        the Git metadata is pruned and the tombstone is deleted. A folder left behind by
        an interrupted removal is no longer a valid worktree; the dirty check is skipped
        for it and, after confirmation, the stale metadata is pruned and the leftover
        folder is deleted. With -NoPrompt nothing is asked: removal and cleanup proceed,
        and a folder in use is an error.

    .PARAMETER SelectedWorktree
        The worktree object to remove.

    .PARAMETER AllWorktrees
        Array of all worktrees (used to prevent removing the main worktree).

    .PARAMETER SelectedIndex
        Index of the selected worktree in the list.

    .PARAMETER NoPrompt
        Asks nothing. A folder in use writes an error naming the processes that reference
        it, and nothing is changed.

    .PARAMETER Force
        Removes the worktree even when it has uncommitted changes, which are listed as a
        warning.

    .EXAMPLE
        Remove-GitWorktree -SelectedWorktree $wt -AllWorktrees $all -SelectedIndex 1
        Removes the worktree at index 1.

    .EXAMPLE
        Remove-GitWorktree -SelectedWorktree $wt -AllWorktrees $all -SelectedIndex 1 -NoPrompt -Force
        Removes the worktree at index 1 without prompting, discarding uncommitted changes.

    .OUTPUTS
        None. Removes the worktree from git and the file system.
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact='High')]
    [OutputType([void])]
    param (
        [Parameter(Mandatory=$true)]
        [ValidateNotNull()]
        [PSCustomObject]$SelectedWorktree,

        [Parameter(Mandatory=$true)]
        [ValidateNotNull()]
        [ValidateCount(1, [int]::MaxValue)]
        [array]$AllWorktrees,

        [Parameter(Mandatory=$true)]
        [ValidateRange(0, [int]::MaxValue)]
        [int]$SelectedIndex,

        [switch]$NoPrompt,

        [switch]$Force
    )

    # Rename-Item and Remove-Item must not ask either, whatever the session preference is
    if ($NoPrompt) { $ConfirmPreference = 'None' }

    Write-Host "`n" -NoNewline
    Write-Host ("=" * 80) -ForegroundColor Cyan
    Write-Host "Remove Git Worktree" -ForegroundColor Cyan
    Write-Host ("=" * 80) -ForegroundColor Cyan

    $worktreePath = ConvertTo-MappedPath -InputPath $SelectedWorktree.Path
    $branch = if ($SelectedWorktree.Branch) { $SelectedWorktree.Branch } else { "(no branch)" }

    # Prevent deletion of the main worktree (first in list)
    if ($SelectedIndex -eq 0) {
        Write-Error "Cannot remove the main worktree. You can only remove secondary worktrees."
        return
    }

    Write-Host "Worktree: " -NoNewline -ForegroundColor Gray
    Write-Host "$worktreePath" -ForegroundColor White
    Write-Host "Branch: " -NoNewline -ForegroundColor Gray
    Write-Host "$branch" -ForegroundColor Green
    Write-Host ""

    $mainPath = ConvertTo-MappedPath -InputPath $AllWorktrees[0].Path

    # Check if the worktree directory exists
    if (-not (Test-Path -LiteralPath $worktreePath)) {
        Write-Warning "Worktree path does not exist: $worktreePath"
        Write-Host "Attempting to prune from git anyway..." -ForegroundColor Yellow

        try {
            git -C $mainPath worktree prune 2>&1 | Out-Null
            Write-Host "Worktree pruned successfully." -ForegroundColor Green
        }
        catch {
            Write-Error "Failed to prune worktree: $_"
        }
        return
    }

    $isIntact = Test-GitWorktreeIntact -Path $worktreePath

    if ($isIntact) {
        # Check if worktree is dirty
        try {
            $status = git -C $worktreePath status --porcelain 2>&1
            $gitExitCode = $LASTEXITCODE

            if ($gitExitCode -ne 0) {
                Write-Error "Failed to check worktree status: $status"
                return
            }

            if ($status -and $Force) {
                Write-Warning "Removing a worktree with uncommitted changes:`n$($status -join "`n")"
            }
            elseif ($status) {
                Write-Error "Worktree has uncommitted changes. Please commit or discard changes before removing."
                Write-Host "`nUncommitted changes:" -ForegroundColor Yellow
                Write-Host ($status | Out-String) -ForegroundColor DarkGray
                return
            }
        }
        catch {
            Write-Error "Failed to check worktree status: $_"
            return
        }

        $question = "Are you sure you want to remove this worktree? "
    }
    else {
        $itemCount = @(Get-ChildItem -LiteralPath $worktreePath -Force -Recurse -ErrorAction SilentlyContinue).Count
        Write-Warning "This folder is a leftover from an interrupted removal and is no longer a valid worktree."
        Write-Host "$itemCount item(s) remain inside it." -ForegroundColor Yellow
        $question = "Finish the cleanup? "
    }

    if (-not $NoPrompt) {
        Write-Host $question -NoNewline -ForegroundColor Yellow
        Write-Host "(y/N): " -NoNewline -ForegroundColor Yellow
        $confirmation = Read-Host

        if ($confirmation -ne 'y' -and $confirmation -ne 'Y') {
            Write-Host "Cancelled" -ForegroundColor Yellow
            return
        }
    }

    # Move the shell out of the way so it does not hold the folder
    $startLocation = $PWD.ProviderPath
    $startDirectory = [Environment]::CurrentDirectory
    $trimChars = [char[]]@('\', '/')
    $worktreeFull = ($worktreePath -replace '/', '\').TrimEnd($trimChars)
    $isInsideWorktree = {
        param([string]$Candidate)
        $full = ($Candidate -replace '/', '\').TrimEnd($trimChars)
        $full -ieq $worktreeFull -or $full.StartsWith("$worktreeFull\", [System.StringComparison]::OrdinalIgnoreCase)
    }

    if (& $isInsideWorktree $PWD.ProviderPath) {
        Set-Location -LiteralPath $mainPath
        Write-Host "Moved shell to the main worktree: $mainPath" -ForegroundColor Cyan
    }
    # pwsh does not sync the process working directory with $PWD, so a shell started
    # inside the worktree still holds a handle on it after Set-Location.
    if (& $isInsideWorktree ([Environment]::CurrentDirectory)) {
        [Environment]::CurrentDirectory = $mainPath
    }

    $parentPath = Split-Path -Parent $worktreeFull
    $leafName = Split-Path -Leaf $worktreeFull

    try {
        if ($isIntact) {
            # A rename is atomic, and Windows refuses it when a process has the folder as its
            # working directory or holds files inside it open, in which case nothing on disk has changed.
            $tombstonePath = $null
            while (-not $tombstonePath) {
                $tombstoneLeaf = "$leafName.removing-$([guid]::NewGuid().ToString('N').Substring(0,8))"
                try {
                    Rename-Item -LiteralPath $worktreePath -NewName $tombstoneLeaf -ErrorAction Stop
                    $tombstonePath = Join-Path $parentPath $tombstoneLeaf
                }
                catch {
                    Write-Verbose "Rename failed: $_"
                    $candidates = @(Get-WorktreeLockCandidates -Path $worktreePath)
                    if ($NoPrompt) {
                        # Put the shell back where it was
                        Set-Location -LiteralPath $startLocation
                        [Environment]::CurrentDirectory = $startDirectory
                        $holders = if ($candidates.Count -gt 0) {
                            "Processes referencing the folder: " +
                            (($candidates | ForEach-Object { "$($_.Name) (PID $($_.ProcessId))" }) -join ', ')
                        } else {
                            "No process referencing the folder was found; check open terminals and editors."
                        }
                        Write-Error "The worktree folder '$worktreePath' is in use. Nothing was changed. $holders"
                        return
                    }
                    Write-Host "`nThe worktree folder is in use. Nothing was changed." -ForegroundColor Red
                    if ($candidates.Count -gt 0) {
                        Write-Host "Processes referencing the folder:" -ForegroundColor Yellow
                        foreach ($candidate in $candidates) {
                            Write-Host "  $($candidate.Name) (PID $($candidate.ProcessId))" -ForegroundColor White
                        }
                    }
                    Write-Host "A process that only has the folder as its working directory (for example another terminal tab) is not detected. Check open terminals and editors." -ForegroundColor DarkGray
                    Write-Host "[R]etry / [C]ancel: " -NoNewline -ForegroundColor Yellow
                    $answer = Read-Host
                    if ($answer -ne 'r' -and $answer -ne 'R') {
                        Write-Host "Cancelled" -ForegroundColor Yellow
                        return
                    }
                }
            }

            Write-Host "`nCleaning up Git metadata..." -ForegroundColor Cyan
            $output = git -C $mainPath worktree prune 2>&1
            $pruned = ($LASTEXITCODE -eq 0)
            if (-not $pruned) {
                Write-Warning "Git worktree prune reported an issue: $output"
                Write-Host "The entry will show as prunable; remove it again to clear it." -ForegroundColor Yellow
            }

            Write-Host "Removing worktree directory..." -ForegroundColor Cyan
            if (-not (Remove-WorktreeTombstone -Path $tombstonePath)) {
                Write-Warning "Could not delete '$tombstonePath'. It is no longer a worktree and can be deleted later."
                return
            }

            if ($pruned) {
                Write-Host "Worktree removed successfully!" -ForegroundColor Green
            }
        }
        else {
            Write-Host "`nCleaning up Git metadata..." -ForegroundColor Cyan
            $output = git -C $mainPath worktree prune 2>&1
            if ($LASTEXITCODE -ne 0) {
                Write-Warning "Git worktree prune reported an issue: $output"
                Write-Host "The entry will show as prunable; remove it again to clear it." -ForegroundColor Yellow
            }

            $tombstoneLeaf = "$leafName.removing-$([guid]::NewGuid().ToString('N').Substring(0,8))"
            try {
                Rename-Item -LiteralPath $worktreePath -NewName $tombstoneLeaf -ErrorAction Stop
                $remainingPath = Join-Path $parentPath $tombstoneLeaf
            }
            catch {
                Write-Verbose "Rename failed: $_"
                Write-Warning "Could not rename '$worktreePath' because it is in use. It is a locked leftover and can be deleted later."
                return
            }

            Write-Host "Removing leftover directory..." -ForegroundColor Cyan
            if (-not (Remove-WorktreeTombstone -Path $remainingPath)) {
                Write-Warning "Could not delete '$remainingPath'. It is a locked leftover and can be deleted later."
                return
            }

            Write-Host "Leftover folder removed successfully!" -ForegroundColor Green
        }
    }
    catch {
        Write-Error "Failed to remove worktree: $_"
        return
    }
}

# Main function to select and switch to a git worktree
function Select-GitWorktree {
    <#
    .SYNOPSIS
        Interactively select and switch to a Git worktree.

    .DESCRIPTION
        Displays an interactive menu of available Git worktrees in the current repository,
        allowing you to navigate between them, create new worktrees (+), or remove existing
        ones (-). If not in a git repository or -All is specified, shows all repositories.

    .PARAMETER All
        Display all Git repositories in the base path instead of just worktrees for the
        current repository.

    .EXAMPLE
        Select-GitWorktree
        Displays worktrees for the current repository with interactive menu.

    .EXAMPLE
        Select-GitWorktree -All
        Displays all Git repositories and allows selection.

    .NOTES
        Keyboard shortcuts:
        - Arrow keys: Navigate
        - Enter: Select
        - Esc/C: Cancel
        - +: Create new worktree
        - -: Remove selected worktree

    .OUTPUTS
        None. Changes the current directory to the selected worktree or repository.
    #>
    [CmdletBinding(DefaultParameterSetName='Worktree')]
    [OutputType([void])]
    param (
        [Parameter(Mandatory=$false, ParameterSetName='Repository')]
        [switch]$All
    )

    # If -All is specified, show all repositories
    if ($All) {
        Select-GitRepository
        return
    }

    # Check if git is available
    if (-not (Get-Command git -ErrorAction SilentlyContinue)) {
        Write-Error "Git is not installed or not in PATH"
        return
    }

    # Get the current repository's worktrees
    $worktrees = @(Get-GitWorktrees)
    if ($worktrees.Count -eq 0) {
        Write-Host "Not in a git repository. Showing available repositories..." -ForegroundColor Yellow
        Select-GitRepository
        return
    }

    # Display header with worktree information
    Write-Host "`nAvailable Git Worktrees:" -ForegroundColor Cyan
    Write-Host ("=" * 80) -ForegroundColor Cyan

    # Build menu items
    $menuItems = @()
    for ($i = 0; $i -lt $worktrees.Count; $i++) {
        $wt = $worktrees[$i]
        $displayPath = ConvertTo-MappedPath -InputPath $wt.Path
        $branch = if ($wt.Branch) { $wt.Branch } else { "(no branch)" }
        $commit = if ($wt.Commit) { " [$($wt.Commit)]" } else { "" }

        # Display formatted information
        Write-Host "[$i] " -NoNewline -ForegroundColor Yellow
        Write-Host "$displayPath" -ForegroundColor White
        Write-Host "    Branch: " -NoNewline -ForegroundColor Gray
        Write-Host "$branch" -NoNewline -ForegroundColor Green
        if ($commit) {
            Write-Host "$commit" -ForegroundColor DarkGray
        } else {
            Write-Host ""
        }

        # Create menu item for interactive selection
        $menuItems += [PSCustomObject]@{
            Display = "$displayPath - Branch: $branch$commit"
            Index = $i
            Worktree = $wt
        }
    }

    Write-Host ("=" * 80) -ForegroundColor Cyan
    Write-Host ""

    # Use interactive menu for selection
    $selection = Show-InteractiveMenu -Items $menuItems -Title "Select a worktree:" -DefaultIndex 0 -EnableWorktreeOps $true

    # Handle Cancel
    if ($selection -eq $script:MENU_CANCELLED) {
        Write-Host "Cancelled" -ForegroundColor Yellow
        return
    }

    # Handle Create New Worktree
    if ($selection -eq $script:MENU_CREATE_NEW) {
        # Use the first worktree (main repository) or current selection
        # The first worktree is typically the main repository root
        $mainWorktree = $worktrees[0]
        $repositoryRoot = ConvertTo-MappedPath -InputPath $mainWorktree.Path

        # Call the new worktree creation function
        New-GitWorktree -BaseWorktree $mainWorktree -RepositoryRoot $repositoryRoot
        return
    }

    # Handle Remove Worktree (encoded as MENU_REMOVE_OFFSET - index)
    if ($selection -le $script:MENU_REMOVE_OFFSET) {
        $removeIndex = $script:MENU_REMOVE_OFFSET - $selection
        $selectedWorktree = $worktrees[$removeIndex]

        # Call the remove worktree function
        Remove-GitWorktree -SelectedWorktree $selectedWorktree -AllWorktrees $worktrees -SelectedIndex $removeIndex
        return
    }

    # Switch to selected worktree
    $selectedWorktree = $worktrees[$selection]
    $targetPath = ConvertTo-MappedPath -InputPath $selectedWorktree.Path

    # Check if path exists
    if (Test-Path $targetPath) {
        Set-Location $targetPath
        Write-Host "`nSwitched to: " -NoNewline -ForegroundColor Green
        Write-Host "$targetPath" -ForegroundColor White

        # Approve dotenv directory for this worktree
        try {
            if (Get-Command Approve-DotenvDir -ErrorAction SilentlyContinue) {
                Approve-DotenvDir -Path $targetPath -ErrorAction SilentlyContinue | Out-Null
                Write-Verbose "Approved dotenv directory: $targetPath"
            }
        }
        catch {
            Write-Debug "Could not approve dotenv directory '$targetPath': $_"
        }

        if ($selectedWorktree.Branch) {
            Write-Host "Branch: " -NoNewline -ForegroundColor Gray
            Write-Host "$($selectedWorktree.Branch)" -ForegroundColor Green
        }
    }
    else {
        Write-Error "Path does not exist: $targetPath"
    }
}

# Execute the function only when script is run directly (not dot-sourced)
# When dot-sourced (from profile), $MyInvocation.InvocationName will be '.'
if ($MyInvocation.InvocationName -ne '.') {
    Select-GitWorktree
}
