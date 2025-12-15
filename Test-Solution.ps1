param(
    [Parameter(Mandatory=$false)]
    [string]$ProjectFilter = "*",

    [Parameter(Mandatory=$false)]
    [switch]$Sequenced,

    [Parameter(Mandatory=$false)]
    [string]$Filter,

    [Parameter(Mandatory=$false)]
    [string]$FilterTestList,

    [Parameter(Mandatory=$false)]
    [string]$FilterTestCase
)

# Function to display an interactive menu with arrow key navigation
function Show-InteractiveMenu {
    param (
        [Parameter(Mandatory=$true)]
        [array]$Items,

        [Parameter(Mandatory=$false)]
        [string]$Title = "Select an option:",

        [Parameter(Mandatory=$false)]
        [int]$DefaultIndex = 0
    )

    $selectedIndex = [int]$DefaultIndex
    $totalItems = $Items.Count
    $lastDisplayLines = 0  # Initialize to prevent jittering on first render

    # Hide cursor during menu display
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
            Write-Host "`nUse Arrow Keys to navigate, Enter to select, Esc to cancel" -ForegroundColor DarkGray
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
                    [Console]::CursorVisible = $true
                    return $selectedIndex
                }
                27 {  # Escape
                    [Console]::CursorVisible = $true
                    return -1
                }
                default {
                    # Check if it's a numeric hotkey (0-9)
                    $char = $key.Character
                    if ($char -match '^\d$') {
                        $hotkeyIndex = [int]$char
                        if ($hotkeyIndex -ge 0 -and $hotkeyIndex -lt $totalItems) {
                            [Console]::CursorVisible = $true
                            return $hotkeyIndex
                        }
                    }
                    # Check if it's a letter hotkey (a-z for indices 10+)
                    elseif ($char -match '^[a-z]$') {
                        $hotkeyIndex = 10 + ([int][char]$char - 97)
                        if ($hotkeyIndex -ge 0 -and $hotkeyIndex -lt $totalItems) {
                            [Console]::CursorVisible = $true
                            return $hotkeyIndex
                        }
                    }
                    # Check for 'c' or 'C' to cancel
                    elseif ($char -eq 'c' -or $char -eq 'C') {
                        [Console]::CursorVisible = $true
                        return -1
                    }
                }
            }
        }
    }
    finally {
        # Always restore cursor visibility
        [Console]::CursorVisible = $true
    }
}

# Function to display a checkbox menu with space bar toggle
function Show-CheckboxMenu {
    param (
        [Parameter(Mandatory=$true)]
        [array]$Items,

        [Parameter(Mandatory=$false)]
        [string]$Title = "Select tests to run:",

        [Parameter(Mandatory=$false)]
        [int]$DefaultIndex = 0
    )

    $selectedIndex = [int]$DefaultIndex
    $totalItems = $Items.Count
    $checkedItems = @{}  # Hash table to track checked state
    $lastDisplayLines = 0  # Initialize to prevent jittering on first render

    # Hide cursor during menu display
    [Console]::CursorVisible = $false

    try {
        while ($true) {
            # Clear the menu area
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

            # Display menu items with checkboxes
            for ($i = 0; $i -lt $totalItems; $i++) {
                $item = $Items[$i]
                $checkbox = if ($checkedItems[$i]) { "[x]" } else { "[ ]" }
                $prefix = if ($i -eq $selectedIndex) { ">" } else { " " }

                if ($i -eq $selectedIndex) {
                    Write-Host "$prefix $checkbox " -NoNewline -ForegroundColor Yellow
                    Write-Host "$($item.Display)" -ForegroundColor Black -BackgroundColor White
                } else {
                    $checkColor = if ($checkedItems[$i]) { "Green" } else { "Gray" }
                    Write-Host "$prefix " -NoNewline -ForegroundColor Gray
                    Write-Host "$checkbox " -NoNewline -ForegroundColor $checkColor
                    Write-Host "$($item.Display)" -ForegroundColor Gray
                }
                $displayLines++
            }

            # Display help text
            Write-Host "`nSpace to toggle, Arrow Keys to navigate, Enter to confirm, Esc to cancel" -ForegroundColor DarkGray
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
                32 {  # Space bar - toggle checkbox
                    $checkedItems[$selectedIndex] = -not $checkedItems[$selectedIndex]
                }
                13 {  # Enter - confirm selection
                    [Console]::CursorVisible = $true
                    # Return indices of checked items
                    $selected = @()
                    for ($i = 0; $i -lt $totalItems; $i++) {
                        if ($checkedItems[$i]) {
                            $selected += $i
                        }
                    }
                    return $selected
                }
                27 {  # Escape - cancel
                    [Console]::CursorVisible = $true
                    return $null
                }
            }
        }
    }
    finally {
        # Always restore cursor visibility
        [Console]::CursorVisible = $true
    }
}

# Function to get list of tests from a project
function Get-TestList {
    param (
        [Parameter(Mandatory=$true)]
        [string]$ProjectPath
    )

    Write-Host "`nDiscovering tests in project..." -ForegroundColor Cyan

    try {
        $output = dotnet run --project $ProjectPath -- --list-tests 2>&1

        if ($LASTEXITCODE -ne 0) {
            Write-Host "Failed to list tests. Error output:" -ForegroundColor Red
            Write-Host $output -ForegroundColor Red
            return @()
        }

        # Parse test names from output
        # Expecto's --list-tests outputs test names one per line
        $tests = @()
        $lines = $output -split "`n"

        foreach ($line in $lines) {
            # Remove ANSI escape codes that might be present
            $cleaned = $line -replace '\x1b\[[0-9;]*m', ''
            $trimmed = $cleaned.Trim()

            # Skip empty lines
            if ([string]::IsNullOrWhiteSpace($trimmed)) {
                continue
            }

            # Filter out common non-test patterns
            if ($trimmed -match '^Build' -or
                $trimmed -match '^MSBuild' -or
                $trimmed -match '^Restore' -or
                $trimmed -match '^Determining' -or
                $trimmed -match '^Restored' -or
                $trimmed -match '^ProcessId:' -or
                $trimmed -match '^\[[\d:]+' -or  # Any log message with timestamp [HH:MM:SS ...]
                $trimmed -match '^Expecto' -or
                $trimmed -match '^dotnet' -or
                $trimmed -match '^Microsoft' -or
                $trimmed -match '^Copyright' -or
                $trimmed -match '^<[^>]+>$' -or  # XML-like tags such as <Expecto>
                $trimmed -match '^-+$' -or  # Lines of dashes
                $trimmed -match '^=+$' -or  # Lines of equals signs
                $trimmed -match '^Passed:' -or
                $trimmed -match '^Failed:' -or
                $trimmed -match '^Ignored:' -or
                $trimmed -match '^Skipped:' -or
                $trimmed -match '^Total:' -or
                $trimmed -match '^Time:' -or
                $trimmed -match '^\s*\d+\s+(passed|failed|ignored)' -or  # Test result summaries
                $trimmed -match '^Version' -or
                $trimmed -match '\.dll$' -or
                $trimmed -match '\.exe$') {  # Binary file references
                continue
            }

            # Only add lines that look like test names
            # Expecto test names typically contain dots or are plain text
            $tests += [PSCustomObject]@{
                Name = $trimmed
                Display = $trimmed
            }
        }

        return $tests
    }
    catch {
        Write-Host "Error discovering tests: $_" -ForegroundColor Red
        return @()
    }
}

# Find test projects
$testProjects = Get-ChildItem -Recurse | Where-Object {
    ($_.Name -match '\.Test(s)?\.fsproj$') -and
    ($_.Name -like $ProjectFilter)
}

if ($testProjects.Count -eq 0) {
    Write-Host "No test projects found matching filter: $ProjectFilter" -ForegroundColor Yellow
    exit 0
}

# Build Expecto arguments
$expectoArgs = @()
if ($Sequenced) {
    $expectoArgs += "--sequenced"
}
if ($Filter) {
    $expectoArgs += "--filter"
    $expectoArgs += $Filter
}
if ($FilterTestList) {
    $expectoArgs += "--filter-test-list"
    $expectoArgs += $FilterTestList
}
if ($FilterTestCase) {
    $expectoArgs += "--filter-test-case"
    $expectoArgs += $FilterTestCase
}

# Display found projects
Write-Host "`nFound $($testProjects.Count) test project(s) matching filter '$ProjectFilter':" -ForegroundColor Cyan
Write-Host ("=" * 80) -ForegroundColor Cyan

# Build menu items for project selection
$menuItems = @()

# Add "All Projects" as first option
$menuItems += [PSCustomObject]@{
    Display = "All Projects"
    Index = -1
    Project = $null
}

# Add individual projects
for ($i = 0; $i -lt $testProjects.Count; $i++) {
    $project = $testProjects[$i]
    Write-Host "[$($i+1)] $($project.Name)" -ForegroundColor Gray
    Write-Host "    Path: $($project.FullName)" -ForegroundColor DarkGray

    $menuItems += [PSCustomObject]@{
        Display = $project.Name
        Index = $i
        Project = $project
    }
}

Write-Host ("=" * 80) -ForegroundColor Cyan
Write-Host ""

# Show project selection menu
$projectSelection = Show-InteractiveMenu -Items $menuItems -Title "Select a project to test:" -DefaultIndex 0

# Handle cancel
if ($projectSelection -eq -1) {
    Write-Host "Cancelled" -ForegroundColor Yellow
    exit 0
}

# Determine which projects to run
$projectsToRun = @()
if ($projectSelection -eq 0) {
    # "All Projects" selected
    $projectsToRun = $testProjects
    $runMode = "all"
} else {
    # Single project selected
    $projectsToRun = @($testProjects[$projectSelection - 1])
    $runMode = "single"
}

# For single project mode, show test selection menu
$selectedTests = @()
if ($runMode -eq "single") {
    $project = $projectsToRun[0]

    # Get list of tests
    $tests = Get-TestList -ProjectPath $project.FullName

    if ($tests.Count -eq 0) {
        Write-Host "`nNo tests discovered. Running all tests..." -ForegroundColor Yellow
    } else {
        Write-Host "`nFound $($tests.Count) test(s) in project" -ForegroundColor Cyan
        Write-Host ""

        # Show checkbox menu for test selection
        $checkedIndices = Show-CheckboxMenu -Items $tests -Title "Select tests to run (or press Enter to run all):"

        # Handle cancel
        if ($null -eq $checkedIndices) {
            Write-Host "Cancelled" -ForegroundColor Yellow
            exit 0
        }

        # Get selected test names
        if ($checkedIndices.Count -gt 0) {
            foreach ($idx in $checkedIndices) {
                $selectedTests += $tests[$idx].Name
            }
            Write-Host "`nRunning $($selectedTests.Count) selected test(s)..." -ForegroundColor Cyan
        } else {
            Write-Host "`nNo tests selected. Running all tests..." -ForegroundColor Cyan
        }
    }
}

# Display Expecto arguments if any
if ($expectoArgs.Count -gt 0) {
    Write-Host "Expecto arguments: $($expectoArgs -join ' ')" -ForegroundColor Cyan
    Write-Host ""
}

# Run tests for each project
foreach ($project in $projectsToRun) {
    Write-Host "Running tests for $($project.Name)..." -ForegroundColor Green

    # Build command arguments
    $cmdArgs = @()

    # Add selected tests using --run flag
    if ($selectedTests.Count -gt 0) {
        foreach ($testName in $selectedTests) {
            $cmdArgs += "--run"
            $cmdArgs += $testName
        }
    }

    # Add additional Expecto arguments
    $cmdArgs += $expectoArgs

    # Execute tests
    if ($cmdArgs.Count -gt 0) {
        dotnet run --project $project.FullName -- $cmdArgs
    } else {
        dotnet run --project $project.FullName
    }

    if ($LASTEXITCODE -ne 0) {
        Write-Host "Tests failed for $($project.Name). Exiting." -ForegroundColor Red
        exit $LASTEXITCODE
    }
    Write-Host ""
}

Write-Host "All tests passed!" -ForegroundColor Green