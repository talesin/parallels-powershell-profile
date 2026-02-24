<#
.SYNOPSIS
    Downloads and installs Claude Code for Windows with npm fallback support.

.DESCRIPTION
    This script downloads the Claude Code binary from Google Cloud Storage,
    verifies its SHA256 checksum, runs the installer, and performs post-installation
    verification. The script supports targeting specific versions including 'stable',
    'latest', or specific semantic versions.

    If the native installation fails, the script automatically attempts to install
    Claude Code via npm (npm install -g @anthropic-ai/claude-code) as a fallback.

    If the native installation succeeds and an npm version is detected, the script
    will automatically attempt to uninstall the npm version to avoid conflicts.

.PARAMETER Target
    Specifies which version to install. Valid values:
    - 'latest': Most recent version (default)
    - 'stable': Latest stable release
    - Semantic version: Specific version like '1.2.3' or '1.2.3-beta'

.PARAMETER ForceNpm
    Forces installation via npm instead of the native installer. Any existing native
    installation (binary and application data) is removed first to avoid conflicts.
    Requires Node.js and npm to be installed.

.EXAMPLE
    .\claude-install.ps1
    Installs the latest version of Claude Code.

.EXAMPLE
    .\claude-install.ps1 -Target stable
    Installs the latest stable version of Claude Code.

.EXAMPLE
    .\claude-install.ps1 -Target 1.2.3
    Installs Claude Code version 1.2.3.

.EXAMPLE
    .\claude-install.ps1 -ForceNpm
    Removes any native installation and installs the latest version via npm.

.EXAMPLE
    .\claude-install.ps1 -Target 1.2.3 -ForceNpm
    Removes any native installation and installs version 1.2.3 via npm.

.NOTES
    Requires:
    - Windows 10 or later (64-bit)
    - Internet connection
    - PowerShell 5.1 or later
    - Node.js and npm (optional, for fallback installation)

    The script performs the following steps:
    1. Validates system architecture (64-bit required)
    2. Downloads version manifest from GCS bucket
    3. Downloads Claude Code binary
    4. Verifies SHA256 checksum
    5. Runs installer with specified target version
    6. If native install succeeds, attempts to uninstall npm version (if present)
    7. If native install fails, attempts npm fallback installation
    8. Performs post-installation verification
    9. Cleans up temporary files

.LINK
    https://claude.ai/code
#>

#Requires -Version 5.1

param(
    [Parameter(
        Position = 0,
        HelpMessage = "Specify 'stable', 'latest', or a semantic version (e.g., 1.2.3 or 1.2.3-beta)"
    )]
    [ValidateNotNullOrEmpty()]
    [ValidatePattern('^(stable|latest|\d+\.\d+\.\d+(-[^\s]+)?)$')]
    [string]$Target = "latest",

    [Parameter(
        HelpMessage = "Force installation via npm, removing any existing native installation first"
    )]
    [switch]$ForceNpm
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
$ProgressPreference = 'SilentlyContinue'

# Validate Windows platform (PowerShell 6+ cross-platform check)
if ($PSVersionTable.PSVersion.Major -ge 6 -and -not $IsWindows) {
    Write-Error "This script only supports Windows. For Linux/macOS, use the bash installer." -ErrorAction Stop
    exit 1
}

# Ensure TLS 1.2 or higher for secure downloads (PowerShell 5.1 compatibility)
if ($PSVersionTable.PSVersion.Major -lt 6) {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
}

# Configuration
$script:Config = @{
    GcsBucket           = "https://storage.googleapis.com/claude-code-dist-86c565f3-f756-42ad-8dfa-d59b1c096819/claude-code-releases"
    DownloadBaseDir     = Join-Path -Path $env:USERPROFILE -ChildPath ".claude" -AdditionalChildPath "downloads"
    CleanupDelayMs      = 1000  # Wait before cleanup to allow installer process to complete
    CleanupRetryCount   = 3
    CleanupRetryDelayMs = 500
}

# Helper function for status message logging
function Write-StatusMessage {
    <#
    .SYNOPSIS
        Writes a formatted status message with icon and proper output stream.
    .DESCRIPTION
        Uses appropriate PowerShell output streams based on message type:
        - INFO/SUCCESS: Write-Information (can be captured/redirected)
        - WARN: Write-Warning (warning stream)
        - ERROR: Write-Error (error stream)
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, Position = 0)]
        [string]$Message,

        [Parameter(Position = 1)]
        [ValidateSet("INFO", "SUCCESS", "ERROR", "WARN")]
        [string]$Status = "INFO"
    )

    $icon = switch ($Status) {
        "INFO" { "[*]" }
        "SUCCESS" { "[+]" }
        "ERROR" { "[!]" }
        "WARN" { "[~]" }
        default { "[*]" }
    }

    $formattedMessage = "$icon $Message"

    # Use appropriate output stream based on status
    switch ($Status) {
        "ERROR" {
            # Use Write-Error for errors (writes to error stream)
            Write-Error $formattedMessage
        }
        "WARN" {
            # Use Write-Warning for warnings (writes to warning stream)
            Write-Warning $formattedMessage
        }
        "SUCCESS" {
            # Use Write-Information with color for success messages
            $color = "Green"
            Write-Host $formattedMessage -ForegroundColor $color
        }
        default {
            # Use Write-Information with color for informational messages
            $color = "Cyan"
            Write-Host $formattedMessage -ForegroundColor $color
        }
    }
}

function Test-NpmAvailable {
    <#
    .SYNOPSIS
        Checks if npm is available in the system PATH.
    .DESCRIPTION
        Uses -CommandType Application for precise detection of npm executable.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param()

    # Use -CommandType Application to search only for executables (npm.exe, npm.cmd, etc.)
    # This is more precise and faster than searching all command types
    $npmCommand = Get-Command npm -CommandType Application -ErrorAction SilentlyContinue
    return $null -ne $npmCommand
}

function Test-NpmClaudeInstalled {
    <#
    .SYNOPSIS
        Checks if Claude Code is installed via npm.
    #>
    [CmdletBinding()]
    param()

    if (-not (Test-NpmAvailable)) {
        return $false
    }

    try {
        $npmList = & npm list -g @anthropic-ai/claude-code --depth=0 2>&1 | Out-String
        return $npmList -notmatch 'empty' -and $npmList -match '@anthropic-ai/claude-code'
    }
    catch {
        return $false
    }
}

function Install-ClaudeViaNpm {
    <#
    .SYNOPSIS
        Installs Claude Code via npm as a fallback method.
    .PARAMETER Version
        Optional version to install. If not specified, installs the latest version.
    #>
    [CmdletBinding()]
    param(
        [Parameter()]
        [string]$Version
    )

    if (-not (Test-NpmAvailable)) {
        Write-StatusMessage "npm is not available - cannot use fallback installation" "ERROR"
        return $false
    }

    Write-Host ""
    Write-StatusMessage "Attempting npm fallback installation..." "INFO"

    # Determine the package to install
    if ($Version) {
        $packageSpec = "@anthropic-ai/claude-code@$Version"
        Write-Host "  Running: npm install -g $packageSpec" -ForegroundColor Gray
    }
    else {
        $packageSpec = "@anthropic-ai/claude-code"
        Write-Host "  Running: npm install -g $packageSpec" -ForegroundColor Gray
    }

    try {
        $npmOutput = & npm install -g $packageSpec 2>&1
        $exitCode = $LASTEXITCODE

        if ($npmOutput) {
            Write-Host ""
            Write-Host "  npm output:" -ForegroundColor Gray
            $npmOutput | ForEach-Object { Write-Host "    $_" -ForegroundColor Gray }
            Write-Host ""
        }

        if ($exitCode -eq 0) {
            Write-StatusMessage "npm installation completed successfully" "SUCCESS"
            return $true
        }
        else {
            Write-StatusMessage "npm installation failed with exit code: $exitCode" "ERROR"
            return $false
        }
    }
    catch {
        Write-StatusMessage "npm installation process failed" "ERROR"
        Write-Host "  Error: $_" -ForegroundColor Red
        return $false
    }
}

function Uninstall-ClaudeViaNpm {
    <#
    .SYNOPSIS
        Uninstalls the npm version of Claude Code.
    #>
    [CmdletBinding()]
    param()

    if (-not (Test-NpmClaudeInstalled)) {
        return $true
    }

    Write-Host ""
    Write-StatusMessage "Detected npm version of Claude Code - attempting removal..." "INFO"
    Write-Host "  Running: npm uninstall -g @anthropic-ai/claude-code" -ForegroundColor Gray

    try {
        $npmOutput = & npm uninstall -g @anthropic-ai/claude-code 2>&1
        $exitCode = $LASTEXITCODE

        if ($npmOutput) {
            Write-Host ""
            Write-Host "  npm output:" -ForegroundColor Gray
            $npmOutput | ForEach-Object { Write-Host "    $_" -ForegroundColor Gray }
            Write-Host ""
        }

        if ($exitCode -eq 0) {
            Write-StatusMessage "npm version uninstalled successfully" "SUCCESS"
            return $true
        }
        else {
            Write-StatusMessage "npm uninstall completed with exit code: $exitCode" "WARN"
            Write-Host "  The native version should still work correctly" -ForegroundColor Yellow
            return $false
        }
    }
    catch {
        Write-StatusMessage "Could not uninstall npm version" "WARN"
        Write-Host "  Error: $_" -ForegroundColor Yellow
        Write-Host "  The native version should still work correctly" -ForegroundColor Yellow
        return $false
    }
}

function Uninstall-NativeClaudeCode {
    <#
    .SYNOPSIS
        Uninstalls the native version of Claude Code.
    .DESCRIPTION
        Removes the native Claude Code binary and application data directories.
        Preserves the ~/.claude configuration directory.
    .OUTPUTS
        System.Boolean
        Returns $true if cleanup was successful or no files existed, $false if errors occurred.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param()

    $nativeBinPath = Join-Path -Path $env:USERPROFILE -ChildPath ".local\bin\claude.exe"
    $nativeDataPath = Join-Path -Path $env:USERPROFILE -ChildPath ".local\share\claude"

    $hadFiles = $false
    $hadErrors = $false

    Write-Host ""
    Write-StatusMessage "Detected npm fallback was used - removing native installation..." "INFO"

    # Remove native binary
    if (Test-Path -Path $nativeBinPath -PathType Leaf) {
        $hadFiles = $true
        try {
            Remove-Item -Path $nativeBinPath -Force -ErrorAction Stop
            Write-StatusMessage "Removed native binary: $nativeBinPath" "SUCCESS"
        }
        catch {
            $hadErrors = $true
            Write-StatusMessage "Could not remove native binary" "WARN"
            Write-Host "  Path: $nativeBinPath" -ForegroundColor Yellow
            Write-Host "  Error: $_" -ForegroundColor Yellow
        }
    }

    # Remove native application data
    if (Test-Path -Path $nativeDataPath -PathType Container) {
        $hadFiles = $true
        try {
            Remove-Item -Path $nativeDataPath -Recurse -Force -ErrorAction Stop
            Write-StatusMessage "Removed native data directory: $nativeDataPath" "SUCCESS"
        }
        catch {
            $hadErrors = $true
            Write-StatusMessage "Could not remove native data directory" "WARN"
            Write-Host "  Path: $nativeDataPath" -ForegroundColor Yellow
            Write-Host "  Error: $_" -ForegroundColor Yellow
        }
    }

    if (-not $hadFiles) {
        Write-StatusMessage "No native installation files found to remove" "INFO"
    }

    # Return success if no errors occurred (or if there were no files to remove)
    return -not $hadErrors
}

function Write-Divider {
    <#
    .SYNOPSIS
        Writes a horizontal divider line.
    #>
    [CmdletBinding()]
    param(
        [Parameter()]
        [int]$Length = 70,

        [Parameter()]
        [ConsoleColor]$Color = [ConsoleColor]::DarkGray
    )

    Write-Host ("=" * $Length) -ForegroundColor $Color
}

# ============================================================================
# Main Execution Logic (wrapped in try/catch for graceful error handling)
# ============================================================================

try {
    # Welcome banner
    Write-Host ""
    Write-Divider
    Write-Host "  Claude Code Installer for Windows" -ForegroundColor Magenta
    Write-Host "  Target: $Target$(if ($ForceNpm) { ' (ForceNpm)' })" -ForegroundColor Gray
    Write-Divider
    Write-Host ""

    # Check for 32-bit Windows
    Write-StatusMessage "Checking system architecture..." "INFO"
    if (-not [Environment]::Is64BitProcess) {
        Write-StatusMessage "Claude Code does not support 32-bit Windows. Please use a 64-bit version of Windows." "ERROR"
        exit 1
    }
    $arch = if ($env:PROCESSOR_ARCHITECTURE -eq "ARM64") { "ARM64" } else { "x64" }
    Write-StatusMessage "Detected 64-bit Windows ($arch)" "SUCCESS"

    # ForceNpm: skip native installer entirely, remove native version, install via npm
    if ($ForceNpm) {
        Write-Host ""
        Write-StatusMessage "ForceNpm mode: skipping native installer" "INFO"

        if (-not (Test-NpmAvailable)) {
            Write-StatusMessage "npm is not available. Install Node.js/npm and try again." "ERROR"
            exit 1
        }

        # Remove native installation if present
        $cleanupSuccess = Uninstall-NativeClaudeCode
        if (-not $cleanupSuccess) {
            Write-StatusMessage "Some native files could not be removed, but continuing with npm install" "WARN"
        }

        # Resolve target version from GCS so -Target still works with npm
        $GCS_BUCKET = $Config.GcsBucket
        $npmVersion = $null
        try {
            if ($Target -eq "latest" -or $Target -eq "stable") {
                $npmVersion = Invoke-RestMethod -Uri "$GCS_BUCKET/$Target" -ErrorAction Stop
                Write-StatusMessage "Resolved $Target version: $npmVersion" "SUCCESS"
            }
            else {
                $npmVersion = $Target
            }
        }
        catch {
            if ($Target -ne "latest") {
                Write-StatusMessage "Could not resolve '$Target' version from server" "ERROR"
                exit 1
            }
            Write-StatusMessage "Could not resolve version from server, npm will install latest" "WARN"
        }

        # Install via npm
        if (-not (Install-ClaudeViaNpm -Version $npmVersion)) {
            Write-StatusMessage "npm installation failed" "ERROR"
            exit 1
        }

        # Post-install verification (same as the normal path)
        Write-Host ""
        Write-Divider
        Write-Host "  Post-Installation Verification" -ForegroundColor Magenta
        Write-Divider
        Write-Host ""

        Write-StatusMessage "Verifying PATH installation..." "INFO"
        $claudeCommand = Get-Command claude -ErrorAction SilentlyContinue

        if ($claudeCommand) {
            Write-StatusMessage "Claude Code is available in PATH" "SUCCESS"
            Write-Host "  Location: $($claudeCommand.Source)" -ForegroundColor Gray

            try {
                $versionOutput = & claude --version 2>&1
                if ($LASTEXITCODE -eq 0) {
                    Write-StatusMessage "Version check successful" "SUCCESS"
                    Write-Host "  $versionOutput" -ForegroundColor Gray
                }
            }
            catch {
                Write-StatusMessage "Could not verify version (this may be normal)" "WARN"
            }
        }
        else {
            Write-StatusMessage "Claude Code is not yet available in PATH" "WARN"
            Write-Host "  You may need to restart your terminal or run: refreshenv" -ForegroundColor Yellow
        }

        Write-Host ""
        Write-Divider
        Write-Host "  $([char]0x2705) Installation Complete! (npm)" -ForegroundColor Green
        Write-Divider
        Write-Host ""
        Write-Host "Next steps:" -ForegroundColor Cyan
        Write-Host "  1. Restart your terminal" -ForegroundColor White
        Write-Host "  2. Verify installation: claude --version" -ForegroundColor White
        Write-Host "  3. Run diagnostics: claude doctor" -ForegroundColor White
        Write-Host "  4. Get started: claude --help" -ForegroundColor White
        Write-Host ""

        exit 0
    }

    # Use configuration values
    $GCS_BUCKET = $Config.GcsBucket
    $DOWNLOAD_DIR = $Config.DownloadBaseDir

    # Use native ARM64 binary on ARM64 Windows, x64 otherwise
    if ($env:PROCESSOR_ARCHITECTURE -eq "ARM64") {
        $platform = "win32-arm64"
    } else {
        $platform = "win32-x64"
    }

    Write-StatusMessage "Platform: $platform" "INFO"
    Write-StatusMessage "Download directory: $DOWNLOAD_DIR" "INFO"
    New-Item -ItemType Directory -Force -Path $DOWNLOAD_DIR | Out-Null

    # Determine which version to download
    Write-Host ""
    Write-StatusMessage "Resolving Claude Code version..." "INFO"
    try {
        if ($Target -eq "latest" -or $Target -eq "stable") {
            # For latest/stable, fetch the version number from the server
            $version = Invoke-RestMethod -Uri "$GCS_BUCKET/$Target" -ErrorAction Stop
            Write-StatusMessage "Found $Target version: $version" "SUCCESS"
        }
        else {
            # User specified a specific version number
            $version = $Target
            Write-StatusMessage "Using specified version: $version" "SUCCESS"
        }
    }
    catch [System.Net.Http.HttpRequestException] {
        Write-StatusMessage "Network error: Unable to connect to distribution server." "ERROR"
        Write-Host "  Error: $_" -ForegroundColor Red
        Write-Host "  Troubleshooting: Check your internet connection and firewall settings." -ForegroundColor Yellow
        exit 1
    }
    catch [System.Net.WebException] {
        Write-StatusMessage "Web request failed while retrieving version information." "ERROR"
        Write-Host "  Error: $_" -ForegroundColor Red
        Write-Host "  Troubleshooting: The server may be unavailable or your connection timed out." -ForegroundColor Yellow
        exit 1
    }
    catch {
        Write-StatusMessage "Failed to retrieve version information from distribution server." "ERROR"
        Write-Host "  Unexpected error: $_" -ForegroundColor Red
        Write-Host "  Troubleshooting: Check your internet connection and firewall settings." -ForegroundColor Yellow
        exit 1
    }

    Write-StatusMessage "Retrieving manifest..." "INFO"
    try {
        $manifest = Invoke-RestMethod -Uri "$GCS_BUCKET/$version/manifest.json" -ErrorAction Stop
        $checksum = $manifest.platforms.$platform.checksum

        if (-not $checksum) {
            Write-StatusMessage "Platform $platform not found in manifest" "ERROR"
            Write-Host "  Available platforms: $($manifest.platforms.PSObject.Properties.Name -join ', ')" -ForegroundColor Yellow
            exit 1
        }
        Write-StatusMessage "Manifest retrieved successfully" "SUCCESS"
        Write-StatusMessage "Expected checksum: $checksum" "INFO"
    }
    catch [System.Net.Http.HttpRequestException] {
        Write-StatusMessage "Network error: Unable to retrieve manifest file." "ERROR"
        Write-Host "  Error: $_" -ForegroundColor Red
        Write-Host "  Troubleshooting: Check your internet connection." -ForegroundColor Yellow
        exit 1
    }
    catch [System.Net.WebException] {
        Write-StatusMessage "Failed to retrieve manifest file." "ERROR"
        Write-Host "  Error: $_" -ForegroundColor Red
        Write-Host "  Troubleshooting: The version may not exist or the server may be unavailable." -ForegroundColor Yellow
        exit 1
    }
    catch {
        Write-StatusMessage "Failed to retrieve manifest file." "ERROR"
        Write-Host "  Unexpected error: $_" -ForegroundColor Red
        Write-Host "  Troubleshooting: The version may not exist or the server may be unavailable." -ForegroundColor Yellow
        exit 1
    }

    # Download and verify
    Write-Host ""
    $binaryPath = Join-Path -Path $DOWNLOAD_DIR -ChildPath "claude-$version-$platform.exe"
    $downloadUrl = "$GCS_BUCKET/$version/$platform/claude.exe"
    Write-StatusMessage "Downloading Claude Code binary..." "INFO"
    Write-Host "  URL: $downloadUrl" -ForegroundColor Gray
    Write-Host "  Destination: $binaryPath" -ForegroundColor Gray

    try {
        Invoke-WebRequest -Uri $downloadUrl -OutFile $binaryPath -ErrorAction Stop

        if (Test-Path -Path $binaryPath -PathType Leaf) {
            $fileInfo = Get-Item -Path $binaryPath
            $fileSizeMB = [math]::Round($fileInfo.Length / 1MB, 2)
            Write-StatusMessage "Downloaded successfully ($fileSizeMB MB)" "SUCCESS"
        }
    }
    catch [System.Net.Http.HttpRequestException] {
        Write-StatusMessage "Network error: Unable to download binary." "ERROR"
        Write-Host "  Error: $_" -ForegroundColor Red
        Write-Host "  Troubleshooting: Check your internet connection." -ForegroundColor Yellow
        if (Test-Path -Path $binaryPath) {
            Remove-Item -Force -Path $binaryPath
        }
        exit 1
    }
    catch [System.Net.WebException] {
        Write-StatusMessage "Failed to download binary." "ERROR"
        Write-Host "  Error: $_" -ForegroundColor Red
        Write-Host "  Troubleshooting: The binary may not exist for this version or platform." -ForegroundColor Yellow
        if (Test-Path -Path $binaryPath) {
            Remove-Item -Force -Path $binaryPath
        }
        exit 1
    }
    catch [System.IO.IOException] {
        Write-StatusMessage "File system error while downloading." "ERROR"
        Write-Host "  Error: $_" -ForegroundColor Red
        Write-Host "  Troubleshooting: Check available disk space and write permissions." -ForegroundColor Yellow
        if (Test-Path -Path $binaryPath) {
            Remove-Item -Force -Path $binaryPath
        }
        exit 1
    }
    catch {
        Write-StatusMessage "Failed to download binary." "ERROR"
        Write-Host "  Unexpected error: $_" -ForegroundColor Red
        Write-Host "  Troubleshooting: Check your internet connection and available disk space." -ForegroundColor Yellow
        if (Test-Path -Path $binaryPath) {
            Remove-Item -Force -Path $binaryPath
        }
        exit 1
    }

    # Calculate checksum
    Write-StatusMessage "Verifying checksum..." "INFO"
    $actualChecksum = (Get-FileHash -Path $binaryPath -Algorithm SHA256).Hash.ToLower()

    Write-Host "  Expected: $checksum" -ForegroundColor Gray
    Write-Host "  Actual:   $actualChecksum" -ForegroundColor Gray

    if ($actualChecksum -ne $checksum) {
        Write-StatusMessage "Checksum verification failed!" "ERROR"
        Write-Host "  The downloaded file may be corrupted or tampered with." -ForegroundColor Red
        Write-Host "  Troubleshooting: Try running the script again." -ForegroundColor Yellow
        Remove-Item -Force $binaryPath
        exit 1
    }
    Write-StatusMessage "Checksum verified successfully" "SUCCESS"

    # Run claude install to set up launcher and shell integration
    Write-Host ""
    Write-StatusMessage "Running Claude Code installer..." "INFO"
    Write-Host "  Version: $version" -ForegroundColor Gray
    Write-Host "  Binary path: $binaryPath" -ForegroundColor Gray

    # Pre-installation checks
    Write-Host ""
    Write-StatusMessage "Performing pre-installation checks..." "INFO"

    # Check if binary is executable
    if (-not (Test-Path -Path $binaryPath -PathType Leaf)) {
        Write-StatusMessage "Installer binary not found at: $binaryPath" "ERROR"
        exit 1
    }

    # Check target installation directory permissions
    $localBinPath = Join-Path -Path $env:USERPROFILE -ChildPath ".local\bin"
    try {
        if (-not (Test-Path -Path $localBinPath)) {
            New-Item -ItemType Directory -Path $localBinPath -Force -ErrorAction Stop | Out-Null
            Write-StatusMessage "Created installation directory: $localBinPath" "SUCCESS"
        }
        else {
            # Test write permissions by creating a temp file
            $testFile = Join-Path -Path $localBinPath -ChildPath ".write-test-$(Get-Random)"
            New-Item -ItemType File -Path $testFile -Force -ErrorAction Stop | Out-Null
            Remove-Item -Path $testFile -Force -ErrorAction Stop
            Write-StatusMessage "Verified write permissions to: $localBinPath" "SUCCESS"
        }
    }
    catch {
        Write-StatusMessage "Cannot write to installation directory: $localBinPath" "ERROR"
        Write-Host "  Error: $_" -ForegroundColor Red
        Write-Host "  Try running PowerShell as Administrator" -ForegroundColor Yellow
        exit 1
    }

    # Check PATH length (Windows has a limit)
    $currentPath = [Environment]::GetEnvironmentVariable("Path", "User")
    if ($currentPath.Length -gt 2000) {
        Write-StatusMessage "User PATH is very long ($(currentPath.Length) characters)" "WARN"
        Write-Host "  This may cause issues with PATH updates" -ForegroundColor Yellow
        Write-Host "  Windows has a limit around 2048 characters for user PATH" -ForegroundColor Yellow
    }

    $installSuccess = $false
    $installOutput = ""
    $usedNpmFallback = $false

    Write-Host ""
    Write-StatusMessage "Executing installer binary..." "INFO"

    try {
        # Capture output from the installer with verbose error tracking
        # Since we downloaded the specific version's installer, just run install without a target
        Write-Host "  Running: `"$binaryPath`" install" -ForegroundColor Gray

        $installOutput = & $binaryPath install 2>&1

        $exitCode = $LASTEXITCODE

        Write-Host ""
        Write-StatusMessage "Installer execution completed" "INFO"
        Write-Host "  Exit code: $exitCode" -ForegroundColor $(if ($exitCode -eq 0) { "Green" } else { "Red" })

        # Display installer output (even if empty)
        Write-Host ""
        if ($installOutput) {
            Write-Host "  Installer output:" -ForegroundColor Gray
            $installOutput | ForEach-Object { Write-Host "    $_" -ForegroundColor Gray }
        }
        else {
            Write-Host "  Installer output: (none)" -ForegroundColor DarkGray
        }
        Write-Host ""

        # Check exit code
        if ($exitCode -eq 0) {
            Write-StatusMessage "Installation completed successfully" "SUCCESS"
            $installSuccess = $true

            # Try to uninstall npm version if it exists
            Uninstall-ClaudeViaNpm | Out-Null
        }
        else {
            Write-Host ""
            Write-Divider -Color Red
            Write-Host "[!] Native installation failed with exit code: $exitCode" -ForegroundColor Red
            Write-Divider -Color Red
            Write-Host ""

            # Provide detailed troubleshooting based on exit code
            if ($exitCode -eq 1) {
                Write-Host "  Common causes for exit code 1:" -ForegroundColor Yellow
                Write-Host "    - Missing Visual C++ Redistributables" -ForegroundColor Yellow
                Write-Host "    - Antivirus blocking execution" -ForegroundColor Yellow
                Write-Host "    - Insufficient permissions" -ForegroundColor Yellow
            }
            elseif ($exitCode -eq -1073741515 -or $exitCode -eq 3221225781) {
                Write-Host "  Exit code indicates missing dependencies (STATUS_DLL_NOT_FOUND)" -ForegroundColor Yellow
                Write-Host "    - Install Visual C++ Redistributable 2015-2022 (x64)" -ForegroundColor Yellow
                Write-Host "    - Download from: https://aka.ms/vs/17/release/vc_redist.x64.exe" -ForegroundColor Yellow
            }
            else {
                Write-Host "  Check the installer output above for details" -ForegroundColor Yellow
            }
            Write-Host ""

            # Try npm fallback with the same version
            if (Install-ClaudeViaNpm -Version $version) {
                $installSuccess = $true
                $usedNpmFallback = $true

                # Remove native installation files since we're using npm
                $cleanupSuccess = Uninstall-NativeClaudeCode
                if (-not $cleanupSuccess) {
                    Write-StatusMessage "Some native files could not be removed, but npm version should work correctly" "WARN"
                }
            }
            else {
                Write-Host ""
                Write-StatusMessage "Both native and npm installation methods failed" "ERROR"
                Write-Host "  Troubleshooting:" -ForegroundColor Yellow
                Write-Host "    1. Check the error messages above" -ForegroundColor Yellow
                Write-Host "    2. Ensure you have Node.js and npm installed for fallback" -ForegroundColor Yellow
                Write-Host "    3. Try running the script again" -ForegroundColor Yellow
                exit 1
            }
        }
    }
    catch {
        Write-Host ""
        Write-Divider -Color Red
        Write-Host "[!] Installation process encountered an exception" -ForegroundColor Red
        Write-Divider -Color Red
        Write-Host ""

        Write-Host "  Exception details:" -ForegroundColor Red
        Write-Host "    Message: $_" -ForegroundColor Red
        Write-Host "    Type: $($_.Exception.GetType().FullName)" -ForegroundColor Red

        if ($_.Exception.InnerException) {
            Write-Host "    Inner exception: $($_.Exception.InnerException.Message)" -ForegroundColor Red
        }

        # Check for specific error types
        if ($_.Exception.GetType().FullName -match "UnauthorizedAccessException") {
            Write-Host ""
            Write-Host "  This appears to be a permissions issue." -ForegroundColor Yellow
            Write-Host "  Try running PowerShell as Administrator" -ForegroundColor Yellow
        }
        elseif ($_.Exception.GetType().FullName -match "Win32Exception") {
            Write-Host ""
            Write-Host "  This appears to be a Windows system error." -ForegroundColor Yellow
            Write-Host "  The binary may be missing required DLL files" -ForegroundColor Yellow
            Write-Host "  Try installing Visual C++ Redistributable 2015-2022 (x64)" -ForegroundColor Yellow
        }

        Write-Host ""

        # Try npm fallback with the same version
        Write-StatusMessage "Attempting npm fallback after unexpected error..." "INFO"
        if (Install-ClaudeViaNpm -Version $version) {
            $installSuccess = $true
            $usedNpmFallback = $true

            # Remove native installation files since we're using npm
            $cleanupSuccess = Uninstall-NativeClaudeCode
            if (-not $cleanupSuccess) {
                Write-StatusMessage "Some native files could not be removed, but npm version should work correctly" "WARN"
            }
        }
        else {
            Write-Host ""
            Write-StatusMessage "Both native and npm installations failed" "ERROR"
            Write-Host ""
            exit 1
        }
    }
    finally {
        if (Test-Path -Path $binaryPath) {
            Write-StatusMessage "Cleaning up temporary files..." "INFO"

            # Retry cleanup as file may be locked briefly by installer process
            $retryCount = 0
            $maxRetries = $Config.CleanupRetryCount
            $cleaned = $false

            while (-not $cleaned -and $retryCount -lt $maxRetries) {
                try {
                    Start-Sleep -Milliseconds $Config.CleanupRetryDelayMs
                    Remove-Item -Path $binaryPath -Force -ErrorAction Stop
                    $cleaned = $true
                    Write-StatusMessage "Cleanup complete" "SUCCESS"
                }
                catch {
                    $retryCount++
                    if ($retryCount -eq $maxRetries) {
                        Write-StatusMessage "Could not remove temporary file: $binaryPath" "WARN"
                        Write-Host "  Reason: $_" -ForegroundColor Yellow
                        Write-Host "  You may manually delete: $binaryPath" -ForegroundColor Yellow
                    }
                }
            }
        }
    }

    # Post-install verification
    if ($installSuccess) {
        Write-Host ""
        Write-Divider
        Write-Host "  Post-Installation Verification" -ForegroundColor Magenta
        Write-Divider
        Write-Host ""

        # Check if claude is in PATH
        Write-StatusMessage "Verifying PATH installation..." "INFO"
        $claudeCommand = Get-Command claude -ErrorAction SilentlyContinue

        if ($claudeCommand) {
            Write-StatusMessage "Claude Code is available in PATH" "SUCCESS"
            Write-Host "  Location: $($claudeCommand.Source)" -ForegroundColor Gray

            # Try to get version
            Write-StatusMessage "Checking installed version..." "INFO"
            try {
                $versionOutput = & claude --version 2>&1
                if ($LASTEXITCODE -eq 0) {
                    Write-StatusMessage "Version check successful" "SUCCESS"
                    Write-Host "  $versionOutput" -ForegroundColor Gray
                }
                else {
                    Write-StatusMessage "Version check returned exit code: $LASTEXITCODE" "WARN"
                }
            }
            catch {
                Write-StatusMessage "Could not verify version (this may be normal)" "WARN"
            }
        }
        else {
            Write-StatusMessage "Claude Code is not yet available in PATH" "WARN"
            Write-Host "  You may need to restart your terminal or run: refreshenv" -ForegroundColor Yellow
        }

        # Final success message
        Write-Host ""
        Write-Divider
        Write-Host "  $([char]0x2705) Installation Complete!" -ForegroundColor Green
        if ($usedNpmFallback) {
            Write-Host "  (Using npm fallback method)" -ForegroundColor Yellow
        }
        Write-Divider
        Write-Host ""
        Write-Host "Next steps:" -ForegroundColor Cyan
        Write-Host "  1. Restart your terminal" -ForegroundColor White
        Write-Host "  2. Verify installation: claude --version" -ForegroundColor White
        Write-Host "  3. Run diagnostics: claude doctor" -ForegroundColor White
        Write-Host "  4. Get started: claude --help" -ForegroundColor White
        Write-Host ""

        if ($usedNpmFallback) {
            Write-Host "Note: The npm version was installed as a fallback." -ForegroundColor Yellow
            Write-Host "      Consider reporting the native installation issue at:" -ForegroundColor Yellow
            Write-Host "      https://github.com/anthropics/claude-code/issues" -ForegroundColor Yellow
            Write-Host ""
        }
    }

}
catch {
    # Graceful error handling for unexpected failures
    Write-Host ""
    Write-Divider -Color Red
    Write-StatusMessage "An unexpected error occurred during installation" "ERROR"
    Write-Divider -Color Red
    Write-Host ""

    Write-Host "Critical Error Details:" -ForegroundColor Red
    Write-Host "  Message: $_" -ForegroundColor Red
    Write-Host "  Type: $($_.Exception.GetType().FullName)" -ForegroundColor Red
    Write-Host "  Line: $($_.InvocationInfo.ScriptLineNumber)" -ForegroundColor Red
    Write-Host "  Offset: $($_.InvocationInfo.OffsetInLine)" -ForegroundColor Red

    if ($_.Exception.InnerException) {
        Write-Host ""
        Write-Host "  Inner Exception:" -ForegroundColor Red
        Write-Host "    Message: $($_.Exception.InnerException.Message)" -ForegroundColor Red
        Write-Host "    Type: $($_.Exception.InnerException.GetType().FullName)" -ForegroundColor Red
    }

    if ($_.ScriptStackTrace) {
        Write-Host ""
        Write-Host "  Stack trace:" -ForegroundColor Gray
        $_.ScriptStackTrace -split "`n" | Select-Object -First 15 | ForEach-Object {
            Write-Host "    $_" -ForegroundColor Gray
        }
    }

    # Try to provide specific guidance based on error type
    Write-Host ""
    if ($_.Exception.GetType().FullName -match "UnauthorizedAccessException") {
        Write-Host "This is a permissions error." -ForegroundColor Yellow
        Write-Host "  Solution: Run PowerShell as Administrator" -ForegroundColor Yellow
    }
    elseif ($_.Exception.GetType().FullName -match "IOException|DirectoryNotFoundException") {
        Write-Host "This is a file system error." -ForegroundColor Yellow
        Write-Host "  Solution: Ensure $env:USERPROFILE\.local is accessible" -ForegroundColor Yellow
    }
    elseif ($_.Exception.GetType().FullName -match "Win32Exception") {
        Write-Host "This is a Windows system error." -ForegroundColor Yellow
        Write-Host "  Solution: The binary may need Visual C++ Redistributables" -ForegroundColor Yellow
    }

    Write-Host ""
    Write-Host "Troubleshooting steps:" -ForegroundColor Yellow
    Write-Host "  1. Run the installer manually to see detailed error:" -ForegroundColor Yellow
    Write-Host "     `"$binaryPath`" install" -ForegroundColor Gray
    Write-Host "  2. Check your internet connection" -ForegroundColor Yellow
    Write-Host "  3. Verify write access to: $env:USERPROFILE\.local" -ForegroundColor Yellow
    Write-Host "  4. Ensure sufficient disk space (at least 500MB free)" -ForegroundColor Yellow
    Write-Host "  5. Try installing Visual C++ Redistributable:" -ForegroundColor Yellow
    Write-Host "     https://aka.ms/vs/17/release/vc_redist.x64.exe" -ForegroundColor Gray
    Write-Host "  6. Temporarily disable antivirus and try again" -ForegroundColor Yellow
    Write-Host "  7. Try manual installation with npm:" -ForegroundColor Yellow
    Write-Host "     npm install -g @anthropic-ai/claude-code" -ForegroundColor Gray
    Write-Host "  8. Report issues at:" -ForegroundColor Yellow
    Write-Host "     https://github.com/anthropics/claude-code/issues" -ForegroundColor Gray
    Write-Host ""

    Write-Host "System Information:" -ForegroundColor Cyan
    Write-Host "  PowerShell Version: $($PSVersionTable.PSVersion)" -ForegroundColor Gray
    Write-Host "  OS Version: $([Environment]::OSVersion.VersionString)" -ForegroundColor Gray
    Write-Host "  64-bit Process: $([Environment]::Is64BitProcess)" -ForegroundColor Gray
    Write-Host "  Execution Policy: $(Get-ExecutionPolicy)" -ForegroundColor Gray
    Write-Host "  User Profile: $env:USERPROFILE" -ForegroundColor Gray
    Write-Host ""

    exit 1
}

