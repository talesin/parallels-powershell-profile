<#
.SYNOPSIS
    Downloads and installs Claude Code for Windows.

.DESCRIPTION
    This script downloads the Claude Code binary from Google Cloud Storage,
    verifies its SHA256 checksum, runs the installer, and performs post-installation
    verification. The script supports targeting specific versions including 'stable',
    'latest', or specific semantic versions.

.PARAMETER Target
    Specifies which version to install. Valid values:
    - 'latest': Most recent version (default)
    - 'stable': Latest stable release
    - Semantic version: Specific version like '1.2.3' or '1.2.3-beta'

.EXAMPLE
    .\claude-install.ps1
    Installs the latest version of Claude Code.

.EXAMPLE
    .\claude-install.ps1 -Target stable
    Installs the latest stable version of Claude Code.

.EXAMPLE
    .\claude-install.ps1 -Target 1.2.3
    Installs Claude Code version 1.2.3.

.NOTES
    Requires:
    - Windows 10 or later (64-bit)
    - Internet connection
    - PowerShell 5.1 or later

    The script performs the following steps:
    1. Validates system architecture (64-bit required)
    2. Downloads version manifest from GCS bucket
    3. Downloads Claude Code binary
    4. Verifies SHA256 checksum
    5. Runs installer with specified target version
    6. Performs post-installation verification
    7. Cleans up temporary files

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
    [string]$Target = "latest"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
$ProgressPreference = 'SilentlyContinue'

# Validate Windows platform (PowerShell 6+ cross-platform check)
if ($PSVersionTable.PSVersion.Major -ge 6 -and -not $IsWindows) {
    throw "This script only supports Windows. For Linux/macOS, use the bash installer."
}

# Ensure TLS 1.2 or higher for secure downloads (PowerShell 5.1 compatibility)
if ($PSVersionTable.PSVersion.Major -lt 6) {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
}

# Configuration
$script:Config = @{
    GcsBucket           = "https://storage.googleapis.com/claude-code-dist-86c565f3-f756-42ad-8dfa-d59b1c096819/claude-code-releases"
    DownloadBaseDir     = Join-Path -Path $env:USERPROFILE -ChildPath ".claude" -AdditionalChildPath "downloads"
    Platform            = "win32-x64"
    CleanupDelayMs      = 1000  # Wait before cleanup to allow installer process to complete
    CleanupRetryCount   = 3
    CleanupRetryDelayMs = 500
}

# Helper function for status message logging
function Write-StatusMessage {
    <#
    .SYNOPSIS
        Writes a formatted status message with icon and color coding.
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
        "INFO"    { "[*]" }
        "SUCCESS" { "[+]" }
        "ERROR"   { "[!]" }
        "WARN"    { "[~]" }
        default   { "[*]" }
    }

    $color = switch ($Status) {
        "SUCCESS" { "Green" }
        "ERROR"   { "Red" }
        "WARN"    { "Yellow" }
        default   { "Cyan" }
    }

    Write-Host "$icon $Message" -ForegroundColor $color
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

# Welcome banner
Write-Host ""
Write-Divider
Write-Host "  Claude Code Installer for Windows" -ForegroundColor Magenta
Write-Host "  Target: $Target" -ForegroundColor Gray
Write-Divider
Write-Host ""

# Check for 32-bit Windows
Write-StatusMessage "Checking system architecture..." "INFO"
if (-not [Environment]::Is64BitProcess) {
    Write-StatusMessage "Claude Code does not support 32-bit Windows. Please use a 64-bit version of Windows." "ERROR"
    exit 1
}
Write-StatusMessage "Detected 64-bit Windows" "SUCCESS"

# Use configuration values
$GCS_BUCKET = $Config.GcsBucket
$DOWNLOAD_DIR = $Config.DownloadBaseDir
$platform = $Config.Platform

Write-StatusMessage "Platform: $platform" "INFO"
Write-StatusMessage "Download directory: $DOWNLOAD_DIR" "INFO"
New-Item -ItemType Directory -Force -Path $DOWNLOAD_DIR | Out-Null

# Always download latest version (which has the most up-to-date installer)
Write-Host ""
Write-StatusMessage "Resolving Claude Code version..." "INFO"
try {
    $version = Invoke-RestMethod -Uri "$GCS_BUCKET/latest" -ErrorAction Stop
    Write-StatusMessage "Found version: $version" "SUCCESS"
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
$downloadUrl = "{0}/{1}/{2}/claude.exe" -f $GCS_BUCKET, $version, $platform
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
Write-Host "  Target version: $Target" -ForegroundColor Gray

$installSuccess = $false
$installOutput = ""

try {
    # Capture output from the installer
    if ($Target) {
        $installOutput = & $binaryPath install $Target 2>&1
    }
    else {
        $installOutput = & $binaryPath install 2>&1
    }

    $exitCode = $LASTEXITCODE

    # Display installer output
    if ($installOutput) {
        Write-Host ""
        Write-Host "  Installer output:" -ForegroundColor Gray
        $installOutput | ForEach-Object { Write-Host "    $_" -ForegroundColor Gray }
        Write-Host ""
    }

    # Check exit code
    if ($exitCode -eq 0) {
        Write-StatusMessage "Installation completed successfully" "SUCCESS"
        $installSuccess = $true
    }
    else {
        Write-StatusMessage "Installation failed with exit code: $exitCode" "ERROR"
        Write-Host "  Troubleshooting: Check the installer output above for details." -ForegroundColor Yellow
        exit 1
    }
}
catch {
    Write-StatusMessage "Installation process failed." "ERROR"
    Write-Host "  Error details: $_" -ForegroundColor Red
    exit 1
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

        # Check for shell integration
        $shellIntegrationPath = Join-Path -Path $env:USERPROFILE -ChildPath ".claude" -AdditionalChildPath "shell-integration"
        if (Test-Path -Path $shellIntegrationPath) {
            Write-StatusMessage "Shell integration files found" "SUCCESS"
            Write-Host "  Location: $shellIntegrationPath" -ForegroundColor Gray
        }
        else {
            Write-StatusMessage "Shell integration files not found at expected location" "WARN"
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
    Write-Divider
    Write-Host ""
    Write-Host "Next steps:" -ForegroundColor Cyan
    Write-Host "  1. Restart your terminal or run: refreshenv" -ForegroundColor White
    Write-Host "  2. Verify installation: claude --version" -ForegroundColor White
    Write-Host "  3. Get started: claude --help" -ForegroundColor White
    Write-Host ""
}

