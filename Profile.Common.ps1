# Profile.Common.ps1
# Shared PowerShell configuration for both PowerShell and VSCode profiles

if (-not (Test-Path "Z:\\")) {
  $drive = New-PSDrive -Name "Z" -PSProvider FileSystem -Root "\\Mac\Home" -Persist
  if (-not $drive) {
    Write-Error "Failed to map Z: drive to \\Mac\Home"
  }
}

# --- Environment Setup ---
$dotenvRoot = scoop prefix ps-dotenv
$env:PSModulePath = "$env:PSModulePath;$dotenvRoot"

$env:GIT_BASH = "C:\Program Files\Git\bin\bash.exe"
$env:CLAUDE_CODE_GIT_BASH_PATH = $env:GIT_BASH
$env:CLAUDE_CODE_EXPERIMENTAL_AGENT_TEAMS = "1"

$env:Path = (($env:Path -split ";") + @(
  "C:\Mac\Home\Documents\PowerShell\Scripts",
  "C:\Users\jeremy\.local\bin",
  "C:\Users\user\AppData\Local\Programs\oh-my-posh\bin",
  "Z:\Documents\Juniper\Issues\_scripts"
) | Select-Object -Unique) -join ";"

$env:EDITOR = "code --wait"

# --- ps-dotenv Configuration ---
try {
  Import-Module Dotenv -ErrorAction Stop
  Enable-Dotenv                    # ps-dotenv is disabled by default

  # Configure dotenv to be less noisy and more permissive for development
  Add-DotenvPattern -Pattern "*.env"  # Pre-approve all .env files
} catch {
  Write-Warning "Failed to load ps-dotenv module: $_"
}

# Only import PSReadLine if not already loaded (VSCode pre-loads it)
if (-not (Get-Module -Name PSReadLine)) {
  Import-Module PSReadLine
}
Set-PSReadLineOption -EditMode Vi

Set-PSReadLineOption -PredictionSource HistoryAndPlugin -PredictionViewStyle ListView
#Set-PSReadLineKeyHandler -Key 'j','j' -Function ViCommandMode

# --- Oh My Posh Configuration ---
oh-my-posh init pwsh --config "$HOME\.omp.json" | Invoke-Expression

# Hook: runs when directory changes to update dotenv
$ExecutionContext.InvokeCommand.LocationChangedAction = {
  if (Get-Command 'Update-Dotenv' -ErrorAction SilentlyContinue) {
    Update-Dotenv
  }
}

if (Test-Path "Z:\Documents\Code\_references") {
  $env:REFERENCE_ROOT = "Z:\Documents\Code\_references"
}

# --- Juniper Project Configuration ---
if (Test-Path "Z:\Documents\Juniper") {
  # Set environment variables for all Juniper project paths
  $env:JUNIPER_ROOT = "Z:\Documents\Juniper"
  $env:JUNIPER_TRAUMA = "Z:\Documents\Juniper\Code\juniper-trauma"
  $env:JUNIPER_NTDS = "Z:\Documents\Juniper\Code\juniper-ntds"
  $env:JUNIPER_REPORTING = "Z:\Documents\Juniper\Code\juniper-reporting-database"
  $env:JUNIPER_DATA = "Z:\Documents\Juniper\Code\juniper-data-processing"
  $env:JUNIPER_MCP = "Z:\Documents\Juniper\Code\mcp-mssql"
  $env:JUNIPER_ISSUES = "Z:\Documents\Juniper\Issues"
  $env:JUNIPER_RULES = "Z:\Documents\Juniper\Code\juniper-rules"

  # Approve dotenv directories (only if they exist)
  if (Test-Path $env:JUNIPER_TRAUMA) { Approve-DotenvDir $env:JUNIPER_TRAUMA }
  if (Test-Path $env:JUNIPER_NTDS) { Approve-DotenvDir $env:JUNIPER_NTDS }
  if (Test-Path $env:JUNIPER_REPORTING) { Approve-DotenvDir $env:JUNIPER_REPORTING }
  if (Test-Path $env:JUNIPER_DATA) { Approve-DotenvDir $env:JUNIPER_DATA }
  if (Test-Path $env:JUNIPER_MCP) { Approve-DotenvDir $env:JUNIPER_MCP }
  if (Test-Path $env:JUNIPER_ISSUES) { Approve-DotenvDir $env:JUNIPER_ISSUES }
  if (Test-Path $env:JUNIPER_RULES) { Approve-DotenvDir $env:JUNIPER_RULES }

  # Navigation functions
  function Set-JuniperLocation {
    Set-Location $env:JUNIPER_ROOT
  }


  function Set-JuniperIssuesLocation {
    Set-Location $env:JUNIPER_ISSUES
  }

  # Navigation aliases
  Set-Alias -Name 'cdj' -Value 'Set-JuniperLocation' -Scope Global -Force
  Set-Alias -Name 'cdji' -Value 'Set-JuniperIssuesLocation' -Scope Global -Force
}

# --- Git Location Navigation ---
# Dot-source the GitLocation.ps1 script to load git navigation functions
$gitLocationPath = Join-Path $PSScriptRoot "GitLocation.ps1"
if (Test-Path $gitLocationPath) {
  # Dot-source to load the functions without executing
  . $gitLocationPath

  # Create alias for git location navigation
  # Usage: cdgit (interactive menu) or cdgit <name> (direct switch with tab completion)
  Set-Alias -Name 'cdgit' -Value 'Set-GitLocation' -Scope Global -Force
}

# disable claude code telemetry
$env:DISABLE_TELEMETRY = "1"
$env:DISABLE_ERROR_REPORTING = "1"
$env:DISABLE_BUG_COMMAND = "1"
