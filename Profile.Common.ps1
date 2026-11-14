# Profile.Common.ps1
# Shared PowerShell configuration for both PowerShell and VSCode profiles

# --- Core environment variables ---
$env:PROFILE_HOME = $PSScriptRoot
$env:NOTES_PATH = "$HOME\Documents\Notes"
$env:GIT_BASH = "$env:ProgramFiles\Git\bin\bash.exe"
$env:CLAUDE_CODE_GIT_BASH_PATH = $env:GIT_BASH
$env:CLAUDE_CODE_EXPERIMENTAL_AGENT_TEAMS = "1"
$env:EDITOR = "code --wait"

# Telemetry opt-outs
$env:DISABLE_TELEMETRY = "1"
$env:DISABLE_ERROR_REPORTING = "1"
$env:DISABLE_BUG_COMMAND = "1"
$env:DOTNET_CLI_TELEMETRY_OPTOUT = "1"



# Dot-source secrets if present (git-ignored)
if (Test-Path "$env:PROFILE_HOME\.secrets.ps1") {
  . "$env:PROFILE_HOME\.secrets.ps1"
}

# --- Juniper Project Configuration ---
if (Test-Path "$HOME\Documents\Juniper") {
  $env:JUNIPER = "$HOME\Documents\Juniper"
  $env:JUNIPER_SCRIPTS = "$env:JUNIPER\Scripts"
  $env:JUNIPER_CODE = "$env:JUNIPER\Code"
  $env:JUNIPER_ISSUES = "$env:JUNIPER\Issues"
  $env:REPOSITORIES = "$env:JUNIPER\Code"
  $env:JUNIPER_TRAUMA = "$env:JUNIPER_CODE\juniper-trauma"
  $env:JUNIPER_NTDS = "$env:JUNIPER_CODE\juniper-ntds"
  $env:JUNIPER_REPORTING = "$env:JUNIPER_CODE\juniper-reporting-database"
  $env:JUNIPER_DATA = "$env:JUNIPER_CODE\juniper-data-processing"
  $env:JUNIPER_MCP = "$env:JUNIPER_CODE\mcp-mssql"
  $env:JUNIPER_RULES = "$env:JUNIPER_CODE\juniper-rules"
  $env:JUNIPER_PI = "$env:JUNIPER_CODE\pi-app"
  $env:JUNIPER_DB = "$env:JUNIPER_CODE\juniper-db"

  function Set-JuniperLocation { Set-Location $env:JUNIPER }
  function Set-JuniperIssuesLocation { Set-Location $env:JUNIPER_ISSUES }

  Set-Alias -Name 'cdj' -Value 'Set-JuniperLocation' -Scope Global -Force
  Set-Alias -Name 'cdji' -Value 'Set-JuniperIssuesLocation' -Scope Global -Force
}

# --- PATH ---
$env:Path = (($env:Path -split ";") + @(
    "$env:PROFILE_HOME\Scripts",
    "$HOME\.local\bin",
    "$env:LOCALAPPDATA\Programs\oh-my-posh\bin",
    "$env:JUNIPER_SCRIPTS"
  ) | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -Unique) -join ";"

# --- PATHEXT: let PowerShell run .ps1 scripts on PATH by base name ---
if (($env:PATHEXT -split ";") -notcontains ".PS1") {
  $env:PATHEXT += ";.PS1"
}

# Workaround for pwsh 7.6.3 regression: scripts on PATH are no longer
# discoverable when invoked WITH the .ps1 extension (only by bare name).
# Tab-completion appends .ps1, so redirect the not-found case to the base-name
# ExternalScript lookup. Remove once fixed upstream.
$ExecutionContext.InvokeCommand.CommandNotFoundAction = {
  param($CommandName, $eventArgs)
  if ($CommandName -like '*.ps1' -and $CommandName -notmatch '[\\/]') {
    $base = $CommandName -replace '\.ps1$', ''
    $cmd = Get-Command $base -CommandType ExternalScript -ErrorAction SilentlyContinue |
    Select-Object -First 1
    if ($cmd) {
      $eventArgs.Command = $cmd
      $eventArgs.StopSearch = $true
    }
  }
}

# --- ps-dotenv module path (needed for deferred Read-Dotenv) ---
# Strip Scoop's junction-based modules dir — SSH sessions can't traverse junctions
$env:PSModulePath = ($env:PSModulePath -split ";" | Where-Object { $_ -ne "$env:USERPROFILE\scoop\modules" }) -join ";"

# --- PSReadLine ---
if (-not (Get-Module -Name PSReadLine)) {
  Import-Module PSReadLine
}
Set-PSReadLineOption -EditMode Vi
Set-PSReadLineOption -PredictionSource HistoryAndPlugin -PredictionViewStyle ListView

# --- posh-git (git tab completion only; Oh My Posh owns the prompt) ---
if (Get-Module -ListAvailable -Name posh-git) {
  Import-Module posh-git
  $GitPromptSettings.EnablePromptStatus = $false
  $GitPromptSettings.EnableFileStatus = $false
}

# --- Oh My Posh — cached init script (avoids spawning oh-my-posh.exe every shell) ---
$ompCmd = Get-Command oh-my-posh -ErrorAction SilentlyContinue
if ($ompCmd) {
  $ompConfig = "$HOME\.omp.json"
  $ompCachePath = Join-Path $env:TEMP 'pwsh-omp-init.ps1'

  # Cache is valid only if newer than both the binary and the config,
  # so an oh-my-posh upgrade or theme edit forces a regenerate.
  $cacheValid = $false
  if (Test-Path $ompCachePath) {
    $cacheTime = (Get-Item $ompCachePath).LastWriteTimeUtc
    $binaryTime = (Get-Item $ompCmd.Source).LastWriteTimeUtc
    $configTime = if (Test-Path $ompConfig) { (Get-Item $ompConfig).LastWriteTimeUtc } else { [datetime]::MinValue }
    $cacheValid = ($cacheTime -ge $binaryTime) -and ($cacheTime -ge $configTime)
  }

  if (-not $cacheValid) {
    $initScript = oh-my-posh init pwsh --config $ompConfig --print
    if ($initScript) { $initScript | Set-Content -Path $ompCachePath -Encoding utf8 }
  }
  if (Test-Path $ompCachePath) { . $ompCachePath }
}

# --- Zellij — new panes and tabs start in the focused pane's directory ---
# Zellij reads the directory from the pane's process, which Set-Location leaves
# untouched, so the process directory is synced to $PWD before each prompt.
# Oh My Posh calls Set-PoshContext before rendering.
if ($env:ZELLIJ) {
  function Sync-ProcessWorkingDirectory {
    if ($PWD.Provider.Name -eq 'FileSystem') {
      try { [Environment]::CurrentDirectory = $PWD.ProviderPath } catch { }
    }
  }
  New-Alias -Name 'Set-PoshContext' -Value 'Sync-ProcessWorkingDirectory' -Scope Global -Force
}

# --- References ---
if (Test-Path "Z:\_references") {
  $env:REFERENCE_ROOT = "Z:\_references"
  $env:REFERENCES = $env:REFERENCE_ROOT
}

# --- Git Location Navigation ---
$gitLocationPath = Join-Path $PSScriptRoot "GitLocation.ps1"
if (Test-Path $gitLocationPath) {
  . $gitLocationPath
  Set-Alias -Name 'cdgit' -Value 'Set-GitLocation' -Scope Global -Force
}

# --- Tab color hook (Windows Terminal only; no-ops elsewhere) ---
$tabColorPath = Join-Path $PSScriptRoot "Scripts\Set-TabColorByPath.ps1"
if (Test-Path $tabColorPath) {
  . $tabColorPath
  Register-PathTabColorHook
}

# --- Aliases and Functions ---
. "$env:PROFILE_HOME\Aliases.ps1"
. "$env:PROFILE_HOME\Functions.ps1"

# --- Deferred initialization — runs after first prompt via OnIdle events ---
$global:__profileDeferredQueue = [System.Collections.Queue]::new()

$global:__profileDeferredQueue.Enqueue({
    # ps-dotenv — manual ancestor-walk implementation that bypasses the
    # Daemon.Update() runspace bug. Walks up from $PWD to find the nearest
    # .env, snapshots prior env-var values, restores them on cd-out.
    try {
      $dotenvRoot = (Get-Item (scoop prefix ps-dotenv) -ErrorAction Stop).Target
      if (-not $dotenvRoot) { $dotenvRoot = scoop prefix ps-dotenv }
      if (Test-Path $dotenvRoot) {
        if ($env:PSModulePath -split ';' -notcontains $dotenvRoot) {
          $env:PSModulePath = "$env:PSModulePath;$dotenvRoot"
        }
        Import-Module Dotenv -Global -ErrorAction Stop

        $global:__dotenvState = @{ Dir = $null; Vars = @{} }

        $global:__dotenvSync = {
          try {
            $target = $null
            $dir = (Get-Location).Path
            while ($dir) {
              if (Test-Path (Join-Path $dir '.env') -PathType Leaf) {
                $target = $dir
                break
              }
              $parent = Split-Path $dir -Parent
              if ($parent -eq $dir) { break }
              $dir = $parent
            }

            if ($target -eq $global:__dotenvState.Dir) { return }

            # Unload prior dir's vars (passing $null removes the var)
            if ($global:__dotenvState.Dir) {
              foreach ($varName in @($global:__dotenvState.Vars.Keys)) {
                [Environment]::SetEnvironmentVariable($varName, $global:__dotenvState.Vars[$varName])
              }
              $global:__dotenvState.Vars.Clear()
              $global:__dotenvState.Dir = $null
            }

            # Load new dir's vars
            if ($target) {
              $global:__dotenvState.Dir = $target
              foreach ($entry in (Read-Dotenv (Join-Path $target '.env'))) {
                $global:__dotenvState.Vars[$entry.Name] = [Environment]::GetEnvironmentVariable($entry.Name)
                $entry.SetEnv()
              }
            }
          }
          catch {
            Write-Warning "dotenv sync failed: $_"
          }
        }

        # Replace the tab-color-only handler with one that does both.
        $ExecutionContext.SessionState.InvokeCommand.LocationChangedAction = {
          Set-TabColorForCurrentPath
          & $global:__dotenvSync
        }

        # LocationChangedAction does not fire for the shell's starting dir.
        & $global:__dotenvSync
      }
    }
    catch {
      Write-Warning "Failed to set up ps-dotenv: $_"
    }
  })

Register-EngineEvent -SourceIdentifier PowerShell.OnIdle -SupportEvent -Action {
  if ($global:__profileDeferredQueue.Count -gt 0) {
    try {
      & $global:__profileDeferredQueue.Dequeue()
    }
    catch {
      Write-Warning "Deferred init error: $_"
    }
  }
  else {
    Unregister-Event -SubscriptionId $EventSubscriber.SubscriptionId -Force
    Remove-Variable -Name '__profileDeferredQueue' -Scope Global -Force -ErrorAction SilentlyContinue
  }
} | Out-Null
