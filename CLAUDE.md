# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Repository Overview

This is a PowerShell configuration directory containing user profiles, custom modules, scripts, and help documentation. The directory structure follows the standard PowerShell user profile organization:

- **Profile Scripts**: PowerShell and VS Code profiles that import shared configuration
- **Profile.Common.ps1**: Shared configuration imported by all profiles
- **Modules/**: Custom and installed PowerShell modules (currently includes SqlServer module)
- **Scripts/**: Custom PowerShell scripts and utilities
- **Help/**: PowerShell help documentation for various modules
- **zellij/**: Zellij terminal configuration and install script

## References

For relevant documentation and agent guides see `Z:\_references`

## Environment Setup

### PowerShell Profile Configuration
The profiles (`Microsoft.PowerShell_profile.ps1` and `Microsoft.VSCode_profile.ps1`) now use a shared import system:
- Both profiles import `Profile.Common.ps1` for all shared configuration
- **ps-dotenv module**: For .env file support with pre-approved directories
- **Oh My Posh**: Terminal prompt customization with the theme in `omp.json`, or `$HOME\.omp.json` when one machine has its own
- **Git Bash integration**: Via `$env:CLAUDE_CODE_GIT_BASH_PATH`

### Key Environment Variables
- `$env:GIT_BASH`: Points to Git Bash executable
- `$env:CLAUDE_CODE_GIT_BASH_PATH`: Used by Claude Code for Git operations
- Path additions for Oh My Posh and other tools, after the saved machine and user `PATH`, which each new shell reads again. A Zellij server or VS Code started before an install passes its old `PATH` on to new shells. The inherited entries stay first.

## New machine setup

`setup.ps1` sets up a new Windows machine. It runs from a local folder (`powershell -ExecutionPolicy Bypass -File .\setup.ps1`) or from GitHub as a downloaded string (`irm <raw url> | iex`, or `& ([scriptblock]::Create((irm <raw url>))) -Param ...`). Windows PowerShell 5.1 parses the file, so keep it ASCII-only and free of pwsh-only syntax.

Two phases:
- **Bootstrap** runs in the starting host, usually 5.1: `Install-PowerShell` and `Install-Git` through winget. Then, when started from GitHub (`$PSScriptRoot` empty), it clones the repo to `-Destination` (default `Documents\PowerShell`). An existing clone there is checked against `-RepositoryUrl` (`Get-RepositoryKey` treats the https and ssh addresses as equal; another repo is an error) and fast-forwarded (`Update-Clone`: fetch from `-RepositoryUrl`, `merge --ff-only`; a failed update is reported and the clone is used as it is). A non-empty folder that is not a clone becomes one in place (`Convert-FolderToClone`: `git init`, fetch, copy files the repo replaces to `<dest>.backup-<timestamp>`, forced checkout; the `.git` folder is removed on failure). An empty or absent folder is cloned. `Get-Repository` takes the destination as a parameter, because `$script:` assignments are not visible to functions when the script runs as a string.
- **Main** runs in pwsh 7: `Install-Claude` (runs `Scripts\claude-install.ps1`), `Install-ClaudeSettings` (see Claude Code settings below), `Install-VSCode`, `Install-OhMyPosh`, `Install-Fonts` (`oh-my-posh font install meslo`), `Install-TerminalFont` (copies `terminal\font.json` to the user's Windows Terminal fragments folder), `Install-Neovim`, `Install-VimConfig` (writes `~\.vimrc` and `%LOCALAPPDATA%\nvim\init.vim`, each a stub that sources `vim\vimrc`), `Install-Zellij`, `Install-ZellijConfig`, `Install-Scoop` (downloads the installer from `get.scoop.sh` and runs it in a separate pwsh), `Install-Dotenv` (adds the `insomnia` bucket, `https://github.com/insomnimus/scoop-bucket`, then `scoop install insomnia/ps-dotenv`; ps-dotenv is in no standard bucket and not on the PowerShell Gallery), `Install-Python` (winget `Python.PythonInstallManager`, then `pymanager install --yes default`; done when `pymanager list --one -f=exe` names a runtime, because the `python.exe` alias in `WindowsApps` exists before any runtime does), `Install-GitHubCli` (winget `GitHub.cli`) and `Install-DotNet` (winget `Microsoft.DotNet.SDK.10` and `Microsoft.DotNet.SDK.11`; with no `global.json`, `dotnet` runs the highest SDK installed, so 11 is the default without any setting). Unless the bootstrap is already running in pwsh 7 from a file in the repo, it starts `pwsh -File <repo>\setup.ps1 -SkipBootstrap` and passes on `-Step` and `-WhatIf`.

When `-Destination` is not passed and the default is on the Mac host (`Test-PathOnHost`: UNC, `C:\Mac`, network drive, or reparse point to UNC) with no clone yet, `Resolve-Destination` asks Host or VM, or takes `-Location Host|VM`. Host keeps the shared path. `Add-SafeDirectory` adds the folder to the user's git `safe.directory` when git reports dubious ownership, taking the entry from git's message. VM runs `Set-LocalDocumentsFolder` (Documents known folder in `User Shell Folders` set to `%USERPROFILE%\Documents`) and clones into `<that>\PowerShell`.

A step whose done-check fails runs its `-Action`. A step whose done-check passes runs its `-Update` scriptblock when it has one (`claude update`, or `Install-WingetPackage`, which upgrades an installed package) and is skipped otherwise. A failed step is reported with a `Retry:` line and the rest still run. `-List` prints each step's phase and whether it is `done` or `pending`. `-Step <name>[,<name>]` runs the named steps even when done; pending bootstrap steps always run. `-WhatIf` prints what would run.

To add a step, call `Add-Step -Name -Phase Main -Description -Test {done-check} -Action {install} [-Update {upgrade}]` before the runner in `setup.ps1`. Use `-Phase Bootstrap` only for something the main phase or the clone needs. Scriptblocks can call the helpers (`Install-WingetPackage`, `Get-CommandPath`, `Join-Base`, `Test-FileUnder`, `Test-SameContent`, `Set-FileContent`, `Get-PwshPath`, `Get-GitPath`) and use `$script:RepoRoot`.

Several VMs share one clone, so a step must not write to the repository. Steps write under `$HOME`, `%APPDATA%` or `%LOCALAPPDATA%` on the VM, and a shared file that one machine may need to change loads a local file when it exists (see Machine-local configuration). `setup.ps1` itself dot-sources `~\.config\setup.local.ps1` after its own steps are registered, so one machine can add steps with `Add-Step`.

When run from a string, the script never calls `exit`, because that would close the user's window. It sets `$LASTEXITCODE` instead.

## Claude Code settings

`claude\` holds the Claude Code configuration every machine shares. `Install-ClaudeSettings` applies it to `~\.claude`:

- `claude\settings.json` is merged into `~\.claude\settings.json` by `Merge-Settings`: objects merge key by key, lists become the machine's entries followed by the repo entries it lacks, and for any other value the repo wins. Keys only the machine has are kept. `Get-ClaudeBaseSettings` adds `statusLine` and `env.CLAUDE_CODE_PLUGIN_DIRS`, because both name the machine's home folder.
- `claude\statusline.ps1` is copied to `~\.claude\statusline.ps1`. It is a copy because execution policy can block a script on the Mac share, and it runs under `pwsh` because Windows PowerShell reads its UTF-8 block characters as ANSI. Line 1 is the working directory with `$HOME` as `~`, `[wt:<name>]` in a worktree, the git branch with staged (`+S`) and unstaged (`~M`) file counts, and the model. Line 2 is a 10-cell context bar (yellow from 70%, red from 90%), the cost, the duration and the five-hour rate limit when present. When `COLUMNS` is set and line 1 plus the router's 16-cell suffix does not fit in `COLUMNS - 4`, line 1 splits and the status line has three lines: the directory (only its last folder name when the whole path is too wide), then `[wt:<name>]`, the branch and the model, then the bar. The model stays on the line before the bar, where the model-router mod appends the route. Percentages and times are rounded down, git runs with `--no-optional-locks`, and an empty or invalid payload prints nothing. It always exits 0, because Claude Code discards the output otherwise.
- `claude\mods\agent-model\` is a Claude Code mod (a plugin with a hooks module) that puts the agent's model in front of each agent panel row, coloured by family. Its three runtime files are copied to `~\.claude\mods\agent-model`; `register.test.ts` is not.
- `claude\mods\model-router\` is a mod that sends main-thread requests to a model per phase: `plan` (in plan mode) to Fable, `exec` (after a plan is approved, until the next typed prompt) to Sonnet at medium effort, and `base` to the session's model. `/route` shows the state, turns routing on or off and sets a phase's model and effort. Routing is off unless the run sets `CLAUDE_MODEL_ROUTER=on` (see `claude` under Custom Functions), and subagent requests are never routed. It adds the route to the model line of the status line. Its runtime files (`.claude-plugin\plugin.json`, `hooks\hooks.json`, `hooks\register.ts`, `hooks\route.ts`, `types\index.d.ts`) are copied to `~\.claude\mods\model-router`; the two test files are not.
- The mods are copies because Claude Code can generate `types\` and `tsconfig.json` beside a mod, and the clone can be shared. A session loads them at startup through `env.CLAUDE_CODE_PLUGIN_DIRS`, which the step sets to both copies joined with `;`, taken from `Get-ClaudeMods`, overwriting the machine's value. A new mod or runtime file must be added to `Get-ClaudeMods`. Check a mod with `claude plugin validate` and `claude plugin test`.
- `claude\settings.json` turns off the planning sidebar (`enabledPlugins["cc-plugin-plan@builtin"] = false`), because routing follows plan mode.
- `claude\CLAUDE.global.md` is copied to `~\.claude\CLAUDE.md`. It has another name in the repo so that Claude Code does not load it as project instructions for the `claude\` folder.

The step is done when the copies match and `Test-SettingsContain` finds every repo value in the machine's settings. The comparison is by value, so Claude Code writing the file in another layout does not run the step again. An invalid `settings.json` fails the step and nothing is written.

Keep machine-specific keys out of `claude\settings.json`: `model`, `permissions.additionalDirectories`, `extraKnownMarketplaces`, `enabledPlugins` and `autoMode`. The one exception is the `enabledPlugins` entry for the planning sidebar.

## Machine-local configuration

`Profile.Common.ps1` dot-sources `~/.config/env.local.ps1` when it exists, after the profile's own functions and aliases are defined, so the file can call them and override defaults. It lives outside the repo and holds anything specific to one machine or employer. `$HOME` is on the VM disk, so this file is where per-VM settings go when the repo is a shared clone on the Mac host. Hooks it can set:

- `$env:REPOSITORIES`: base directory that `cdgit` and `Get-GitLocations` scan for repositories and worktrees
- `$env:GIT_EXTRA_LOCATIONS`: semicolon-separated extra repository paths outside that base directory
- `Add-TabColorRule -Path <dir> -Foreground <0-15> -Background <0-15>`: Windows Terminal tab colour for a directory tree

```powershell
$env:REPOSITORIES = "$HOME\Projects"
$env:GIT_EXTRA_LOCATIONS = "$HOME\Notes;$HOME\dotfiles"

if (Get-Command Add-TabColorRule -ErrorAction SilentlyContinue) {
  Add-TabColorRule -Path "$HOME\Projects\my-repo" -Foreground 15 -Background 4  # white on blue
}
```

Other files for one machine, all outside the repo:

- `~\.omp.json`: an Oh My Posh theme. `Profile.Common.ps1` uses it when it exists and the repo's `omp.json` otherwise.
- `~\.vimrc.local`: sourced at the end of `vim\vimrc`, which both Vim and Neovim load.
- `~\.config\setup.local.ps1`: extra `setup.ps1` steps.
- `~\.config\claude-profiles`: which directories start `claude` in fableplan mode. Each line is `fableplan <path>` or `no-fableplan <path>`, where the path is the rest of the line. The longest path equal to or above the current directory wins; `/` matches everything. Blank lines, `#` lines and the `default`, `primary` and `secondary` lines of a dotfiles config are skipped.

## Zellij

The Zellij config is versioned in `zellij/` (`config.kdl`, `layouts/default.kdl`). Zellij finds it through the user-level `ZELLIJ_CONFIG_DIR` environment variable. `zellij/Install-ZellijConfig.ps1` sets that variable, unless it already names the folder another way (the share is reachable as `\\Mac\Home`, through the `C:\Mac\Home` symbolic link and as the mapped `Z:` drive, so the installer and `setup.ps1` compare the final paths Windows resolves, not the text). It then downloads the `zellij-tab-title.wasm` plugin from the dotfiles repository on GitHub (`-PluginSource` takes another address or a local path) into `%APPDATA%\Zellij\data\plugins`, and seeds the plugin's permissions in `%LOCALAPPDATA%\Zellij\cache\permissions.kdl`. It also creates the `Zellij 💻` Start menu shortcut, which runs `zellij-terminal.exe --create 💻` to open the Zellij terminal on the `💻` session, creating it if needed. Panes run `pwsh`. The stock `%APPDATA%\Zellij\config\config.kdl` is unused.

## Development Commands

### PowerShell Module Management
```powershell
# Import custom modules
Import-Module .\Modules\SqlServer\22.4.5.1\SqlServer.psm1

# Check module information
Get-Module -ListAvailable
```

### Network Utilities
```powershell
# Run port redirection script
.\redirect-port.ps1
```

### Dotenv Management
```powershell
# Update environment variables from .env files
Dotenv\Update-Dotenv

# Approve directories for automatic .env loading
Approve-DotenvDir -Path "C:\dev" -Recurse
```

## Architecture Notes

### Profile Loading Order
1. Profile scripts import `Profile.Common.ps1`
2. ps-dotenv module is loaded and configured
3. Environment variables are set (Git Bash, Oh My Posh paths)
4. Oh My Posh is initialized with custom config
5. Custom functions and aliases are defined
6. `~/.config/env.local.ps1` is dot-sourced if present
7. Pre-approved dotenv directories are configured

### Module Organization
- **SqlServer Module**: Full Microsoft SQL Server PowerShell module (v22.4.5.1) with comprehensive cmdlets for database management, Always On availability groups, and SQL assessment
- **Help System**: Complete PowerShell help documentation for all installed modules

### Custom Functions
- `Set-EnvVar`: Hook function that runs before Oh My Posh render to update dotenv
- `cdgit` (`Set-GitLocation` in `GitLocation.ps1`): a worktree menu with no arguments, a switch by folder or branch name, and `-New <branch>` / `-Remove <name-or-branch>`, which create or remove a worktree of the current repository without prompts
- `claude` (`Invoke-Claude` in `ClaudeLauncher.ps1`): runs the `claude` executable with the same arguments. `--fableplan` adds `--model opus` and turns the model-router mod on for the run, `--no-fableplan` does not, and either with `--save` records the current directory in `~\.config\claude-profiles` and starts nothing. `-FablePlan`, `-NoFablePlan` and `-Save` mean the same; they are matched whole, in any case, and are not declared parameters, because `-n` (Claude's `--name`) would then be short for `-NoFablePlan`. Subcommands such as `update` are never routed. PowerShell removes a bare `--` from a function's arguments, so write `'--'`.

## Working with this Repository

### Testing Profile Changes
```powershell
# Reload profile (automatically loads Profile.Common.ps1)
. $PROFILE

# Test specific profile
. $PROFILE.AllUsersAllHosts

# Test shared configuration directly
. .\Profile.Common.ps1
```

### Module Development
When working with PowerShell modules in the Modules/ directory:
1. Follow PowerShell module manifest (.psd1) conventions
2. Use proper PowerShell cmdlet naming (Verb-Noun)
3. Include appropriate help documentation

### Script Development
Scripts in the Scripts/ directory should:
- Follow PowerShell best practices
- Include proper error handling
- Use approved verbs for function names
- Include comment-based help

## Integration Points

The configuration integrates with:
- **Scoop package manager**: For ps-dotenv module installation. `setup.ps1` installs both; `Profile.Common.ps1` skips dotenv quietly when `scoop` is not on PATH
- **Oh My Posh**: For terminal theming
- **Git Bash**: For Git operations via Claude Code