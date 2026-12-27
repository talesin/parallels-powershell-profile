# PowerShell profile

A PowerShell profile for Windows: shared profile scripts, helper functions, aliases and a Zellij config. `setup.ps1` installs the tools the profile expects on a new machine.

## Prerequisites

- Windows 10 or 11 with Windows PowerShell 5.1, which ships with Windows.
- `winget`. It comes with "App Installer" from the Microsoft Store.
- Nothing else. `setup.ps1` installs PowerShell 7 and Git itself.

## Set up a new machine

`setup.ps1` runs in two phases:

1. **Bootstrap.** Runs in the PowerShell that started it, usually Windows PowerShell 5.1. It installs PowerShell 7 and Git for Windows, and clones this repository when the script runs from GitHub.
2. **Main.** Runs in PowerShell 7. The bootstrap starts `setup.ps1` from the repository in `pwsh` and waits for it. Every other install runs here.

Start it in either of two ways.

### From GitHub

On a machine with nothing on it yet, run this in Windows PowerShell:

```powershell
irm https://raw.githubusercontent.com/talesin/parallels-powershell-profile/main/setup.ps1 | iex
```

The bootstrap puts the repository in the PowerShell 7 profile folder, `Documents\PowerShell`, and the main phase runs from there. What happens depends on the folder:

- A folder that already holds a clone of this repository is updated to the latest commit and used. A clone with local commits or changes that block the update is used as it is. A clone of another repository stops the script.
- A folder that holds other files becomes a clone in place. Files the repository does not track stay. Files the repository replaces are copied first to `Documents\PowerShell.backup-<timestamp>`.
- An empty or absent folder is cloned.

To pass options, such as a different folder, use this form:

```powershell
& ([scriptblock]::Create((irm https://raw.githubusercontent.com/talesin/parallels-powershell-profile/main/setup.ps1))) -Destination C:\src\profile
```

`-Branch <name>` clones a branch other than the default.

The repository must be public for this to work; `irm` sends no credentials.

#### Parallels and the Mac host

Parallels' Shared Profile feature maps the Windows Documents folder to the Mac's Documents folder by default. Then `Documents\PowerShell` is on the Mac, for example `C:\Mac\Home\Documents\PowerShell`, and every VM that maps Documents shares it.

When the default folder is on the Mac host and holds no clone yet, the script asks where to install:

- **Host.** One clone lives on the Mac and every VM that maps the folder shares it. Git and script loading run over the Parallels share. If PowerShell refuses to load the profile, set the execution policy to `Bypass`. Git refuses a repository on the share until the folder is listed as safe, so the script adds it to the user's `safe.directory` setting.
- **VM.** The script points the current user's Documents folder at `%USERPROFILE%\Documents` on the VM disk and clones there. Files in the Mac's Documents folder no longer show in Windows Documents. Other apps see the change after the user signs out and in. Parallels can restore the mapping at sign-in. To keep the change, untick Documents under Options > Sharing > Shared Profile in the VM configuration.

`-Location Host` or `-Location VM` answers the question up front. A folder passed with `-Destination` is used without the question.

With a shared clone on the Mac host, settings for one VM go in `~\.config\env.local.ps1` on that VM. The profile loads that file from `$HOME`, which stays on the VM disk. `Modules` and `Help` in the folder are shared by all the VMs.

### From a local folder

Windows blocks scripts by default, so start `setup.ps1` with a one-off bypass. Run this from the repository folder in Windows PowerShell or PowerShell 7:

```powershell
powershell -ExecutionPolicy Bypass -File .\setup.ps1
```

From a local folder, the script uses that folder and clones nothing.

### Steps

The script runs these steps in order. A step that is not done is installed. A step that is done is upgraded when the table says so, and skipped otherwise.

| Step                   | Phase     | Installs                                                                   | Upgrades on a re-run |
| ---------------------- | --------- | -------------------------------------------------------------------------- | -------------------- |
| `Install-PowerShell`   | bootstrap | PowerShell 7, through winget                                               | no                   |
| `Install-Git`          | bootstrap | Git for Windows, through winget                                            | no                   |
| `Install-Claude`       | main      | Claude Code, through `Scripts\claude-install.ps1`                          | yes, `claude update` |
| `Install-ClaudeSettings` | main    | Claude Code settings, status line, instructions and mods, from `claude\`   | no                   |
| `Install-VSCode`       | main      | Visual Studio Code, through winget                                         | yes                  |
| `Install-OhMyPosh`     | main      | Oh My Posh, through winget                                                 | yes                  |
| `Install-Fonts`        | main      | MesloLGS Nerd Font Mono, through `oh-my-posh font install meslo`           | no                   |
| `Install-TerminalFont` | main      | A Windows Terminal fragment, from `terminal\font.json`, that sets the font | no                   |
| `Install-Neovim`       | main      | Neovim, through winget                                                     | yes                  |
| `Install-VimConfig`    | main      | `~\.vimrc` and `%LOCALAPPDATA%\nvim\init.vim`, which source `vim\vimrc`    | no                   |
| `Install-Zellij`       | main      | Zellij, through winget                                                     | yes                  |
| `Install-ZellijConfig` | main      | The Zellij config, through `zellij\Install-ZellijConfig.ps1`               | no                   |
| `Install-Scoop`        | main      | Scoop, through its installer from `get.scoop.sh`                           | yes, `scoop update`  |
| `Install-Dotenv`       | main      | ps-dotenv, through Scoop from the `insomnia` bucket                        | yes                  |
| `Install-Python`       | main      | The Python Install Manager, through winget, then the default Python        | yes                  |
| `Install-GitHubCli`    | main      | The GitHub CLI (`gh`), through winget                                      | yes                  |
| `Install-DotNet`       | main      | The .NET 10 and 11 SDKs, through winget; 11 is the default                 | yes                  |

A failed step prints a `Retry:` command and the other steps still run. When the script ends, open a new `pwsh` window so `PATH` picks up the installed tools.

### Settings for one machine

Several VMs can share one clone, so the repository holds only what they all share. The steps write to the user's home folder on the VM and never to the repository. Each shared file loads a file for the one machine when it exists:

| File on the VM              | Loaded by            | Holds                                                    |
| --------------------------- | -------------------- | -------------------------------------------------------- |
| `~\.config\env.local.ps1`   | `Profile.Common.ps1` | Environment variables, tab colours and other profile settings |
| `~\.omp.json`               | `Profile.Common.ps1` | An Oh My Posh theme that replaces `omp.json`             |
| `~\.vimrc.local`            | `vim\vimrc`          | Vim and Neovim settings                                  |
| `~\.config\setup.local.ps1` | `setup.ps1`          | Extra setup steps, added with `Add-Step`                 |
| `~\.config\claude-profiles` | `ClaudeLauncher.ps1` | Directories where `claude` starts in fableplan mode      |

### Claude Code settings

`Install-ClaudeSettings` applies the files in `claude\` to `~\.claude`:

- `claude\settings.json` is merged into `~\.claude\settings.json`. Where both set a value, the repository's value wins. Lists such as `permissions.allow` keep the machine's entries and gain the repository's. Keys that only the machine has are kept.
- `claude\statusline.ps1` is copied to `~\.claude\statusline.ps1`, and the `statusLine` setting runs that copy with `pwsh`.
- `claude\CLAUDE.global.md` is copied to `~\.claude\CLAUDE.md`, the instructions Claude Code loads in every project.
- The mods in `claude\mods` are copied to `~\.claude\mods`, and `env.CLAUDE_CODE_PLUGIN_DIRS` is set to those copies, replacing any value the machine had. A session loads them at startup. Run a mod's tests with `claude plugin test claude\mods\<name>`.
  - `agent-model` puts the model in front of each row in the agent panel, for example `haiku 5.5`, in a colour for each model family.
  - `model-router` plans on Fable and executes an approved plan on Sonnet. It is on for runs started with `claude --fableplan`, or in a directory saved with `claude --fableplan --save`.

A file that the step replaces is first copied to `<file>.backup-<timestamp>`.

These settings stay with the machine, so set them in `~\.claude\settings.json`: `model`, `permissions.additionalDirectories`, `extraKnownMarketplaces`, `enabledPlugins` and `autoMode`. The repository sets one `enabledPlugins` entry, which turns off the planning sidebar.

### Options

Each example needs the same `powershell -ExecutionPolicy Bypass -File` prefix until scripts are allowed.

```powershell
.\setup.ps1 -List                  # show each step as done or pending
.\setup.ps1 -Step Install-Claude   # run one step, even when it is done
.\setup.ps1 -WhatIf                # show what would run
```

Bootstrap steps that are still pending run even when `-Step` leaves them out, because the main phase needs them.

## Allow scripts

The profile is a script, so PowerShell must be allowed to run scripts before it loads. To allow them for the current user, with no administrator rights:

```powershell
Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned
```

Windows PowerShell 5.1 and PowerShell 7 keep separate policies. Run the command once in each.

`RemoteSigned` can still refuse a script on a network location, such as the Mac host's folders under `C:\Mac`. There, use `Bypass` in place of `RemoteSigned`.

To allow scripts in one window only:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
```

## Documentation

- [CLAUDE.md](CLAUDE.md) covers the profile layout, the machine-local configuration and the Zellij setup.
- [about_Execution_Policies](https://go.microsoft.com/fwlink/?LinkID=135170) explains each policy.
