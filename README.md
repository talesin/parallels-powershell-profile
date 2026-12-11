# PowerShell profile

A PowerShell profile for Windows: shared profile scripts, helper functions, aliases and a Zellij config. `setup.ps1` installs the tools the profile expects on a new machine.

## Prerequisites

- Windows 10 or 11 with Windows PowerShell 5.1, which ships with Windows.
- `winget`. It comes with "App Installer" from the Microsoft Store.
- Nothing else. `setup.ps1` installs PowerShell 7 and Git itself.

## Set up a new machine

`setup.ps1` runs in two phases:

1. **Bootstrap.** Runs in the PowerShell that started it, usually Windows PowerShell 5.1. It installs PowerShell 7 and Git for Windows, and clones this repository if you ran the script from GitHub.
2. **Main.** Runs in PowerShell 7. The bootstrap starts `setup.ps1` from the repository in `pwsh` and waits for it. Every other install runs here.

Start it in either of two ways.

### From GitHub

On a machine with nothing on it yet, run this in Windows PowerShell:

```powershell
irm https://raw.githubusercontent.com/talesin/parallels-powershell-profile/main/setup.ps1 | iex
```

The bootstrap clones the repository into the PowerShell 7 profile folder, `Documents\PowerShell`, and the main phase runs from that clone. If the folder already holds a clone, the script uses it as it is. To pass options, such as a different folder, use this form:

```powershell
& ([scriptblock]::Create((irm https://raw.githubusercontent.com/talesin/parallels-powershell-profile/main/setup.ps1))) -Destination C:\src\profile
```

`-Branch <name>` clones a branch other than the default.

The repository must be public for this to work; `irm` sends no credentials.

### From a local folder

Windows blocks scripts by default, so start `setup.ps1` with a one-off bypass. Run this from the repository folder in Windows PowerShell or PowerShell 7:

```powershell
powershell -ExecutionPolicy Bypass -File .\setup.ps1
```

From a local folder, the script uses that folder and clones nothing.

### Steps

The script runs these steps in order and skips any that are already done:

| Step                 | Phase     | Installs                                          |
| -------------------- | --------- | ------------------------------------------------- |
| `Install-PowerShell` | bootstrap | PowerShell 7, through winget                      |
| `Install-Git`        | bootstrap | Git for Windows, through winget                   |
| `Install-Claude`     | main      | Claude Code, through `Scripts\claude-install.ps1` |

A failed step prints a `Retry:` command and the other steps still run. When the script ends, open a new `pwsh` window so `PATH` picks up `pwsh`, `git` and `claude`.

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

`RemoteSigned` can still refuse a script on a network location, such as a Parallels shared folder under `C:\Mac`. There, use `Bypass` in place of `RemoteSigned`.

To allow scripts in one window only:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
```

## Documentation

- [CLAUDE.md](CLAUDE.md) covers the profile layout, the machine-local configuration and the Zellij setup.
- [about_Execution_Policies](https://go.microsoft.com/fwlink/?LinkID=135170) explains each policy.
