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
- **Oh My Posh**: Terminal prompt customization with config at `$HOME\.omp.json`
- **Git Bash integration**: Via `$env:CLAUDE_CODE_GIT_BASH_PATH`
- **Navigation system**: Quick access aliases and environment variables for all Juniper projects

### Key Environment Variables
- `$env:GIT_BASH`: Points to Git Bash executable
- `$env:CLAUDE_CODE_GIT_BASH_PATH`: Used by Claude Code for Git operations
- Path additions for Oh My Posh and other tools

#### Juniper Project Environment Variables
- `$env:JUNIPER`: $HOME\Documents\Juniper
- `$env:JUNIPER_SCRIPTS`: $HOME\Documents\Juniper\Scripts
- `$env:JUNIPER_CODE`: $HOME\Documents\Juniper\Code
- `$env:JUNIPER_ISSUES`: $HOME\Documents\Juniper\Issues
- `$env:REPOSITORIES`: $HOME\Documents\Juniper\Code
- `$env:JUNIPER_TRAUMA`: $HOME\Documents\Juniper\Code\juniper-trauma
- `$env:JUNIPER_NTDS`: $HOME\Documents\Juniper\Code\juniper-ntds
- `$env:JUNIPER_REPORTING`: $HOME\Documents\Juniper\Code\juniper-reporting-database
- `$env:JUNIPER_DATA`: $HOME\Documents\Juniper\Code\juniper-data-processing
- `$env:JUNIPER_MCP`: $HOME\Documents\Juniper\Code\mcp-mssql
- `$env:JUNIPER_RULES`: $HOME\Documents\Juniper\Code\juniper-rules
- `$env:JUNIPER_PI`: $HOME\Documents\Juniper\Code\pi-app
- `$env:JUNIPER_DB`: $HOME\Documents\Juniper\Code\juniper-db

## Zellij

The Zellij config is versioned in `zellij/` (`config.kdl`, `layouts/default.kdl`). Zellij finds it through the user-level `ZELLIJ_CONFIG_DIR` environment variable. `zellij/Install-ZellijConfig.ps1` sets that variable, copies the `zellij-tab-title.wasm` plugin into `%APPDATA%\Zellij\data\plugins`, and seeds the plugin's permissions in `%LOCALAPPDATA%\Zellij\cache\permissions.kdl`. It also creates the `Zellij 💻` Start menu shortcut, which runs `zellij-terminal.exe --create 💻` to open the Zellij terminal on the `💻` session, creating it if needed. Panes run `pwsh`. The stock `%APPDATA%\Zellij\config\config.kdl` is unused.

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

### Quick Navigation
```powershell
# Navigate to Juniper project directories using aliases:
cdj     # Juniper root directory
cdjt    # juniper-trauma
cdjn    # juniper-ntds
cdjr    # juniper-reporting-database
cdjd    # juniper-data-processing
cdjm    # mcp-mssql
cdji    # Juniper Issues

# Or use environment variables in scripts:
Set-Location $env:JUNIPER_TRAUMA
Push-Location $env:JUNIPER_REPORTING
```

## Architecture Notes

### Profile Loading Order
1. Profile scripts import `Profile.Common.ps1`
2. ps-dotenv module is loaded and configured
3. Environment variables are set (Git Bash, Oh My Posh paths, Juniper project paths)
4. Oh My Posh is initialized with custom config
5. Custom functions and aliases are defined
6. Pre-approved dotenv directories are configured

### Module Organization
- **SqlServer Module**: Full Microsoft SQL Server PowerShell module (v22.4.5.1) with comprehensive cmdlets for database management, Always On availability groups, and SQL assessment
- **Help System**: Complete PowerShell help documentation for all installed modules

### Custom Functions
- `Set-EnvVar`: Hook function that runs before Oh My Posh render to update dotenv
- **Navigation Functions**: Quick access to all Juniper project directories
  - `Set-JuniperLocation`: Root Juniper directory (aliased as `cdj`)
  - `Set-JuniperTraumaLocation`: juniper-trauma project (aliased as `cdjt`)
  - `Set-JuniperNtdsLocation`: juniper-ntds project (aliased as `cdjn`)
  - `Set-JuniperReportingLocation`: juniper-reporting-database project (aliased as `cdjr`)
  - `Set-JuniperDataLocation`: juniper-data-processing project (aliased as `cdjd`)
  - `Set-JuniperMcpLocation`: mcp-mssql project (aliased as `cdjm`)
  - `Set-JuniperIssuesLocation`: Juniper Issues directory (aliased as `cdji`)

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
- **Scoop package manager**: For ps-dotenv module installation
- **Oh My Posh**: For terminal theming
- **Git Bash**: For Git operations via Claude Code
- **Juniper development environment**: With pre-configured project paths