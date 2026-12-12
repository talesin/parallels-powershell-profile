<#
.SYNOPSIS
Installs the versioned Zellij configuration for the current user.

.DESCRIPTION
Points Zellij at this directory through the user-level ZELLIJ_CONFIG_DIR
environment variable, copies the zellij-tab-title plugin into Zellij's plugin
directory, seeds the plugin's permission grant, and creates a Start menu
shortcut that opens the Zellij terminal on a named session, creating the
session if it does not exist. Safe to run repeatedly.

.PARAMETER PluginSource
Path or http(s) address of the zellij-tab-title.wasm file to install. Defaults
to the copy in the dotfiles repository on GitHub.

.PARAMETER SessionName
Session the Start menu shortcut attaches to. The shortcut is named
"Zellij <SessionName>".

.EXAMPLE
.\Install-ZellijConfig.ps1

.EXAMPLE
.\Install-ZellijConfig.ps1 -WhatIf
#>
#Requires -Version 7
[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$PluginSource = 'https://raw.githubusercontent.com/talesin/dotfiles/main/zellij-plugins/zellij-tab-title.wasm',

    [ValidateNotNullOrEmpty()]
    [string]$SessionName = '💻'
)

$ErrorActionPreference = 'Stop'

$pluginIsUrl = $PluginSource -match '^https?://'
if (-not $pluginIsUrl -and -not (Test-Path -LiteralPath $PluginSource -PathType Leaf)) {
    throw "Plugin source not found: $PluginSource"
}

# Step 1: ZELLIJ_CONFIG_DIR
if ([Environment]::GetEnvironmentVariable('ZELLIJ_CONFIG_DIR', 'User') -eq $PSScriptRoot) {
    Write-Host "ZELLIJ_CONFIG_DIR already set to $PSScriptRoot"
}
elseif ($PSCmdlet.ShouldProcess('ZELLIJ_CONFIG_DIR (User)', "Set to $PSScriptRoot")) {
    [Environment]::SetEnvironmentVariable('ZELLIJ_CONFIG_DIR', $PSScriptRoot, 'User')
    Write-Host "Set user ZELLIJ_CONFIG_DIR to $PSScriptRoot"
}
$env:ZELLIJ_CONFIG_DIR = $PSScriptRoot

# Step 2: plugin wasm
$pluginDir = Join-Path $env:APPDATA 'Zellij\data\plugins'
$pluginDest = Join-Path $pluginDir 'zellij-tab-title.wasm'
if ($PSCmdlet.ShouldProcess($pluginDest, "Copy $PluginSource")) {
    if (-not (Test-Path -LiteralPath $pluginDir)) {
        New-Item -ItemType Directory -Path $pluginDir -Force | Out-Null
    }
    if ($pluginIsUrl) {
        # Downloaded beside the destination, so a failed download leaves the
        # installed plugin as it was.
        $download = "$pluginDest.download"
        try {
            Invoke-WebRequest -Uri $PluginSource -OutFile $download -UseBasicParsing
            Move-Item -LiteralPath $download -Destination $pluginDest -Force
        }
        finally {
            if (Test-Path -LiteralPath $download) { Remove-Item -LiteralPath $download -Force }
        }
        Write-Host "Downloaded plugin to $pluginDest"
    }
    else {
        Copy-Item -LiteralPath $PluginSource -Destination $pluginDest -Force
        Write-Host "Copied plugin to $pluginDest"
    }
}

# Step 3: permission cache
# The permission prompt renders in a plugin's pane. A background plugin from
# load_plugins has no pane, so the prompt would wait forever. The cache key is
# the config's `file:` path verbatim.
$permFile = Join-Path $env:LOCALAPPDATA 'Zellij\cache\permissions.kdl'
$permBlock = @'
"zellij-tab-title.wasm" {
    ReadApplicationState
    ChangeApplicationState
}
'@
$existing = if (Test-Path -LiteralPath $permFile) { Get-Content -LiteralPath $permFile -Raw } else { '' }
if ($existing -and $existing.Contains('zellij-tab-title.wasm')) {
    Write-Host "Permissions already seeded in $permFile"
}
elseif ($PSCmdlet.ShouldProcess($permFile, 'Seed zellij-tab-title.wasm permissions')) {
    $permDir = Split-Path -Parent $permFile
    if (-not (Test-Path -LiteralPath $permDir)) {
        New-Item -ItemType Directory -Path $permDir -Force | Out-Null
    }
    $prefix = if ($existing -and -not $existing.EndsWith("`n")) { "`n" } else { '' }
    $text = $prefix + ($permBlock -replace "`r`n", "`n") + "`n"
    [IO.File]::AppendAllText($permFile, $text, (New-Object System.Text.UTF8Encoding $false))
    Write-Host "Seeded permissions in $permFile"
}

# Step 4: Start menu launcher
# WScript.Shell cannot write non-ANSI shortcut names or arguments, so the
# shortcut is written through IShellLinkW.
$terminalExe = (Get-Command zellij-terminal.exe -CommandType Application -ErrorAction Ignore | Select-Object -First 1).Source
if (-not $terminalExe) { $terminalExe = Join-Path $env:LOCALAPPDATA 'Zellij\zellij-terminal.exe' }
if (-not (Test-Path -LiteralPath $terminalExe -PathType Leaf)) {
    throw "zellij-terminal.exe is not installed (looked on PATH and at $terminalExe)"
}
$shortcutPath = Join-Path ([Environment]::GetFolderPath('Programs')) "Zellij $SessionName.lnk"
$shortcutArgs = "--create `"$SessionName`""
if ($PSCmdlet.ShouldProcess($shortcutPath, "Create shortcut to $terminalExe $shortcutArgs")) {
    if (-not ('ZellijConfig.ShellLink' -as [type])) {
        Add-Type -Namespace ZellijConfig -Name ShellLink -MemberDefinition @'
[ComImport, Guid("00021401-0000-0000-C000-000000000046")]
class CShellLink { }

[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("000214F9-0000-0000-C000-000000000046")]
interface IShellLinkW {
    void GetPath(IntPtr pszFile, int cch, IntPtr pfd, uint fFlags);
    void GetIDList(out IntPtr ppidl);
    void SetIDList(IntPtr pidl);
    void GetDescription(IntPtr pszName, int cch);
    void SetDescription([MarshalAs(UnmanagedType.LPWStr)] string pszName);
    void GetWorkingDirectory(IntPtr pszDir, int cch);
    void SetWorkingDirectory([MarshalAs(UnmanagedType.LPWStr)] string pszDir);
    void GetArguments(IntPtr pszArgs, int cch);
    void SetArguments([MarshalAs(UnmanagedType.LPWStr)] string pszArgs);
    void GetHotkey(out short pwHotkey);
    void SetHotkey(short wHotkey);
    void GetShowCmd(out int piShowCmd);
    void SetShowCmd(int iShowCmd);
    void GetIconLocation(IntPtr pszIconPath, int cch, out int piIcon);
    void SetIconLocation([MarshalAs(UnmanagedType.LPWStr)] string pszIconPath, int iIcon);
    void SetRelativePath([MarshalAs(UnmanagedType.LPWStr)] string pszPathRel, uint dwReserved);
    void Resolve(IntPtr hwnd, uint fFlags);
    void SetPath([MarshalAs(UnmanagedType.LPWStr)] string pszFile);
}

public static void Save(string linkPath, string target, string arguments, string workingDirectory, string description) {
    var link = (IShellLinkW)new CShellLink();
    link.SetPath(target);
    link.SetArguments(arguments);
    link.SetWorkingDirectory(workingDirectory);
    link.SetDescription(description);
    link.SetIconLocation(target, 0);
    ((System.Runtime.InteropServices.ComTypes.IPersistFile)link).Save(linkPath, true);
}
'@
    }
    [ZellijConfig.ShellLink]::Save($shortcutPath, $terminalExe, $shortcutArgs, $HOME, "Zellij terminal, session $SessionName")
    Write-Host "Created Start menu shortcut $shortcutPath"
}

Write-Host 'Quit the Zellij tray app so it restarts with the new environment.'
