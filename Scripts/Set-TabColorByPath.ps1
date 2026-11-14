# Set-TabColorByPath.ps1
# Dot-source this file then call Register-PathTabColorHook to activate.
#
# DECAC escape sequence: ESC [ 2 ; <fg> ; <bg> , |
# <fg> and <bg> are ANSI palette indices 0-15.
# Windows Terminal 1.15.186+ required. Non-WT hosts no-op gracefully.

# Captured once at module load — Windows process tokens are immutable for the session lifetime.
$script:IsElevated = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
$script:AdminTabColor = @{ Foreground = 15; Background = 9 }  # white on bright red

$script:TabColorMap = [ordered]@{
    "$env:JUNIPER_TRAUMA*"         = @{ Foreground = 15; Background = 4  }  # white on blue
    "$env:JUNIPER_NTDS*"           = @{ Foreground = 0;  Background = 6  }  # black on cyan
    "$env:JUNIPER_REPORTING*"      = @{ Foreground = 15; Background = 5  }  # white on magenta
    "$env:JUNIPER_DATA*"           = @{ Foreground = 0;  Background = 2  }  # black on green
    "$env:JUNIPER_RULES*"          = @{ Foreground = 15; Background = 12 }  # white on bright blue
    "$env:JUNIPER_ISSUES*"         = @{ Foreground = 0;  Background = 3  }  # black on yellow
    "$env:JUNIPER_PI*"             = @{ Foreground = 15; Background = 13 }  # white on bright magenta
    "$env:JUNIPER_DB*"             = @{ Foreground = 0; Background = 10 } # black on bright green
    "$env:PROFILE_HOME*"           = @{ Foreground = 15; Background = 11  }  # white on bright black
    "C:\Windows\System32*"         = @{ Foreground = 15; Background = 1  }  # white on red (warning)
}

# $true when a color is currently applied; prevents spamming reset sequences on every non-matching cd.
$script:LastColorApplied = $false

function Set-WindowsTerminalTabColor {
    <#
    .SYNOPSIS
    Set or reset the Windows Terminal active tab color via the DECAC escape sequence.
    .DESCRIPTION
    Emits ESC[2;<fg>;<bg>,| to set the tab foreground and background to ANSI palette
    indices 0-15. Pass -Reset to restore the profile's default tab color.
    Has no effect (and emits nothing) when $env:WT_SESSION is not set, so this is safe
    to call in VS Code's integrated terminal and other non-WT hosts.
    .EXAMPLE
    Set-WindowsTerminalTabColor -Foreground 15 -Background 4
    Sets the active tab to white-on-blue.
    .EXAMPLE
    Set-WindowsTerminalTabColor -Reset
    Restores the active tab to the profile's default color.
    #>
    [CmdletBinding(DefaultParameterSetName = 'Color')]
    [OutputType([void])]
    param(
        [Parameter(ParameterSetName = 'Color', Mandatory)]
        [ValidateRange(0, 15)]
        [int]$Foreground,

        [Parameter(ParameterSetName = 'Color', Mandatory)]
        [ValidateRange(0, 15)]
        [int]$Background,

        [Parameter(ParameterSetName = 'Reset', Mandatory)]
        [switch]$Reset
    )

    # Zellij swallows the Windows Terminal tab-colour escape.
    if (-not $env:WT_SESSION -or $env:ZELLIJ) { return }

    if ($Reset) {
        [Console]::Write("`e[2,|")
    }
    else {
        [Console]::Write("`e[2;$Foreground;$Background,|")
    }
}

function Set-TabColorForCurrentPath {
    <#
    .SYNOPSIS
    Look up the current location against $script:TabColorMap and apply or reset the tab color.
    .DESCRIPTION
    Iterates $script:TabColorMap in order; the first wildcard pattern that matches the current
    path wins. On a match, calls Set-WindowsTerminalTabColor. When no pattern matches and a
    color was previously applied, emits a reset so the tab returns to its default appearance.
    This is the internal worker called by the LocationChangedAction hook — direct calls are
    supported but rarely needed.
    .EXAMPLE
    Set-TabColorForCurrentPath
    Re-evaluates the current directory and updates the tab color accordingly.
    #>
    [CmdletBinding()]
    [OutputType([void])]
    param()

    if ($script:IsElevated) {
        Set-WindowsTerminalTabColor @script:AdminTabColor
        $script:LastColorApplied = $true
        return
    }

    $path = (Get-Location).Path

    foreach ($pattern in $script:TabColorMap.Keys) {
        $expanded = $ExecutionContext.InvokeCommand.ExpandString($pattern)
        if (($path + '\') -like $expanded) {
            $color = $script:TabColorMap[$pattern]
            Set-WindowsTerminalTabColor @color
            $script:LastColorApplied = $true
            return
        }
    }

    if ($script:LastColorApplied) {
        Set-WindowsTerminalTabColor -Reset
        $script:LastColorApplied = $false
    }
}

function Register-PathTabColorHook {
    <#
    .SYNOPSIS
    Register the LocationChangedAction hook that updates the tab color on every cd.
    .DESCRIPTION
    Assigns a script block to $ExecutionContext.SessionState.InvokeCommand.LocationChangedAction
    that calls Set-TabColorForCurrentPath on each directory change. Safe to call multiple times
    — each call replaces the previous hook. Applies the correct color for the current path
    immediately on registration.
    Has no visible effect on non-Windows Terminal hosts ($env:WT_SESSION is unset).
    .EXAMPLE
    Register-PathTabColorHook
    Activates tab coloring for the current session.
    #>
    [CmdletBinding()]
    [OutputType([void])]
    param()

    $ExecutionContext.SessionState.InvokeCommand.LocationChangedAction = {
        Set-TabColorForCurrentPath
    }.GetNewClosure()

    Set-TabColorForCurrentPath
}

function Unregister-PathTabColorHook {
    <#
    .SYNOPSIS
    Remove the LocationChangedAction hook and reset the tab color.
    .DESCRIPTION
    Clears the LocationChangedAction script block and emits a tab-color reset so the tab
    returns to the profile default. Use this to disable tab coloring for the current session
    without restarting the shell.
    .EXAMPLE
    Unregister-PathTabColorHook
    Disables tab coloring and resets the active tab to its default color.
    #>
    [CmdletBinding()]
    [OutputType([void])]
    param()

    $ExecutionContext.SessionState.InvokeCommand.LocationChangedAction = $null
    Set-WindowsTerminalTabColor -Reset
    $script:LastColorApplied = $false
}
