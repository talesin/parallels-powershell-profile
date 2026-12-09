<#
.SYNOPSIS
Bootstraps a new Windows machine with PowerShell 7, Git for Windows and Claude Code.

.DESCRIPTION
Runs under Windows PowerShell 5.1, so it works before pwsh exists. Each install
is a named step with a done-check. By default every step whose done-check fails
runs, in order. A failed step is reported and the remaining steps still run.
Safe to run repeatedly. Needs no administrator rights beyond what winget asks for.

Steps, in order:
  Install-PowerShell  PowerShell 7 through winget
  Install-Git         Git for Windows through winget
  Install-Claude      Claude Code through Scripts\claude-install.ps1, run in pwsh 7

.PARAMETER Step
Run only the named steps, even when their done-check passes. An unknown name is
an error that lists the valid names.

.PARAMETER List
Print each step with its description and whether it is done or pending, then exit.

.EXAMPLE
powershell -ExecutionPolicy Bypass -File .\setup.ps1

.EXAMPLE
.\setup.ps1 -List

.EXAMPLE
.\setup.ps1 -Step Install-Claude

.EXAMPLE
.\setup.ps1 -WhatIf
#>
#Requires -Version 5.1
[CmdletBinding(SupportsShouldProcess)]
param(
    [string[]]$Step,

    [switch]$List
)

$ErrorActionPreference = 'Stop'

$script:Steps = New-Object System.Collections.Generic.List[object]

function Add-Step {
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$Description,
        [Parameter(Mandatory)][scriptblock]$Test,
        [Parameter(Mandatory)][scriptblock]$Action
    )
    $script:Steps.Add([pscustomobject]@{
            Name        = $Name
            Description = $Description
            Test        = $Test
            Action      = $Action
        })
}

function Test-FileUnder {
    # False when the base directory is unset, as with $env:ProgramFiles off Windows.
    param([string]$Base, [string]$RelativePath)
    if ([string]::IsNullOrEmpty($Base)) { return $false }
    return (Test-Path -LiteralPath (Join-Path $Base $RelativePath) -PathType Leaf)
}

function Get-PwshPath {
    # The installed path is checked first because PATH in a session that started
    # before the winget install does not include it.
    if (Test-FileUnder $env:ProgramFiles 'PowerShell\7\pwsh.exe') {
        return (Join-Path $env:ProgramFiles 'PowerShell\7\pwsh.exe')
    }
    $cmd = Get-Command pwsh -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($cmd) { return $cmd.Source }
    return $null
}

function Invoke-Winget {
    param([Parameter(Mandatory)][string[]]$WingetArgs)
    if (-not (Get-Command winget -ErrorAction SilentlyContinue)) {
        throw 'winget not found. Install or update "App Installer" from the Microsoft Store, then retry.'
    }
    & winget @WingetArgs
    if ($LASTEXITCODE -ne 0) {
        throw "winget $($WingetArgs -join ' ') failed with exit code $LASTEXITCODE"
    }
}

Add-Step -Name 'Install-PowerShell' -Description 'PowerShell 7 (winget Microsoft.PowerShell)' -Test {
    (Test-FileUnder $env:ProgramFiles 'PowerShell\7\pwsh.exe') -or
    [bool](Get-Command pwsh -ErrorAction SilentlyContinue)
} -Action {
    Invoke-Winget -WingetArgs @('install', '--id', 'Microsoft.PowerShell', '-e', '--source', 'winget',
        '--accept-package-agreements', '--accept-source-agreements')
}

Add-Step -Name 'Install-Git' -Description 'Git for Windows (winget Git.Git)' -Test {
    Test-FileUnder $env:ProgramFiles 'Git\bin\bash.exe'
} -Action {
    Invoke-Winget -WingetArgs @('install', '--id', 'Git.Git', '-e', '--source', 'winget',
        '--accept-package-agreements', '--accept-source-agreements')
}

Add-Step -Name 'Install-Claude' -Description 'Claude Code (Scripts\claude-install.ps1 in pwsh 7)' -Test {
    (Test-FileUnder $HOME '.local\bin\claude.exe') -or
    [bool](Get-Command claude -ErrorAction SilentlyContinue)
} -Action {
    $pwshExe = Get-PwshPath
    if (-not $pwshExe) {
        throw 'pwsh not found. Run Install-PowerShell first.'
    }
    $installer = Join-Path $PSScriptRoot 'Scripts\claude-install.ps1'
    if (-not (Test-Path -LiteralPath $installer -PathType Leaf)) {
        throw "Installer not found: $installer"
    }
    & $pwshExe -NoProfile -ExecutionPolicy Bypass -File $installer
    if ($LASTEXITCODE -ne 0) {
        throw "claude-install.ps1 failed with exit code $LASTEXITCODE"
    }
}

$validNames = @($script:Steps | ForEach-Object { $_.Name })

if ($Step) {
    $unknown = @($Step | Where-Object { $validNames -notcontains $_ })
    if ($unknown.Count -gt 0) {
        throw "Unknown step: $($unknown -join ', '). Valid steps: $($validNames -join ', ')"
    }
}

if ($List) {
    foreach ($s in $script:Steps) {
        $state = if (& $s.Test) { 'done' } else { 'pending' }
        Write-Host ('{0,-20} {1,-8} {2}' -f $s.Name, $state, $s.Description)
    }
    exit 0
}

if ($env:OS -ne 'Windows_NT') {
    Write-Host 'setup.ps1 only runs on Windows. Use -List to see the steps.'
    exit 1
}

$failures = New-Object System.Collections.Generic.List[object]

foreach ($s in $script:Steps) {
    $named = [bool]$Step -and ($Step -contains $s.Name)
    if ($Step -and -not $named) { continue }

    if (-not $named -and (& $s.Test)) {
        Write-Host "$($s.Name): already installed"
        continue
    }

    if (-not $PSCmdlet.ShouldProcess($s.Name, $s.Description)) { continue }

    Write-Host "$($s.Name): running"
    try {
        & $s.Action
        Write-Host "$($s.Name): done"
    }
    catch {
        Write-Host "$($s.Name): failed"
        $failures.Add([pscustomobject]@{ Name = $s.Name; Message = $_.Exception.Message })
    }
}

if ($failures.Count -gt 0) {
    Write-Host ''
    Write-Host 'Failed steps:'
    foreach ($f in $failures) {
        Write-Host "  $($f.Name): $($f.Message)"
        Write-Host "  Retry: .\setup.ps1 -Step $($f.Name)"
    }
}

if (-not $WhatIfPreference) {
    Write-Host ''
    Write-Host 'Open a new pwsh window so PATH picks up pwsh, git and claude.'
}

if ($failures.Count -gt 0) { exit 1 }
