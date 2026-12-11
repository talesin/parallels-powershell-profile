<#
.SYNOPSIS
Sets up a new Windows machine for this PowerShell profile.

.DESCRIPTION
Runs in two phases.

The bootstrap phase runs in whichever PowerShell started the script, usually
Windows PowerShell 5.1. It installs PowerShell 7 and Git for Windows. When the
script was not started from a local copy of the repository, it then clones the
repository to -Destination.

The main phase always runs in PowerShell 7. Unless the bootstrap phase is
already running in pwsh 7 from the repository, it starts setup.ps1 from the
repository in pwsh 7 and waits for it.

Each install is a named step with a done-check. A step runs only when its
done-check fails. A failed step is reported and the remaining steps still run.
Safe to run repeatedly. Needs no administrator rights beyond what winget asks for.

The script works from a local folder:
  powershell -ExecutionPolicy Bypass -File .\setup.ps1
and straight from GitHub:
  & ([scriptblock]::Create((irm https://raw.githubusercontent.com/talesin/parallels-powershell-profile/main/setup.ps1)))

Steps, in order:
  Install-PowerShell  bootstrap  PowerShell 7 through winget
  Install-Git         bootstrap  Git for Windows through winget
  Install-Claude      main       Claude Code through Scripts\claude-install.ps1

.PARAMETER Step
Run only the named main steps, and run the named steps even when their
done-check passes. Bootstrap steps that are pending always run, because the main
phase needs them. An unknown name is an error that lists the valid names.

.PARAMETER List
Print each step with its phase, description and whether it is done or pending,
then exit.

.PARAMETER Destination
Where to clone the repository when the script runs from GitHub. Defaults to the
PowerShell 7 profile folder, Documents\PowerShell. An existing clone there is
used as it is. Ignored when the script runs from a local copy.

.PARAMETER RepositoryUrl
The repository to clone when the script runs from GitHub.

.PARAMETER Branch
The branch to clone. Defaults to the repository's default branch.

.PARAMETER SkipBootstrap
Run only the main phase. The bootstrap phase passes this when it hands over to
pwsh 7; there is no need to pass it by hand.

.EXAMPLE
powershell -ExecutionPolicy Bypass -File .\setup.ps1

.EXAMPLE
& ([scriptblock]::Create((irm https://raw.githubusercontent.com/talesin/parallels-powershell-profile/main/setup.ps1))) -Destination C:\src\profile

.EXAMPLE
.\setup.ps1 -List

.EXAMPLE
.\setup.ps1 -Step Install-Claude

.EXAMPLE
.\setup.ps1 -WhatIf
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [string[]]$Step,

    [switch]$List,

    [string]$Destination = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'PowerShell'),

    [string]$RepositoryUrl = 'https://github.com/talesin/parallels-powershell-profile.git',

    [string]$Branch,

    [switch]$SkipBootstrap
)

$ErrorActionPreference = 'Stop'

# pwsh -File passes "-Step a,b" as one string, so split on commas.
$Step = @($Step | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })

# Empty when the script runs from a downloaded string rather than a file.
$script:RepoRoot = $PSScriptRoot
$script:Cmdlet = $PSCmdlet
$script:Steps = New-Object System.Collections.Generic.List[object]
$script:Failures = New-Object System.Collections.Generic.List[object]
$script:ExitCode = 0

function Add-Step {
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][ValidateSet('Bootstrap', 'Main')][string]$Phase,
        [Parameter(Mandatory)][string]$Description,
        [Parameter(Mandatory)][scriptblock]$Test,
        [Parameter(Mandatory)][scriptblock]$Action
    )
    $script:Steps.Add([pscustomobject]@{
            Name        = $Name
            Phase       = $Phase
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

function Get-ToolPath {
    # The installed path is checked first because PATH in a session that started
    # before the winget install does not include it.
    param([string]$RelativePath, [string]$CommandName)
    if (Test-FileUnder $env:ProgramFiles $RelativePath) {
        return (Join-Path $env:ProgramFiles $RelativePath)
    }
    $cmd = Get-Command $CommandName -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($cmd) { return $cmd.Source }
    return $null
}

function Get-PwshPath { Get-ToolPath 'PowerShell\7\pwsh.exe' 'pwsh' }

function Get-GitPath { Get-ToolPath 'Git\cmd\git.exe' 'git' }

function Update-SessionPath {
    # Picks up PATH entries that winget installs added, for this session and the
    # pwsh it starts.
    $machine = [Environment]::GetEnvironmentVariable('Path', 'Machine')
    $user = [Environment]::GetEnvironmentVariable('Path', 'User')
    $env:Path = (@($machine, $user) | Where-Object { $_ }) -join ';'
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

function Get-RetryCommand {
    param([string]$StepName)
    if ($script:RepoRoot) {
        $path = Join-Path $script:RepoRoot 'setup.ps1'
        return "powershell -ExecutionPolicy Bypass -File `"$path`" -Step $StepName"
    }
    return "run the setup command from GitHub again, with -Step $StepName"
}

Add-Step -Name 'Install-PowerShell' -Phase Bootstrap -Description 'PowerShell 7 (winget Microsoft.PowerShell)' -Test {
    [bool](Get-PwshPath)
} -Action {
    Invoke-Winget -WingetArgs @('install', '--id', 'Microsoft.PowerShell', '-e', '--source', 'winget',
        '--accept-package-agreements', '--accept-source-agreements')
}

Add-Step -Name 'Install-Git' -Phase Bootstrap -Description 'Git for Windows (winget Git.Git)' -Test {
    Test-FileUnder $env:ProgramFiles 'Git\bin\bash.exe'
} -Action {
    Invoke-Winget -WingetArgs @('install', '--id', 'Git.Git', '-e', '--source', 'winget',
        '--accept-package-agreements', '--accept-source-agreements')
}

Add-Step -Name 'Install-Claude' -Phase Main -Description 'Claude Code (Scripts\claude-install.ps1)' -Test {
    (Test-FileUnder $HOME '.local\bin\claude.exe') -or
    [bool](Get-Command claude -ErrorAction SilentlyContinue)
} -Action {
    $installer = Join-Path $script:RepoRoot 'Scripts\claude-install.ps1'
    if (-not (Test-Path -LiteralPath $installer -PathType Leaf)) {
        throw "Installer not found: $installer"
    }
    # A separate process, because the installer calls exit.
    & (Get-PwshPath) -NoProfile -ExecutionPolicy Bypass -File $installer
    if ($LASTEXITCODE -ne 0) {
        throw "claude-install.ps1 failed with exit code $LASTEXITCODE"
    }
}

function Invoke-Phase {
    param([Parameter(Mandatory)][string]$Phase)
    foreach ($s in $script:Steps) {
        if ($s.Phase -ne $Phase) { continue }
        $named = $Step -contains $s.Name
        # Pending bootstrap steps run even when -Step leaves them out: the main
        # phase needs them.
        if ($Step -and -not $named -and $Phase -eq 'Main') { continue }

        if (-not $named -and (& $s.Test)) {
            Write-Host "$($s.Name): already installed"
            continue
        }

        if (-not $script:Cmdlet.ShouldProcess($s.Name, $s.Description)) { continue }

        Write-Host "$($s.Name): running"
        try {
            & $s.Action
            Write-Host "$($s.Name): done"
        }
        catch {
            Write-Host "$($s.Name): failed"
            $script:Failures.Add([pscustomobject]@{ Name = $s.Name; Message = $_.Exception.Message })
        }
    }
}

function Get-Repository {
    # Returns the clone's path, or $null when -WhatIf skips the clone.
    if (Test-Path -LiteralPath (Join-Path $Destination '.git')) {
        Write-Host "Repository: using the clone in $Destination"
        return $Destination
    }
    if ((Test-Path -LiteralPath $Destination) -and
        @(Get-ChildItem -LiteralPath $Destination -Force).Count -gt 0) {
        throw "$Destination exists and is not a git clone. Pass -Destination with a new or empty folder."
    }
    $git = Get-GitPath
    if (-not $git) {
        throw 'git not found, so the repository cannot be cloned. Fix Install-Git, then retry.'
    }
    if (-not $script:Cmdlet.ShouldProcess($Destination, "Clone $RepositoryUrl")) { return $null }

    $cloneArgs = @('clone')
    if ($Branch) { $cloneArgs += @('--branch', $Branch) }
    $cloneArgs += @($RepositoryUrl, $Destination)
    Write-Host "Repository: cloning $RepositoryUrl to $Destination"
    & $git @cloneArgs | Out-Host
    if ($LASTEXITCODE -ne 0) {
        throw "git clone failed with exit code $LASTEXITCODE"
    }
    return $Destination
}

function Invoke-MainPhaseInPwsh {
    # Starts setup.ps1 from the repository in pwsh 7 for the main phase.
    $pwshExe = Get-PwshPath
    if (-not $pwshExe) {
        if ($WhatIfPreference) {
            Write-Host 'What if: the main phase would continue in PowerShell 7.'
            return
        }
        throw 'pwsh not found, so the main phase cannot run. Fix Install-PowerShell, then retry.'
    }

    $root = $script:RepoRoot
    if (-not $root) {
        $root = Get-Repository
        if (-not $root) {
            Write-Host 'What if: the main phase would continue in PowerShell 7 from the clone.'
            return
        }
        $script:RepoRoot = $root
    }

    $setupPath = Join-Path $root 'setup.ps1'
    if (-not (Test-Path -LiteralPath $setupPath -PathType Leaf)) {
        throw "$setupPath not found. Update the clone in $root with git pull, or pass -Destination with a new folder."
    }

    $setupArgs = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $setupPath, '-SkipBootstrap')
    if ($Step) { $setupArgs += @('-Step', ($Step -join ',')) }
    if ($WhatIfPreference) { $setupArgs += '-WhatIf' }

    Write-Host ''
    Write-Host 'Continuing in PowerShell 7'
    & $pwshExe @setupArgs
    if ($LASTEXITCODE -ne 0) {
        # The pwsh run prints its own failed steps and retry commands.
        $script:ExitCode = 1
    }
}

function Invoke-Setup {
    $validNames = @($script:Steps | ForEach-Object { $_.Name })
    $unknown = @($Step | Where-Object { $_ -and $validNames -notcontains $_ })
    if ($unknown.Count -gt 0) {
        throw "Unknown step: $($unknown -join ', '). Valid steps: $($validNames -join ', ')"
    }

    if ($List) {
        foreach ($s in $script:Steps) {
            $state = if (& $s.Test) { 'done' } else { 'pending' }
            Write-Host ('{0,-20} {1,-10} {2,-8} {3}' -f $s.Name, $s.Phase.ToLower(), $state, $s.Description)
        }
        return
    }

    if ($env:OS -ne 'Windows_NT') {
        Write-Host 'setup.ps1 only runs on Windows. Use -List to see the steps.'
        $script:ExitCode = 1
        return
    }

    if ($SkipBootstrap) {
        if ($PSVersionTable.PSVersion.Major -lt 7) {
            throw '-SkipBootstrap runs the main phase, which needs PowerShell 7.'
        }
        Invoke-Phase -Phase Main
    }
    else {
        Invoke-Phase -Phase Bootstrap
        Update-SessionPath

        $mainNames = @($script:Steps | Where-Object { $_.Phase -eq 'Main' } | ForEach-Object { $_.Name })
        $wantMain = (-not $Step) -or @($Step | Where-Object { $mainNames -contains $_ }).Count -gt 0
        if ($wantMain) {
            if ($PSVersionTable.PSVersion.Major -ge 7 -and $script:RepoRoot) {
                Invoke-Phase -Phase Main
            }
            else {
                try {
                    Invoke-MainPhaseInPwsh
                }
                catch {
                    $script:Failures.Add([pscustomobject]@{ Name = 'Main phase'; Message = $_.Exception.Message })
                }
            }
        }
    }

    if ($script:Failures.Count -gt 0) {
        $script:ExitCode = 1
        Write-Host ''
        Write-Host 'Failed:'
        foreach ($f in $script:Failures) {
            Write-Host "  $($f.Name): $($f.Message)"
            if ($validNames -contains $f.Name) {
                Write-Host "  Retry: $(Get-RetryCommand $f.Name)"
            }
        }
    }

    if (-not $SkipBootstrap -and -not $WhatIfPreference) {
        Write-Host ''
        Write-Host 'Open a new pwsh window so PATH picks up pwsh, git and claude.'
    }
}

Invoke-Setup

# exit would close the window when the script runs from a downloaded string.
if ($PSCommandPath) { exit $script:ExitCode }
$global:LASTEXITCODE = $script:ExitCode
