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

Each install is a named step with a done-check. A step whose done-check fails
is installed. A step whose done-check passes is upgraded when it has an upgrade
action, and skipped otherwise. A failed step is reported and the remaining steps
still run. Safe to run repeatedly. Needs no administrator rights beyond what
winget asks for.

Nothing for one machine is written to the repository, which several VMs can
share. Steps write under the user's home folder on the VM. When
~\.config\setup.local.ps1 exists it is dot-sourced after the steps below are
registered, so one machine can add its own steps with Add-Step.

The script works from a local folder:
  powershell -ExecutionPolicy Bypass -File .\setup.ps1
and straight from GitHub:
  & ([scriptblock]::Create((irm https://raw.githubusercontent.com/talesin/parallels-powershell-profile/main/setup.ps1)))

Steps, in order:
  Install-PowerShell    bootstrap  PowerShell 7 through winget
  Install-Git           bootstrap  Git for Windows through winget
  Install-Claude        main       Claude Code through Scripts\claude-install.ps1; upgrades
  Install-ClaudeSettings  main     Claude Code settings, status line, global instructions and mods from claude\
  Install-VSCode        main       Visual Studio Code through winget; upgrades
  Install-OhMyPosh      main       Oh My Posh through winget; upgrades
  Install-Fonts         main       Meslo Nerd Font through oh-my-posh
  Install-TerminalFont  main       Windows Terminal fragment that selects the font
  Install-Neovim        main       Neovim through winget; upgrades
  Install-VimConfig     main       ~\.vimrc and nvim init.vim, which source vim\vimrc
  Install-Zellij        main       Zellij through winget; upgrades
  Install-ZellijConfig  main       zellij\Install-ZellijConfig.ps1
  Install-Scoop         main       Scoop through its installer from get.scoop.sh; upgrades
  Install-Dotenv        main       ps-dotenv through Scoop, from the insomnia bucket; upgrades
  Install-Python        main       Python Install Manager through winget, then the default Python; upgrades
  Install-GitHubCli     main       GitHub CLI (gh) through winget; upgrades
  Install-DotNet        main       .NET SDK 10 and 11 through winget, 11 the default; upgrades

.PARAMETER Step
Run only the named main steps, and run their install action even when their
done-check passes. Bootstrap steps that are pending always run, because the main
phase needs them. An unknown name is an error that lists the valid names.

.PARAMETER List
Print each step with its phase, description and whether it is done or pending,
then exit.

.PARAMETER Destination
Where to clone the repository when the script runs from GitHub. Defaults to the
PowerShell 7 profile folder, Documents\PowerShell. Ignored when the script runs
from a local copy.

An existing clone of this repository is fast-forwarded to the latest commit and
used. A clone of another repository is an error. A folder that holds files but is not a
clone becomes a clone in place: files the repository does not track stay, and
files the repository replaces are copied first to a backup folder named
<Destination>.backup-<timestamp>. An empty or absent folder is cloned.

When the default Destination is on the Mac host, as Parallels' Shared Profile
makes it, and holds no clone yet, the script asks whether to install there or on
the VM. A Destination passed by hand is used without the question.

.PARAMETER Location
Answers the host-or-VM question without a prompt. Host installs in the folder on
the Mac host. VM points the current user's Documents folder at the VM disk and
installs there. Used only when the default Destination is on the Mac host.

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

    [string]$Location,

    [string]$RepositoryUrl = 'https://github.com/talesin/parallels-powershell-profile.git',

    [string]$Branch,

    [switch]$SkipBootstrap
)

$ErrorActionPreference = 'Stop'

# pwsh -File passes "-Step a,b" as one string, so split on commas.
$Step = @($Step | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })

# Checked here and not with ValidateSet: when the script runs through iex, an
# unset parameter fails a validation attribute.
if ($Location -and @('Host', 'VM') -notcontains $Location) {
    throw "Unknown -Location: $Location. Valid values: Host, VM"
}

# Functions cannot see the script's $PSBoundParameters, so the answer is kept here.
$script:DestinationGiven = $PSBoundParameters.ContainsKey('Destination')
# Empty when the script runs from a downloaded string rather than a file.
$script:RepoRoot = $PSScriptRoot
# Null when the script runs through iex, which has no cmdlet of its own.
$script:Cmdlet = $PSCmdlet
$script:Steps = New-Object System.Collections.Generic.List[object]
$script:Failures = New-Object System.Collections.Generic.List[object]
$script:ExitCode = 0

function Confirm-Change {
    # ShouldProcess, for every way the script starts. Returns $false under -WhatIf.
    param([Parameter(Mandatory)][string]$Target, [Parameter(Mandatory)][string]$Action)
    if ($script:Cmdlet) { return $script:Cmdlet.ShouldProcess($Target, $Action) }
    if ($WhatIfPreference) {
        Write-Host "What if: $Action on $Target"
        return $false
    }
    return $true
}

function Add-Step {
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][ValidateSet('Bootstrap', 'Main')][string]$Phase,
        [Parameter(Mandatory)][string]$Description,
        [Parameter(Mandatory)][scriptblock]$Test,
        [Parameter(Mandatory)][scriptblock]$Action,
        # Runs in place of Action when Test passes, to upgrade what is installed.
        [scriptblock]$Update
    )
    $script:Steps.Add([pscustomobject]@{
            Name        = $Name
            Phase       = $Phase
            Description = $Description
            Test        = $Test
            Action      = $Action
            Update      = $Update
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

function Install-WingetPackage {
    # Installs the package, or upgrades it when it is already installed: winget
    # install does both.
    param([Parameter(Mandatory)][string]$Id)
    if (-not (Get-Command winget -ErrorAction SilentlyContinue)) {
        throw 'winget not found. Install or update "App Installer" from the Microsoft Store, then retry.'
    }
    & winget install --id $Id -e --source winget --accept-package-agreements --accept-source-agreements | Out-Host
    # 0x8A15002B: installed, with no newer version. 0x8A150061: already installed.
    if (@(0, -1978335189, -1978335135) -notcontains $LASTEXITCODE) {
        throw "winget install --id $Id failed with exit code $LASTEXITCODE"
    }
    Update-SessionPath
}

function Join-Base {
    # Join-Path that returns $null for an unset base, as with $env:LOCALAPPDATA off Windows.
    param([string]$Base, [string]$RelativePath)
    if ([string]::IsNullOrEmpty($Base)) { return $null }
    return (Join-Path $Base $RelativePath)
}

function Get-CommandPath {
    # The first of the given paths that exists, else the command found on PATH.
    param([string[]]$Path, [string]$CommandName)
    foreach ($p in $Path) {
        if ($p -and (Test-Path -LiteralPath $p -PathType Leaf)) { return $p }
    }
    $cmd = Get-Command $CommandName -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($cmd) { return $cmd.Source }
    return $null
}

function Get-ClaudePath { Get-CommandPath @((Join-Base $HOME '.local\bin\claude.exe')) 'claude' }

# The SDK majors Install-DotNet installs. With no global.json, dotnet runs the
# highest SDK installed, so the last major here is the default.
$script:DotNetSdkMajors = @(10, 11)

function Test-DotNetSdks {
    $dotnet = Get-CommandPath @((Join-Base $env:ProgramFiles 'dotnet\dotnet.exe')) 'dotnet'
    if (-not $dotnet) { return $false }
    # Each line reads "<version> [<path>]".
    $installed = @(& $dotnet --list-sdks 2>$null | ForEach-Object { ($_ -split '\.')[0] })
    return @($script:DotNetSdkMajors | Where-Object { $installed -notcontains "$_" }).Count -eq 0
}

function Get-OhMyPoshPath {
    Get-CommandPath @(
        (Join-Base $env:LOCALAPPDATA 'Microsoft\WindowsApps\oh-my-posh.exe'),
        (Join-Base $env:LOCALAPPDATA 'Programs\oh-my-posh\bin\oh-my-posh.exe')
    ) 'oh-my-posh'
}

function Get-ScoopRoot {
    # Scoop installs under $env:SCOOP when it is set, and under ~\scoop otherwise.
    if ($env:SCOOP) { return $env:SCOOP }
    $user = [Environment]::GetEnvironmentVariable('SCOOP', 'User')
    if ($user) { return $user }
    return (Join-Base $HOME 'scoop')
}

# The .cmd shim, because it runs under any execution policy.
function Get-ScoopPath { Get-CommandPath @((Join-Base (Get-ScoopRoot) 'shims\scoop.cmd')) 'scoop' }

function Invoke-Scoop {
    param([Parameter(Mandatory)][string[]]$ScoopArgs)
    $scoop = Get-ScoopPath
    if (-not $scoop) { throw 'scoop not found. Fix Install-Scoop, then retry.' }
    & $scoop @ScoopArgs | Out-Host
    if ($LASTEXITCODE -ne 0) {
        throw "scoop $($ScoopArgs -join ' ') failed with exit code $LASTEXITCODE"
    }
}

# The Scoop bucket that holds ps-dotenv, and the name it is added under.
$script:DotenvBucket = 'insomnia'
$script:DotenvBucketUrl = 'https://github.com/insomnimus/scoop-bucket'

function Test-DotenvInstalled {
    $root = Get-ScoopRoot
    return [bool]($root -and (Test-Path -LiteralPath (Join-Path $root 'apps\ps-dotenv\current')))
}

function Get-ZellijTerminalPath {
    Get-CommandPath @(
        (Join-Base $env:LOCALAPPDATA 'Zellij\zellij-terminal.exe'),
        (Join-Base $env:ProgramFiles 'Zellij\zellij-terminal.exe')
    ) 'zellij-terminal'
}

function Get-PyManagerPath {
    Get-CommandPath @((Join-Base $env:LOCALAPPDATA 'Microsoft\WindowsApps\pymanager.exe')) 'pymanager'
}

function Invoke-PyManager {
    param([Parameter(Mandatory)][string[]]$PyArgs)
    $pymanager = Get-PyManagerPath
    if (-not $pymanager) { throw 'pymanager not found. Fix Install-Python, then retry.' }
    & $pymanager @PyArgs | Out-Host
    if ($LASTEXITCODE -ne 0) {
        throw "pymanager $($PyArgs -join ' ') failed with exit code $LASTEXITCODE"
    }
}

function Test-PythonInstalled {
    # The install manager alone is not enough: python.exe in WindowsApps is its
    # alias, which exists before any runtime is installed.
    $pymanager = Get-PyManagerPath
    if (-not $pymanager) { return $false }
    # Collected before the first line is taken: Select-Object -First 1 in the
    # same pipeline stops pymanager before it sets $LASTEXITCODE.
    $out = @(& $pymanager list --one -f=exe 2>$null)
    return ($LASTEXITCODE -eq 0 -and $out.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($out[0]))
}

function Test-FontInstalled {
    # True when a font whose name starts with $Family is registered for this user
    # or for the machine.
    param([Parameter(Mandatory)][string]$Family)
    foreach ($hive in @('HKCU:', 'HKLM:')) {
        $key = Get-Item -Path "$hive\Software\Microsoft\Windows NT\CurrentVersion\Fonts" -ErrorAction SilentlyContinue
        if ($key -and @($key.GetValueNames() | Where-Object { $_.StartsWith($Family) }).Count -gt 0) { return $true }
    }
    return $false
}

function Test-SameContent {
    param([string]$Path, [string]$Content)
    if (-not $Path -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $false }
    return ([IO.File]::ReadAllText($Path) -ceq $Content)
}

function Set-FileContent {
    # Writes $Content to $Path as UTF-8 without a byte order mark. A file that is
    # there with other content is copied to <Path>.backup-<timestamp> first.
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Content)
    if (Test-SameContent $Path $Content) { return }
    $dir = Split-Path -Parent $Path
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    if (Test-Path -LiteralPath $Path -PathType Leaf) {
        $backup = "$Path.backup-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
        Copy-Item -LiteralPath $Path -Destination $backup
        Write-Host "  kept the previous $Path as $backup"
    }
    [IO.File]::WriteAllText($Path, $Content, (New-Object System.Text.UTF8Encoding $false))
    Write-Host "  wrote $Path"
}

# The font that the Zellij config, the Windows Terminal fragment and the prompt use.
$script:FontFamily = 'MesloLGS Nerd Font Mono'

function Get-TerminalFragment {
    # Windows Terminal reads fragments for the current user from this folder.
    [pscustomobject]@{
        Path    = Join-Base $env:LOCALAPPDATA 'Microsoft\Windows Terminal\Fragments\powershell-profile\font.json'
        Content = [IO.File]::ReadAllText((Join-Path $script:RepoRoot 'terminal\font.json'))
    }
}

function Get-ClaudeMods {
    # Each mod in claude\mods with its runtime files, relative to the mod
    # folder. Test files stay in the repository.
    [ordered]@{
        'agent-model'  = @('.claude-plugin\plugin.json', 'hooks\hooks.json', 'hooks\register.tsx')
        'model-router' = @('.claude-plugin\plugin.json', 'hooks\hooks.json', 'hooks\register.ts', 'hooks\route.ts', 'types\index.d.ts')
    }
}

function Get-ClaudeFiles {
    # Files copied to ~\.claude as they are. The status line is a copy, not a
    # path into the repository, because execution policy can block a script on
    # the Mac share. The mods are copies because Claude Code can generate files
    # beside a mod, and the repository can be shared.
    $names = [ordered]@{ 'statusline.ps1' = 'statusline.ps1'; 'CLAUDE.global.md' = 'CLAUDE.md' }
    $mods = Get-ClaudeMods
    foreach ($mod in $mods.Keys) {
        foreach ($modFile in $mods[$mod]) {
            $names["mods\$mod\$modFile"] = "mods\$mod\$modFile"
        }
    }
    foreach ($source in $names.Keys) {
        [pscustomobject]@{
            Path    = Join-Base $HOME (Join-Path '.claude' $names[$source])
            Content = [IO.File]::ReadAllText((Join-Path $script:RepoRoot (Join-Path 'claude' $source)))
        }
    }
}

function Get-ClaudeSettingsPath { Join-Base $HOME '.claude\settings.json' }

function Get-ClaudeBaseSettings {
    # The settings every machine shares. The status line command and the mods'
    # paths are built here, because they name this machine's home folder.
    $base = [IO.File]::ReadAllText((Join-Path $script:RepoRoot 'claude\settings.json')) | ConvertFrom-Json -AsHashtable
    $statusLine = (Join-Path $HOME '.claude\statusline.ps1') -replace '\\', '/'
    # pwsh, because Windows PowerShell reads the script's UTF-8 block characters
    # as ANSI.
    $base['statusLine'] = [ordered]@{ type = 'command'; command = "pwsh -NoProfile -File `"$statusLine`"" }
    if (-not $base.Contains('env')) { $base['env'] = [ordered]@{} }
    # Claude Code splits this list on ';' on Windows.
    $modDirs = foreach ($mod in (Get-ClaudeMods).Keys) { (Join-Path $HOME ".claude\mods\$mod") -replace '\\', '/' }
    $base['env']['CLAUDE_CODE_PLUGIN_DIRS'] = $modDirs -join ';'
    return $base
}

function Read-ClaudeSettings {
    # This machine's settings, or an empty table when there is no file yet.
    $path = Get-ClaudeSettingsPath
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return [ordered]@{} }
    $text = [IO.File]::ReadAllText($path)
    if ([string]::IsNullOrWhiteSpace($text)) { return [ordered]@{} }
    try { $settings = $text | ConvertFrom-Json -AsHashtable }
    catch { throw "$path is not valid JSON, so it was left as it is: $($_.Exception.Message)" }
    if ($settings -isnot [Collections.IDictionary]) { throw "$path does not hold a JSON object, so it was left as it is." }
    return $settings
}

function ConvertTo-SettingKey {
    # A value as compact JSON, to compare values of any shape.
    param($Value)
    ConvertTo-Json -InputObject $Value -Compress -Depth 20
}

function Merge-Settings {
    # $Base merged over $Machine. Objects merge key by key, lists become the
    # machine's entries followed by the base entries it lacks, and for any other
    # value the base wins. Keys only the machine has are kept.
    param($Machine, $Base)
    if ($Machine -is [Collections.IDictionary] -and $Base -is [Collections.IDictionary]) {
        $merged = [ordered]@{}
        foreach ($key in $Machine.Keys) { $merged[$key] = $Machine[$key] }
        foreach ($key in $Base.Keys) {
            $merged[$key] = if ($merged.Contains($key)) { Merge-Settings $merged[$key] $Base[$key] } else { $Base[$key] }
        }
        return $merged
    }
    if ($Machine -is [array] -and $Base -is [array]) {
        $union = [Collections.Generic.List[object]]::new()
        $seen = [Collections.Generic.HashSet[string]]::new()
        foreach ($item in @($Machine) + @($Base)) {
            if ($seen.Add((ConvertTo-SettingKey $item))) { $union.Add($item) }
        }
        return , $union.ToArray()
    }
    # The comma keeps a list a list: return unrolls a bare array.
    if ($Base -is [array]) { return , $Base }
    return $Base
}

function Test-SettingsContain {
    # True when $Machine holds every value of $Base. Compared by value, so a
    # file that Claude Code wrote again in another layout still passes.
    param($Machine, $Base)
    if ($Base -is [Collections.IDictionary]) {
        if ($Machine -isnot [Collections.IDictionary]) { return $false }
        foreach ($key in $Base.Keys) {
            if (-not $Machine.Contains($key)) { return $false }
            if (-not (Test-SettingsContain $Machine[$key] $Base[$key])) { return $false }
        }
        return $true
    }
    if ($Base -is [array]) {
        if ($Machine -isnot [array]) { return $false }
        $have = @($Machine | ForEach-Object { ConvertTo-SettingKey $_ })
        foreach ($item in $Base) {
            if ($have -cnotcontains (ConvertTo-SettingKey $item)) { return $false }
        }
        return $true
    }
    return ((ConvertTo-SettingKey $Machine) -ceq (ConvertTo-SettingKey $Base))
}

function Get-VimStubs {
    # The Vim and Neovim start files on this machine. Each sources the shared
    # vim\vimrc from the repository, so an edit there needs no second setup run.
    $vimrc = (Join-Path $script:RepoRoot 'vim\vimrc') -replace '\\', '/' -replace "'", "''"
    $content = "`" Written by setup.ps1 (Install-VimConfig). Settings for this machine go in ~/.vimrc.local.`n" +
        "execute 'source ' . fnameescape('$vimrc')`n"
    foreach ($path in @((Join-Base $HOME '.vimrc'), (Join-Base $env:LOCALAPPDATA 'nvim\init.vim'))) {
        if ($path) { [pscustomobject]@{ Path = $path; Content = $content } }
    }
}

function Get-FinalPath {
    # The path Windows reaches after following links, shares and mapped drives,
    # so C:\Mac\Home, Z:\ and \\Mac\Home name one folder. $null when the path
    # does not exist or the system is not Windows.
    param([string]$Path)
    if ([Environment]::OSVersion.Platform -ne 'Win32NT') { return $null }
    if (-not ('SetupPaths.FinalPath' -as [type])) {
        Add-Type -Namespace SetupPaths -Name FinalPath -MemberDefinition @'
[DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
static extern Microsoft.Win32.SafeHandles.SafeFileHandle CreateFileW(string name, uint access, uint share, IntPtr sa, uint disposition, uint flags, IntPtr template);

[DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
static extern uint GetFinalPathNameByHandleW(Microsoft.Win32.SafeHandles.SafeFileHandle handle, System.Text.StringBuilder buffer, uint length, uint flags);

public static string Get(string path) {
    // Share read, write and delete; open existing; backup semantics, which opens directories.
    using (var handle = CreateFileW(path, 0, 7, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero)) {
        if (handle.IsInvalid) return null;
        var buffer = new System.Text.StringBuilder(1024);
        uint length = GetFinalPathNameByHandleW(handle, buffer, (uint)buffer.Capacity, 0);
        return (length == 0 || length >= buffer.Capacity) ? null : buffer.ToString();
    }
}
'@
    }
    return [SetupPaths.FinalPath]::Get($Path)
}

function Test-SamePath {
    # Falls back to comparing the text when either path does not resolve.
    param([string]$Path, [string]$OtherPath)
    if ([string]::IsNullOrEmpty($Path) -or [string]::IsNullOrEmpty($OtherPath)) { return $false }
    $final = Get-FinalPath $Path
    $otherFinal = Get-FinalPath $OtherPath
    if ($final -and $otherFinal) { return [string]::Equals($final, $otherFinal, [StringComparison]::Ordinal) }
    return $Path.TrimEnd('\') -eq $OtherPath.TrimEnd('\')
}

function Test-ZellijConfig {
    $configDir = Join-Path $script:RepoRoot 'zellij'
    if (-not (Test-SamePath ([Environment]::GetEnvironmentVariable('ZELLIJ_CONFIG_DIR', 'User')) $configDir)) { return $false }
    if (-not (Test-FileUnder $env:APPDATA 'Zellij\data\plugins\zellij-tab-title.wasm')) { return $false }
    $permissions = Join-Base $env:LOCALAPPDATA 'Zellij\cache\permissions.kdl'
    if (-not $permissions -or -not (Test-Path -LiteralPath $permissions -PathType Leaf)) { return $false }
    if (-not [IO.File]::ReadAllText($permissions).Contains('zellij-tab-title.wasm')) { return $false }
    $programs = [Environment]::GetFolderPath('Programs')
    return [bool]($programs -and @(Get-ChildItem -LiteralPath $programs -Filter 'Zellij *.lnk' -ErrorAction SilentlyContinue).Count -gt 0)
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
    Install-WingetPackage 'Microsoft.PowerShell'
}

Add-Step -Name 'Install-Git' -Phase Bootstrap -Description 'Git for Windows (winget Git.Git)' -Test {
    Test-FileUnder $env:ProgramFiles 'Git\bin\bash.exe'
} -Action {
    Install-WingetPackage 'Git.Git'
}

Add-Step -Name 'Install-Claude' -Phase Main -Description 'Claude Code (Scripts\claude-install.ps1)' -Test {
    [bool](Get-ClaudePath)
} -Update {
    & (Get-ClaudePath) update | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "claude update failed with exit code $LASTEXITCODE" }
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

Add-Step -Name 'Install-ClaudeSettings' -Phase Main -Description 'Claude Code settings, status line, global instructions and mods (claude\)' -Test {
    if (@(Get-ClaudeFiles | Where-Object { -not (Test-SameContent $_.Path $_.Content) }).Count -gt 0) { return $false }
    # An unreadable settings file fails the test, and the action reports it.
    try { Test-SettingsContain (Read-ClaudeSettings) (Get-ClaudeBaseSettings) } catch { $false }
} -Action {
    # Read first: an invalid settings file stops the step before anything is written.
    $merged = Merge-Settings (Read-ClaudeSettings) (Get-ClaudeBaseSettings)
    foreach ($file in Get-ClaudeFiles) { Set-FileContent -Path $file.Path -Content $file.Content }
    Set-FileContent -Path (Get-ClaudeSettingsPath) -Content ((ConvertTo-Json -InputObject $merged -Depth 20) + "`n")
}

Add-Step -Name 'Install-VSCode' -Phase Main -Description 'Visual Studio Code (winget Microsoft.VisualStudioCode)' -Test {
    [bool](Get-CommandPath @(
            (Join-Base $env:LOCALAPPDATA 'Programs\Microsoft VS Code\Code.exe'),
            (Join-Base $env:ProgramFiles 'Microsoft VS Code\Code.exe')
        ) 'code')
} -Action {
    Install-WingetPackage 'Microsoft.VisualStudioCode'
} -Update {
    Install-WingetPackage 'Microsoft.VisualStudioCode'
}

Add-Step -Name 'Install-OhMyPosh' -Phase Main -Description 'Oh My Posh (winget JanDeDobbeleer.OhMyPosh)' -Test {
    [bool](Get-OhMyPoshPath)
} -Action {
    Install-WingetPackage 'JanDeDobbeleer.OhMyPosh'
} -Update {
    Install-WingetPackage 'JanDeDobbeleer.OhMyPosh'
}

Add-Step -Name 'Install-Fonts' -Phase Main -Description "$script:FontFamily (oh-my-posh font install meslo)" -Test {
    Test-FontInstalled $script:FontFamily
} -Action {
    $omp = Get-OhMyPoshPath
    if (-not $omp) { throw 'oh-my-posh not found. Fix Install-OhMyPosh, then retry.' }
    & $omp font install meslo | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "oh-my-posh font install meslo failed with exit code $LASTEXITCODE" }
}

Add-Step -Name 'Install-TerminalFont' -Phase Main -Description 'Windows Terminal fragment that selects the font (terminal\font.json)' -Test {
    $fragment = Get-TerminalFragment
    Test-SameContent $fragment.Path $fragment.Content
} -Action {
    $fragment = Get-TerminalFragment
    Set-FileContent -Path $fragment.Path -Content $fragment.Content
}

Add-Step -Name 'Install-Neovim' -Phase Main -Description 'Neovim (winget Neovim.Neovim)' -Test {
    [bool](Get-CommandPath @((Join-Base $env:ProgramFiles 'Neovim\bin\nvim.exe')) 'nvim')
} -Action {
    Install-WingetPackage 'Neovim.Neovim'
} -Update {
    Install-WingetPackage 'Neovim.Neovim'
}

Add-Step -Name 'Install-VimConfig' -Phase Main -Description 'Vim and Neovim start files that source vim\vimrc' -Test {
    @(Get-VimStubs | Where-Object { -not (Test-SameContent $_.Path $_.Content) }).Count -eq 0
} -Action {
    foreach ($stub in Get-VimStubs) { Set-FileContent -Path $stub.Path -Content $stub.Content }
}

Add-Step -Name 'Install-Zellij' -Phase Main -Description 'Zellij (winget Zellij.Zellij)' -Test {
    [bool](Get-ZellijTerminalPath)
} -Action {
    Install-WingetPackage 'Zellij.Zellij'
} -Update {
    Install-WingetPackage 'Zellij.Zellij'
}

Add-Step -Name 'Install-ZellijConfig' -Phase Main -Description 'Zellij config, tab-title plugin and Start menu shortcut (zellij\Install-ZellijConfig.ps1)' -Test {
    Test-ZellijConfig
} -Action {
    $installer = Join-Path $script:RepoRoot 'zellij\Install-ZellijConfig.ps1'
    # A separate process, because the installer needs pwsh 7.
    & (Get-PwshPath) -NoProfile -ExecutionPolicy Bypass -File $installer
    if ($LASTEXITCODE -ne 0) {
        throw "Install-ZellijConfig.ps1 failed with exit code $LASTEXITCODE"
    }
}

Add-Step -Name 'Install-Scoop' -Phase Main -Description 'Scoop (installer from get.scoop.sh)' -Test {
    [bool](Get-ScoopPath)
} -Update {
    Invoke-Scoop @('update')
} -Action {
    $installer = Join-Path ([IO.Path]::GetTempPath()) "scoop-install-$PID.ps1"
    try {
        Invoke-WebRequest -Uri 'https://get.scoop.sh' -OutFile $installer -UseBasicParsing
        # A separate process, because the installer calls exit and checks the
        # execution policy.
        & (Get-PwshPath) -NoProfile -ExecutionPolicy Bypass -File $installer
        if ($LASTEXITCODE -ne 0) { throw "The Scoop installer failed with exit code $LASTEXITCODE" }
    }
    finally {
        Remove-Item -LiteralPath $installer -Force -ErrorAction SilentlyContinue
    }
    Update-SessionPath
    if (-not (Get-ScoopPath)) { throw 'The Scoop installer finished, but scoop was not found.' }
}

Add-Step -Name 'Install-Dotenv' -Phase Main -Description "ps-dotenv (scoop install $script:DotenvBucket/ps-dotenv)" -Test {
    Test-DotenvInstalled
} -Update {
    Invoke-Scoop @('update', 'ps-dotenv')
} -Action {
    $bucket = Join-Path (Get-ScoopRoot) "buckets\$script:DotenvBucket"
    if (-not (Test-Path -LiteralPath $bucket)) {
        # scoop clones the bucket with git, which Install-Git put on PATH.
        Invoke-Scoop @('bucket', 'add', $script:DotenvBucket, $script:DotenvBucketUrl)
    }
    Invoke-Scoop @('install', "$script:DotenvBucket/ps-dotenv")
    # scoop can exit with 0 after a failed install.
    if (-not (Test-DotenvInstalled)) { throw 'scoop install finished, but ps-dotenv was not found.' }
}

Add-Step -Name 'Install-Python' -Phase Main -Description 'Python (winget Python.PythonInstallManager, then pymanager install default)' -Test {
    Test-PythonInstalled
} -Update {
    Install-WingetPackage 'Python.PythonInstallManager'
    Invoke-PyManager @('install', '--yes', '--update')
} -Action {
    Install-WingetPackage 'Python.PythonInstallManager'
    Invoke-PyManager @('install', '--yes', 'default')
    if (-not (Test-PythonInstalled)) { throw 'pymanager install finished, but no Python runtime was found.' }
}

Add-Step -Name 'Install-GitHubCli' -Phase Main -Description 'GitHub CLI (winget GitHub.cli)' -Test {
    [bool](Get-CommandPath @((Join-Base $env:ProgramFiles 'GitHub CLI\gh.exe')) 'gh')
} -Action {
    Install-WingetPackage 'GitHub.cli'
} -Update {
    Install-WingetPackage 'GitHub.cli'
}

Add-Step -Name 'Install-DotNet' -Phase Main -Description '.NET SDK 10 and 11, 11 the default (winget Microsoft.DotNet.SDK.10 and .11)' -Test {
    Test-DotNetSdks
} -Action {
    foreach ($major in $script:DotNetSdkMajors) { Install-WingetPackage "Microsoft.DotNet.SDK.$major" }
    if (-not (Test-DotNetSdks)) { throw 'winget install finished, but dotnet --list-sdks does not list every SDK.' }
} -Update {
    foreach ($major in $script:DotNetSdkMajors) { Install-WingetPackage "Microsoft.DotNet.SDK.$major" }
}

# Steps for one machine. The file lives on the VM, outside the repository, and
# calls Add-Step.
$script:LocalSetupPath = Join-Base $HOME '.config\setup.local.ps1'
if ($script:LocalSetupPath -and (Test-Path -LiteralPath $script:LocalSetupPath -PathType Leaf)) {
    . $script:LocalSetupPath
}

function Invoke-Phase {
    param([Parameter(Mandatory)][string]$Phase)
    foreach ($s in $script:Steps) {
        if ($s.Phase -ne $Phase) { continue }
        $named = $Step -contains $s.Name
        # Pending bootstrap steps run even when -Step leaves them out: the main
        # phase needs them.
        if ($Step -and -not $named -and $Phase -eq 'Main') { continue }

        $action = $s.Action
        $what = $s.Description
        $verb = 'running'
        if (-not $named -and (& $s.Test)) {
            if (-not $s.Update) {
                Write-Host "$($s.Name): already done"
                continue
            }
            $action = $s.Update
            $what = "Upgrade $($s.Description)"
            $verb = 'installed, checking for an upgrade'
        }

        if (-not (Confirm-Change $s.Name $what)) { continue }

        Write-Host "$($s.Name): $verb"
        try {
            & $action
            Write-Host "$($s.Name): done"
        }
        catch {
            Write-Host "$($s.Name): failed"
            $script:Failures.Add([pscustomobject]@{ Name = $s.Name; Message = $_.Exception.Message })
        }
    }
}

function Invoke-Git {
    param([Parameter(Mandatory)][string]$Git, [Parameter(Mandatory)][string[]]$GitArgs)
    & $Git @GitArgs | Out-Host
    if ($LASTEXITCODE -ne 0) {
        throw "git $($GitArgs -join ' ') failed with exit code $LASTEXITCODE"
    }
}

function Add-SafeDirectory {
    # Git refuses a repository on the Parallels share until the folder is listed
    # as safe. The entry comes from git's own message, because git names the
    # share by its network path.
    param([Parameter(Mandatory)][string]$Git, [Parameter(Mandatory)][string]$Destination)
    # Stop would turn git's stderr lines into a terminating error under 2>&1.
    $ErrorActionPreference = 'Continue'
    $output = (& $Git -C $Destination rev-parse --git-dir 2>&1 | ForEach-Object { "$_" }) -join "`n"
    if ($LASTEXITCODE -eq 0) { return }
    if ($output -notmatch "safe\.directory\s+'([^']+)'") { return }
    $safe = $Matches[1]
    if (-not (Confirm-Change $safe 'Add to git safe.directory')) { return }
    & $Git config --global --add safe.directory $safe
    if ($LASTEXITCODE -ne 0) {
        throw "git config --global --add safe.directory $safe failed with exit code $LASTEXITCODE"
    }
    Write-Host "Repository: added $safe to this user's git safe directories"
}

function Convert-FolderToClone {
    # Turns a folder that already holds files into a clone, in place. Files the
    # repository does not track stay where they are. A file the repository
    # replaces is copied to a backup folder beside $Destination first.
    param([Parameter(Mandatory)][string]$Git, [Parameter(Mandatory)][string]$Destination)
    $gitDir = Join-Path $Destination '.git'
    Write-Host "Repository: $Destination has files, so it becomes a clone in place"
    try {
        Invoke-Git $Git @('-C', $Destination, 'init', '--quiet')
        Add-SafeDirectory -Git $Git -Destination $Destination
        Invoke-Git $Git @('-C', $Destination, 'remote', 'add', 'origin', $RepositoryUrl)
        Invoke-Git $Git @('-C', $Destination, 'fetch', 'origin')

        $branchName = $Branch
        if (-not $branchName) {
            Invoke-Git $Git @('-C', $Destination, 'remote', 'set-head', 'origin', '--auto')
            $head = & $Git -C $Destination symbolic-ref --short refs/remotes/origin/HEAD
            if ($LASTEXITCODE -ne 0) { throw 'The default branch of the repository could not be found.' }
            $branchName = "$head" -replace '^origin/', ''
        }

        $tracked = @(& $Git -C $Destination -c core.quotepath=false ls-tree -r --name-only "origin/$branchName")
        if ($LASTEXITCODE -ne 0) { throw "Branch $branchName was not found in $RepositoryUrl." }

        $replaced = @($tracked | Where-Object { Test-Path -LiteralPath (Join-Path $Destination $_) -PathType Leaf })
        if ($replaced.Count -gt 0) {
            $backup = "$Destination.backup-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
            foreach ($file in $replaced) {
                $target = Join-Path $backup $file
                New-Item -ItemType Directory -Path (Split-Path -Parent $target) -Force | Out-Null
                Copy-Item -LiteralPath (Join-Path $Destination $file) -Destination $target
            }
            Write-Host "Repository: copied $($replaced.Count) file(s) that the repository replaces to $backup"
        }

        Invoke-Git $Git @('-C', $Destination, 'checkout', '--force', '-B', $branchName, '--track', "origin/$branchName")
    }
    catch {
        # A half-made .git folder would pass for a clone on the next run.
        if (Test-Path -LiteralPath $gitDir) { Remove-Item -LiteralPath $gitDir -Recurse -Force }
        throw
    }
}

function Get-RepositoryKey {
    # host/owner/name in lower case, so the https and ssh addresses of one
    # repository compare equal.
    param([string]$Url)
    $key = "$Url".Trim().ToLower()
    $key = $key -replace '^[a-z+]+://', ''
    $key = $key -replace '^[^@/]+@', ''
    $key = $key -replace ':', '/'
    $key = $key -replace '\.git/*$', ''
    return $key.TrimEnd('/')
}

function Update-Clone {
    # Fast-forwards a clone to the latest commit of its branch. A clone that
    # cannot be fast-forwarded, or a machine that is offline, keeps what it has.
    param([Parameter(Mandatory)][string]$Git, [Parameter(Mandatory)][string]$Destination)
    if (-not (Confirm-Change $Destination 'Pull the latest commits')) { return }
    Write-Host "Repository: updating the clone in $Destination"
    try {
        # Fetches from $RepositoryUrl and not the clone's own remote, so a clone
        # with an ssh remote updates on a machine that has no ssh key.
        Invoke-Git $Git @('-C', $Destination, 'fetch', $RepositoryUrl, '+refs/heads/*:refs/remotes/origin/*')
        Invoke-Git $Git @('-C', $Destination, 'merge', '--ff-only', '@{upstream}')
    }
    catch {
        Write-Host "Repository: the clone was not updated. $($_.Exception.Message). Using it as it is."
    }
}

function Get-Repository {
    # Returns the clone's path, or $null when -WhatIf skips the clone.
    param([Parameter(Mandatory)][string]$Destination)
    $git = Get-GitPath
    if (-not $git) {
        throw 'git not found, so the repository cannot be cloned. Fix Install-Git, then retry.'
    }
    if (Test-Path -LiteralPath (Join-Path $Destination '.git')) {
        Add-SafeDirectory -Git $git -Destination $Destination
        $origin = & $git -C $Destination remote get-url origin
        if ($LASTEXITCODE -ne 0) {
            throw "git could not read the origin remote of the clone in $Destination. If git printed a safe.directory command, run it, then retry."
        }
        if ((Get-RepositoryKey "$origin") -ne (Get-RepositoryKey $RepositoryUrl)) {
            throw "$Destination is a clone of $origin, not of $RepositoryUrl. Pass -Destination with another folder."
        }
        Update-Clone -Git $git -Destination $Destination
        Write-Host "Repository: using the clone in $Destination"
        return $Destination
    }

    $hasFiles = (Test-Path -LiteralPath $Destination) -and
        @(Get-ChildItem -LiteralPath $Destination -Force).Count -gt 0
    if ($hasFiles) {
        if (-not (Confirm-Change $Destination "Turn into a clone of $RepositoryUrl")) { return $null }
        Convert-FolderToClone -Git $git -Destination $Destination
        return $Destination
    }

    if (-not (Confirm-Change $Destination "Clone $RepositoryUrl")) { return $null }
    $cloneArgs = @('clone')
    if ($Branch) { $cloneArgs += @('--branch', $Branch) }
    $cloneArgs += @($RepositoryUrl, $Destination)
    Write-Host "Repository: cloning $RepositoryUrl to $Destination"
    Invoke-Git $git $cloneArgs
    Add-SafeDirectory -Git $git -Destination $Destination
    return $Destination
}

function Test-PathOnHost {
    # True when the path is on the Mac host: a UNC path, Parallels' C:\Mac mapping,
    # a network drive, or a reparse point that leads to a UNC path.
    param([string]$Path)
    if ([string]::IsNullOrEmpty($Path)) { return $false }
    if ($Path.StartsWith('\\')) { return $true }
    if ($Path -match '^[A-Za-z]:\\Mac(\\|$)') { return $true }

    if ($Path -match '^[A-Za-z]:') {
        try {
            $drive = New-Object System.IO.DriveInfo($Path.Substring(0, 1))
            if ($drive.DriveType -eq [System.IO.DriveType]::Network) { return $true }
        }
        catch { }
    }

    try {
        $current = $Path
        while ($current) {
            if (Test-Path -LiteralPath $current) {
                $item = Get-Item -LiteralPath $current -Force
                if ($item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) {
                    foreach ($target in @($item.Target)) {
                        if ("$target".StartsWith('\\')) { return $true }
                    }
                }
            }
            $parent = Split-Path -Parent $current
            if (-not $parent -or $parent -eq $current) { break }
            $current = $parent
        }
    }
    catch { }
    return $false
}

function Set-LocalDocumentsFolder {
    # Points the current user's Documents known folder at the VM disk and returns
    # that folder's path.
    $folder = Join-Path $env:USERPROFILE 'Documents'
    $key = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders'
    $value = '%USERPROFILE%\Documents'
    Set-ItemProperty -Path $key -Name 'Personal' -Value $value -Type ExpandString

    $documentsGuid = '{F42EE2D3-909F-4907-8871-4C22FC0BF756}'
    if ($null -ne (Get-Item -Path $key).GetValue($documentsGuid)) {
        Set-ItemProperty -Path $key -Name $documentsGuid -Value $value -Type ExpandString
    }

    if (-not (Test-Path -LiteralPath $folder)) {
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
    }
    return $folder
}

function Resolve-Destination {
    # Returns the folder to clone into, or $null when -WhatIf declines the change
    # that choosing the VM needs.
    param([Parameter(Mandatory)][string]$Destination)
    if ($script:DestinationGiven) { return $Destination }
    if (-not (Test-PathOnHost $Destination)) { return $Destination }
    if (Test-Path -LiteralPath (Join-Path $Destination '.git')) {
        Write-Host "Repository: $Destination is on the Mac host and shared with other VMs"
        return $Destination
    }

    $where = $Location
    if (-not $where) {
        if ($WhatIfPreference) {
            Write-Host 'What if: would ask whether to install on the Mac host or on this VM.'
            return $Destination
        }
        $local = Join-Path $env:USERPROFILE 'Documents'
        Write-Host "The PowerShell profile folder, $Destination, is on the Mac host."
        Write-Host "Parallels shares the Mac's Documents folder with Windows."
        Write-Host ''
        Write-Host 'Host: one clone on the Mac, shared by every VM that maps this folder.'
        Write-Host '  Git and script loading run over the Parallels share.'
        Write-Host '  If PowerShell refuses to load the profile, set the execution policy to Bypass.'
        Write-Host '  The folder is added to the git safe directories of this user.'
        Write-Host '  Settings for one VM go in ~\.config\env.local.ps1, which stays on the VM.'
        Write-Host ''
        Write-Host "VM: point this user's Documents folder back at $local and clone there."
        Write-Host "  Files in the Mac's Documents folder no longer show in Windows Documents."
        Write-Host '  Parallels can restore the mapping at sign-in. To keep the change, untick'
        Write-Host '  Documents under Options > Sharing > Shared Profile in the VM configuration.'
        Write-Host ''
        $choices = [System.Management.Automation.Host.ChoiceDescription[]]@(
            (New-Object System.Management.Automation.Host.ChoiceDescription('&Host', 'Install on the Mac host')),
            (New-Object System.Management.Automation.Host.ChoiceDescription('&VM', 'Install on this VM'))
        )
        $answer = $null
        try {
            $answer = $Host.UI.PromptForChoice('Install location', 'Where should the profile folder live?', $choices, 0)
        }
        catch { }
        if ($null -eq $answer) {
            throw "$Destination is on the Mac host. Pass -Location Host or -Location VM."
        }
        $where = if ($answer -eq 0) { 'Host' } else { 'VM' }
    }

    if ($where -eq 'Host') { return $Destination }

    if (-not (Confirm-Change 'Documents folder' "Point at $env:USERPROFILE\Documents")) { return $null }
    $folder = Set-LocalDocumentsFolder
    Write-Host "Repository: Documents now points at $folder. Sign out and in so other apps see it."
    return (Join-Path $folder 'PowerShell')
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
        $target = Resolve-Destination -Destination $Destination
        $root = $null
        if ($target) { $root = Get-Repository -Destination $target }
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
            Write-Host ('{0,-22} {1,-10} {2,-8} {3}' -f $s.Name, $s.Phase.ToLower(), $state, $s.Description)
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
        Write-Host 'Open a new pwsh window so PATH picks up the installed tools.'
    }
}

# Claude Code, winget and git write UTF-8, and PowerShell decodes piped output with
# the console's code page. The old encoding is put back because the script can run
# in the user's own session.
$consoleEncoding = [Console]::OutputEncoding
try {
    # Fails when the host has no console. The steps still run.
    try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false } catch { Write-Verbose "$_" }
    Invoke-Setup
}
finally {
    try { [Console]::OutputEncoding = $consoleEncoding } catch { Write-Verbose "$_" }
}

# exit would close the window when the script runs from a downloaded string.
if ($PSCommandPath) { exit $script:ExitCode }
$global:LASTEXITCODE = $script:ExitCode
