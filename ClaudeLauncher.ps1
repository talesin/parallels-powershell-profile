# Wraps the claude CLI so that a session can start in fableplan mode, chosen on
# the command line or per directory. Profile.Common.ps1 aliases claude to
# Invoke-Claude.

function Test-ClaudePathWithin {
    # True when $Ancestor is $Directory or a folder above it. Compares whole path
    # segments, ignoring case, the kind of slash and trailing separators. '/'
    # holds every directory.
    param([string]$Directory, [string]$Ancestor)
    $path = ($Directory -replace '\\', '/').TrimEnd('/') + '/'
    $root = ($Ancestor -replace '\\', '/').TrimEnd('/')
    if ($root -eq '') { return $true }
    return $path.StartsWith("$root/", [StringComparison]::OrdinalIgnoreCase)
}

function Resolve-ClaudeLaunch {
    <#
    .SYNOPSIS
        Works out how to start claude for a set of arguments and a directory.

    .DESCRIPTION
        Removes --fableplan, --no-fableplan and --save from the arguments. Without
        either fableplan flag, the config file decides: of its 'fableplan <path>'
        and 'no-fableplan <path>' lines, the one with the longest path equal to or
        above -Directory wins. Blank lines, # lines and the default, primary and
        secondary lines of a dotfiles config are skipped.

        A session that routes gets --model opus ahead of its arguments, so a
        later --model replaces it. A subcommand starts no session and is never
        routed.

        Only reads the config file.

    .PARAMETER Arguments
        The arguments given to claude.

    .PARAMETER Directory
        The directory claude is started in.

    .PARAMETER ConfigPath
        The config file. It need not exist.

    .OUTPUTS
        An object with Arguments (to pass to claude), Route (whether to turn the
        model router on) and Save ('fableplan' or 'no-fableplan' when --save asks
        for it to be recorded, else $null).
    #>
    [CmdletBinding()]
    param(
        [AllowEmptyCollection()][AllowEmptyString()][string[]]$Arguments = @(),
        [Parameter(Mandatory)][string]$Directory,
        [Parameter(Mandatory)][string]$ConfigPath
    )

    # Each flag also has a PowerShell spelling, matched whole and in any case.
    # They are not declared parameters, because PowerShell would then take -n,
    # which is --name to claude, as short for -NoFablePlan.
    $spellings = @{ '-fableplan' = '--fableplan'; '-nofableplan' = '--no-fableplan'; '-save' = '--save' }
    $flags = '--fableplan', '--no-fableplan', '--save'
    $Arguments = @($Arguments | ForEach-Object { if ($spellings.ContainsKey($_)) { $spellings[$_] } else { $_ } })
    $remaining = @($Arguments | Where-Object { $flags -cnotcontains $_ })
    $on = $Arguments -ccontains '--fableplan'
    $off = $Arguments -ccontains '--no-fableplan'
    $save = $Arguments -ccontains '--save'
    if ($on -and $off) { throw 'claude: --fableplan and --no-fableplan cannot be combined' }
    if ($save -and -not ($on -or $off)) { throw 'claude: --save needs --fableplan or --no-fableplan' }

    $mode = if ($on) { 'fableplan' } elseif ($off) { 'no-fableplan' }
    if (-not $mode -and (Test-Path -LiteralPath $ConfigPath -PathType Leaf)) {
        $best = -1
        $number = 0
        foreach ($line in Get-Content -LiteralPath $ConfigPath -Encoding utf8) {
            $number++
            if ([string]::IsNullOrWhiteSpace($line) -or $line.StartsWith('#')) { continue }
            $key, $path = $line -split ' ', 2
            if ($key -cin 'default', 'primary', 'secondary') { continue }
            if ($key -cnotin 'fableplan', 'no-fableplan') { throw "claude: $ConfigPath line ${number}: unknown entry '$key'" }
            if ([string]::IsNullOrWhiteSpace($path)) { throw "claude: $ConfigPath line ${number}: missing path" }
            $length = $path.TrimEnd('\', '/').Length
            if ($length -gt $best -and (Test-ClaudePathWithin $Directory $path)) {
                $best = $length
                $mode = $key
            }
        }
    }

    # Some subcommands (stop, attach, logs) are recognized only as the first
    # argument: behind --model they would be sent as a prompt.
    $subcommands = 'accept-program', 'agents', 'attach', 'auth', 'auto-mode', 'doctor', 'gateway', 'import',
        'install', 'kill', 'logs', 'mcp', 'plugin', 'plugins', 'purge', 'remote-control', 'respawn', 'rm',
        'setup-token', 'stop', 'ultrareview', 'update', 'upgrade'
    $route = $mode -eq 'fableplan' -and -not ($remaining.Count -gt 0 -and $remaining[0] -cin $subcommands)
    if ($route) { $remaining = @('--model', 'opus') + $remaining }

    [pscustomobject]@{
        Arguments = [string[]]$remaining
        Route     = $route
        Save      = if ($save) { $mode }
    }
}

function Set-ClaudeProfileEntry {
    <#
    .SYNOPSIS
        Records the fableplan mode of a directory in the config file.

    .DESCRIPTION
        Replaces the fableplan or no-fableplan line for the same folder and keeps
        every other line. Creates the file and its folder when absent. The file is
        written beside itself first and then moved into place.

    .PARAMETER ConfigPath
        Full path of the config file.

    .PARAMETER Directory
        The directory the mode applies to, with everything under it.

    .PARAMETER Mode
        fableplan or no-fableplan.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$ConfigPath,
        [Parameter(Mandatory)][string]$Directory,
        [Parameter(Mandatory)][ValidateSet('fableplan', 'no-fableplan')][string]$Mode
    )

    $lines = @(
        if (Test-Path -LiteralPath $ConfigPath -PathType Leaf) {
            Get-Content -LiteralPath $ConfigPath -Encoding utf8 | Where-Object {
                $key, $path = $_ -split ' ', 2
                # The same folder is one that holds the other, both ways.
                -not ($key -cin 'fableplan', 'no-fableplan' -and $path -and
                    (Test-ClaudePathWithin $Directory $path) -and (Test-ClaudePathWithin $path $Directory))
            }
        }
        "$Mode $Directory"
    )

    $folder = Split-Path -Parent $ConfigPath
    if (-not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
    $temporary = "$ConfigPath.tmp.$PID"
    try {
        Set-Content -LiteralPath $temporary -Value $lines -Encoding utf8NoBOM -ErrorAction Stop
        Move-Item -LiteralPath $temporary -Destination $ConfigPath -Force -ErrorAction Stop
    }
    finally {
        if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary -Force }
    }
}

function Invoke-Claude {
    <#
    .SYNOPSIS
        Starts claude, in fableplan mode when asked to or configured to.

    .DESCRIPTION
        Takes the arguments of claude, plus:

          --fableplan     plan on Fable, execute an approved plan on Sonnet and
                          run everything else on Opus, through the model-router
                          mod
          --no-fableplan  start without routing
          --save          record the fableplan choice for the current directory
                          in ~\.config\claude-profiles and start nothing

        -FablePlan, -NoFablePlan and -Save mean the same, in any case. They
        cannot be shortened.

        Without either fableplan flag, ~\.config\claude-profiles decides. See
        Resolve-ClaudeLaunch.

        PowerShell takes a bare -- out of the arguments of a function, so quote
        it: claude mcp add name '--' command -y

    .EXAMPLE
        claude --fableplan

    .EXAMPLE
        claude --fableplan --save
    #>

    # No param block, so that claude's own flags pass through unbound. An array
    # argument is spread into one argument per item.
    $given = @($args | ForEach-Object { $_ })
    $config = Join-Path $HOME '.config\claude-profiles'
    $directory = $PWD.ProviderPath
    $launch = Resolve-ClaudeLaunch -Arguments $given -Directory $directory -ConfigPath $config

    if ($launch.Save) {
        Set-ClaudeProfileEntry -ConfigPath $config -Directory $directory -Mode $launch.Save
        Write-Host "claude: $directory -> $($launch.Save)"
        return
    }

    $application = Get-Command claude -CommandType Application -ErrorAction Ignore | Select-Object -First 1
    if (-not $application) {
        Write-Error 'claude: no claude executable on PATH'
        return
    }

    $passed = $launch.Arguments
    $previous = $env:CLAUDE_MODEL_ROUTER
    try {
        if ($launch.Route) { $env:CLAUDE_MODEL_ROUTER = 'on' }
        # A function does not hand its pipeline input on to a program by itself.
        if ($MyInvocation.ExpectingInput) { $input | & $application.Source @passed }
        else { & $application.Source @passed }
    }
    finally {
        # Assigning $null removes the variable.
        if ($launch.Route) { $env:CLAUDE_MODEL_ROUTER = $previous }
    }
}
