# Status line for Claude Code. Reads the session payload as JSON on stdin and
# prints two lines:
#   <dir> [wt:<name>]  (<branch> +S ~M)  <model>
#   <bar> <pct>% | $<cost> | <m>m<s>s | 5h:<n>%
# Line 1 shows the working directory with $HOME as ~, the worktree name when the
# session runs in one, the git branch with the counts of staged (+S) and
# unstaged (~M) changed files, and the model. Line 2 shows a 10-cell context
# window bar (green below 70%, yellow to 89%, red from 90%), the session cost and
# duration, and the five-hour rate limit when the payload carries it.
#
# Must always exit 0: Claude Code discards the output on a non-zero exit. An
# empty or invalid payload prints nothing.

# Claude Code pipes UTF-8 in and out. Without these settings pwsh uses the
# console's OEM code page both ways and strips the colour codes.
[Console]::InputEncoding  = [System.Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$PSStyle.OutputRendering  = 'Ansi'

try { $data = $input | Out-String | ConvertFrom-Json -ErrorAction Stop } catch { exit 0 }
if ($null -eq $data) { exit 0 }

function Get-Floor {
    # $Value rounded down, or 0 when it is missing or not a number.
    param($Value)
    try { [long][Math]::Floor([double]$Value) } catch { 0 }
}

$ESC    = [char]27
$GREEN  = "$ESC[32m"
$YELLOW = "$ESC[33m"
$RED    = "$ESC[31m"
$DIM    = "$ESC[2m"
$RESET  = "$ESC[0m"

$dir      = [string]($data.workspace.current_dir ? $data.workspace.current_dir : $data.cwd)
$worktree = $data.worktree.name ? $data.worktree.name : $data.workspace.git_worktree
$model    = $data.model.display_name

# Only a whole path segment counts, so a sibling such as C:\Users\me2 stays whole.
$shownDir = $dir
if ($HOME -and $dir.StartsWith($HOME, [StringComparison]::OrdinalIgnoreCase)) {
    $rest = $dir.Substring($HOME.Length)
    if ($rest -eq '' -or $rest[0] -in '\', '/') { $shownDir = "~$rest" }
}

# --no-optional-locks keeps the status line from holding the index lock against
# the user's own git commands.
$gitPart = ''
if ($dir -and (Get-Command git -CommandType Application -ErrorAction Ignore)) {
    $branch = git --no-optional-locks -C $dir branch --show-current 2>$null
    if ($branch) {
        $staged   = @(git --no-optional-locks -C $dir diff --cached --numstat 2>$null).Count
        $modified = @(git --no-optional-locks -C $dir diff --numstat 2>$null).Count
        $gitPart = $branch
        if ($staged -gt 0)   { $gitPart += " ${GREEN}+$staged${RESET}" }
        if ($modified -gt 0) { $gitPart += " ${YELLOW}~$modified${RESET}" }
        $gitPart = "($gitPart)"
    }
}

$place = @($shownDir; if ($worktree) { "${DIM}[wt:$worktree]${RESET}" }) -ne '' -join ' '
Write-Host (@($place, $gitPart, $model) -ne $null -ne '' -join '  ')

$pct = Get-Floor $data.context_window.used_percentage
$barColor = if ($pct -ge 90) { $RED } elseif ($pct -ge 70) { $YELLOW } else { $GREEN }
$filled = [Math]::Clamp((Get-Floor ($pct / 10)), 0, 10)
$bar    = ('▓' * $filled) + ('░' * (10 - $filled))

try { $cost = [double]$data.cost.total_cost_usd } catch { $cost = 0.0 }
$costStr = '$' + $cost.ToString('F2', [cultureinfo]::InvariantCulture)

$totalSecs = Get-Floor ($data.cost.total_duration_ms / 1000)
$mins = Get-Floor ($totalSecs / 60)
$secs = $totalSecs % 60

# Pro and Max only; absent for API users.
$fiveHour = $data.rate_limits.five_hour.used_percentage
$ratePart = if ($null -ne $fiveHour) { " ${DIM}| 5h:$(Get-Floor $fiveHour)%${RESET}" }

Write-Host "$barColor$bar$RESET $pct% ${DIM}|${RESET} ${YELLOW}$costStr${RESET} ${DIM}|${RESET} ${mins}m${secs}s$ratePart"
exit 0
