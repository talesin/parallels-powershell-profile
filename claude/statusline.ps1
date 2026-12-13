# Claude Code reads this output as UTF-8 through a pipe. Without these two
# settings pwsh writes the console's OEM code page and strips the colour codes.
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$PSStyle.OutputRendering  = 'Ansi'

$json = $input | Out-String
$data = $json | ConvertFrom-Json

$model   = $data.model.display_name
$cwd     = $data.workspace.current_dir
$dirname = Split-Path $cwd -Leaf

try { $pct   = [int]$data.context_window.used_percentage }   catch { $pct   = 0 }
try { $cost  = [double]$data.cost.total_cost_usd }           catch { $cost  = 0.0 }
try { $durMs = [long]$data.cost.total_duration_ms }          catch { $durMs = 0 }

$ESC    = [char]27
$CYAN   = "$ESC[36m"
$GREEN  = "$ESC[32m"
$YELLOW = "$ESC[33m"
$RED    = "$ESC[31m"
$DIM    = "$ESC[2m"
$RESET  = "$ESC[0m"

# Worktree indicator (--worktree sessions or any linked git worktree)
$worktree = ""
if ($data.worktree -and $data.worktree.name) {
    $worktree = " ${DIM}[wt:$($data.worktree.name)]${RESET}"
} elseif ($data.workspace.git_worktree) {
    $worktree = " ${DIM}[wt:$($data.workspace.git_worktree)]${RESET}"
}

# Git branch + staged/modified counts
$branchPart = ""
try {
    $b = git branch --show-current 2>$null
    if ($b) {
        $staged   = (git diff --cached --numstat 2>$null).Count
        $modified = (git diff --numstat 2>$null).Count
        $ind = ""
        if ($staged -gt 0)   { $ind += " ${GREEN}+$staged${RESET}" }
        if ($modified -gt 0) { $ind += " ${YELLOW}~$modified${RESET}" }
        $branchPart = " ${DIM}|${RESET} $b$ind"
    }
} catch {}

# Line 1: model · folder · worktree · branch
Write-Host "${CYAN}[$model]${RESET} $dirname$worktree$branchPart"

# Context bar (green < 70%, yellow 70–89%, red 90%+)
if ($pct -ge 90)     { $barColor = $RED }
elseif ($pct -ge 70) { $barColor = $YELLOW }
else                  { $barColor = $GREEN }
$filled = [Math]::Min(10, [int]($pct / 10))
$bar    = ("▓" * $filled) + ("░" * (10 - $filled))

$mins    = [int]($durMs / 60000)
$secs    = [int](($durMs % 60000) / 1000)
$costStr = "`$$($cost.ToString('F2'))"

# Rate limit (Pro/Max only; absent for API users)
$ratePart = ""
try {
    if ($data.rate_limits -and $data.rate_limits.five_hour) {
        $fiveH    = [int]$data.rate_limits.five_hour.used_percentage
        $ratePart = " ${DIM}| 5h:$fiveH%${RESET}"
    }
} catch {}

# Line 2: context bar · % · cost · duration · rate limit
Write-Host "$barColor$bar$RESET $pct% ${DIM}|${RESET} ${YELLOW}$costStr${RESET} ${DIM}|${RESET} ${mins}m${secs}s$ratePart"
