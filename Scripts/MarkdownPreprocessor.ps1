# =============================================================================
# Markdown Preprocessor Helpers
# Dot-source this file to get the preprocessor functions.
# =============================================================================

function Get-FencedLineNumbers {
    <#
    .SYNOPSIS
    Returns a HashSet of 0-based line indices that fall inside code fence blocks.

    Write-Output -NoEnumerate preserves the HashSet as a single object. Without it,
    PowerShell unrolls any IEnumerable: a non-empty HashSet produces a stream of
    integers (caller gets int[], not HashSet), and an empty HashSet produces nothing
    (caller receives $null). Both cases would break Contains() at the call site.
    #>
    [CmdletBinding()]
    [OutputType([System.Collections.Generic.HashSet[int]])]
    param([string]$Text)
    $fenced = [System.Collections.Generic.HashSet[int]]::new()
    $lines = $Text -split '\r?\n'
    $inFence = $false
    $fenceChar = ''
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $line = $lines[$i]
        if (-not $inFence) {
            if ($line -match '^(`{3,}|~{3,})') {
                $inFence = $true
                $fenceChar = $Matches[1][0].ToString()
            }
        }
        else {
            if ($line -match "^($([regex]::Escape($fenceChar)){3,})[ \t]*$") {
                $inFence = $false
            }
            else {
                [void]$fenced.Add($i)
            }
        }
    }
    Write-Output -NoEnumerate $fenced
}

function Get-MatchLineNumber {
    [CmdletBinding()]
    param([string]$Text, [int]$Index)
    $slice = $Text.Substring(0, [Math]::Min($Index, $Text.Length))
    return ($slice -split '\r?\n').Count - 1  # 0-based
}

function Get-MarkdownTitle {
    [CmdletBinding()]
    param([string]$Text, [string]$Fallback)
    $fenced = Get-FencedLineNumbers -Text $Text
    foreach ($m in [regex]::Matches($Text, '(?m)^#{1,6}[ \t]+(?<title>.+)')) {
        if (-not $fenced.Contains((Get-MatchLineNumber -Text $Text -Index $m.Index))) {
            return $m.Groups['title'].Value.Trim()
        }
    }
    return $Fallback
}

function Remove-MarkdownTopHeading {
    <#
    .SYNOPSIS
    Removes the first non-fenced heading when its text exactly matches the given title.
    #>
    [CmdletBinding()]
    param(
        [ValidateNotNull()]
        [string]$Text,

        [ValidateNotNull()]
        [string]$Title
    )
    $lines = $Text -split '\r?\n'
    $fenced = Get-FencedLineNumbers -Text $Text
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($fenced.Contains($i)) { continue }
        if ($lines[$i] -match '^#{1,6}[ \t]+(?<title>.+)') {
            $headingText = $Matches['title'].Trim()
            if ($headingText -ceq $Title) {
                $result = [System.Collections.Generic.List[string]]::new($lines)
                $result.RemoveAt($i)
                if ($i -lt $result.Count -and $result[$i] -match '^\s*$') {
                    $result.RemoveAt($i)
                }
                return $result -join "`n"
            }
            return $Text
        }
    }
    return $Text
}

function Remove-PreprocessorMetadataContent {
    [CmdletBinding()]
    param(
        [ValidateNotNullOrEmpty()]
        [string]$Text
    )

    $lines = $Text -split '\r?\n'
    $fenced = Get-FencedLineNumbers -Text $Text
    $markerPattern = '^\s*<!--\s*metadata\s*=\s*(start|end)\s*-->\s*$'

    $result = [System.Collections.Generic.List[string]]::new()
    $inMetadata = $false

    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($fenced.Contains($i)) {
            $result.Add($lines[$i])
            continue
        }
        if ($lines[$i] -match $markerPattern) {
            $state = $Matches[1]
            if ($state -eq 'end' -and -not $inMetadata) {
                Write-Warning "Unmatched <!-- metadata=end --> at line $($i + 1) — no preceding metadata=start."
            }
            $inMetadata = $state -eq 'start'
            continue
        }
        if (-not $inMetadata) {
            $result.Add($lines[$i])
        }
    }

    if ($inMetadata) {
        Write-Warning 'Unclosed <!-- metadata=start --> — stripped to end of file.'
    }

    return $result -join "`n"
}

function Remove-PreprocessorContentMarkers {
    [CmdletBinding()]
    param(
        [ValidateNotNullOrEmpty()]
        [string]$Text
    )

    $lines = $Text -split '\r?\n'
    $fenced = Get-FencedLineNumbers -Text $Text
    $markerPattern = '^\s*<!--\s*content\s*=\s*(start|end)\s*-->\s*$'

    $result = [System.Collections.Generic.List[string]]::new()
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($fenced.Contains($i)) {
            $result.Add($lines[$i])
            continue
        }
        if ($lines[$i] -match $markerPattern) {
            continue  # strip the marker line, preserve content between
        }
        $result.Add($lines[$i])
    }

    return $result -join "`n"
}

function Remove-PreprocessorExcludedContent {
    [CmdletBinding()]
    param(
        [ValidateNotNullOrEmpty()]
        [string]$Text
    )

    $lines = $Text -split '\r?\n'
    $fenced = Get-FencedLineNumbers -Text $Text
    $markerPattern = '^\s*<!--\s*exclude\s*=\s*(on|off)\s*-->\s*$'

    $result = [System.Collections.Generic.List[string]]::new()
    $inExclude = $false

    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($fenced.Contains($i)) {
            $result.Add($lines[$i])
            continue
        }
        if ($lines[$i] -match $markerPattern) {
            $state = $Matches[1]
            if ($state -eq 'off' -and -not $inExclude) {
                Write-Warning "Unmatched <!-- exclude=off --> at line $($i + 1) — no preceding exclude=on."
            }
            $inExclude = $state -eq 'on'
            continue
        }
        if (-not $inExclude) {
            $result.Add($lines[$i])
        }
    }

    return $result -join "`n"
}

function Update-PreprocessorEscapedNewline {
    <#
    .SYNOPSIS
    Replaces literal backslash-n sequences outside fenced code blocks with real newlines.

    .DESCRIPTION
    Corrects markdown text produced by the Jira MCP server, which emits '\n' as a literal
    two-character sequence instead of a real line break. Lines inside fenced code blocks are
    left unchanged so that code samples containing literal '\n' strings are not corrupted.

    NOTE: This function is intentionally NOT registered in $script:preprocessorCommands
    because the transformation is destructive for callers whose content legitimately contains
    the text '\n' (e.g. Confluence pages). Callers must invoke it explicitly before calling
    Invoke-MarkdownPreprocessor.

    .PARAMETER Text
    The markdown string to process.

    .EXAMPLE
    Update-PreprocessorEscapedNewline -Text "Line one\nLine two"
    # Returns:
    # Line one
    # Line two
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [ValidateNotNullOrEmpty()]
        [string]$Text
    )
    $lines = $Text -split '\r?\n'
    $fenced = Get-FencedLineNumbers -Text $Text
    $result = [System.Collections.Generic.List[string]]::new($lines.Count)
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($fenced.Contains($i)) {
            $result.Add($lines[$i])
        }
        else {
            # -replace injects real newlines into the entry; these are preserved correctly
            # by the subsequent -join "`n" and produce the intended multi-line output.
            $result.Add(($lines[$i] -replace '\\n', "`n"))
        }
    }
    return $result -join "`n"
}

$script:preprocessorCommands = [ordered]@{
    'metadata' = { param([string]$Text) Remove-PreprocessorMetadataContent -Text $Text }
    'exclude'  = { param([string]$Text) Remove-PreprocessorExcludedContent -Text $Text }
    'content'  = { param([string]$Text) Remove-PreprocessorContentMarkers -Text $Text }  # strips marker lines only; content between markers is preserved
}

function Invoke-MarkdownPreprocessor {
    <#
    .SYNOPSIS
    Runs registered preprocessor commands over markdown text and returns the transformed result.
    #>
    [CmdletBinding()]
    param(
        [ValidateNotNullOrEmpty()]
        [string]$Text
    )
    foreach ($cmd in $script:preprocessorCommands.GetEnumerator()) {
        $Text = & $cmd.Value $Text
    }
    return $Text
}
