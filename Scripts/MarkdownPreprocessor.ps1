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
    [OutputType([int])]
    param([string]$Text, [int]$Index)
    $slice = $Text.Substring(0, [Math]::Min($Index, $Text.Length))
    return ($slice -split '\r?\n').Count - 1  # 0-based
}

function Test-MarkdownInlineCode {
    <#
    .SYNOPSIS
    Returns $true when the character at Index falls inside an inline code span on its line.

    .DESCRIPTION
    Scans the line containing Index for backtick code spans using the CommonMark rule: an
    opening run of N backticks is closed by the first subsequent run of exactly N backticks.
    Returns $true if the column offset is inside any such span (delimiters inclusive).
    Keeps the same line-scoped, dependency-free style as Get-FencedLineNumbers.

    Pass the pre-split Lines array (e.g. $text -split '\r?\n') to avoid a redundant full-
    document split when this function is called in a loop where the split is already available.

    .PARAMETER Text
    The full document text.

    .PARAMETER Index
    Character offset (0-based) of the position to test.

    .PARAMETER Lines
    Optional pre-split line array for the document. When supplied the internal full-document
    split is skipped, which matters when calling this function in a per-match loop. Pass
    $null or omit to let the function split $Text internally.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [ValidateNotNullOrEmpty()]
        [string]$Text,
        [int]$Index,
        [AllowNull()]
        [string[]]$Lines
    )
    # One slice-split gives both the line number and the column offset.
    $slice = $Text.Substring(0, [Math]::Min($Index, $Text.Length))
    $sliceLines = $slice -split '\r?\n'
    $lineNum = $sliceLines.Count - 1
    $col = $sliceLines[-1].Length

    $allLines = if ($Lines -and $Lines.Count -gt 0) { $Lines } else { $Text -split '\r?\n' }
    if ($lineNum -ge $allLines.Count) { return $false }
    $line = $allLines[$lineNum]

    # Scan left-to-right for backtick code spans.
    # CommonMark §6.1: a backtick string is "neither preceded nor followed by a backtick
    # character", so a wrong-length run is an indivisible unit — scanning resumes after the
    # entire run, not from within it. This is correct: individual backticks inside a longer
    # run are not valid openers or closers per spec.
    $pos = 0
    $lineLen = $line.Length
    while ($pos -lt $lineLen) {
        if ($line[$pos] -ne '`') { $pos++; continue }
        $openStart = $pos
        while ($pos -lt $lineLen -and $line[$pos] -eq '`') { $pos++ }
        $runLen = $pos - $openStart
        # Search forward for a closing run of exactly $runLen backticks
        $search = $pos
        $found = $false
        while ($search -lt $lineLen) {
            if ($line[$search] -eq '`') {
                $closeStart = $search
                while ($search -lt $lineLen -and $line[$search] -eq '`') { $search++ }
                if ($search - $closeStart -eq $runLen) {
                    if ($col -ge $openStart -and $col -lt $search) { return $true }
                    $pos = $search
                    $found = $true
                    break
                }
                # Wrong-length run: per CommonMark it cannot split into valid backtick
                # strings, so resume after it ($search already advanced past the run).
            }
            else {
                $search++
            }
        }
        # Unclosed opener: per CommonMark it is a literal backtick string. $search is at
        # the end of the line (the inner loop scanned all remaining backtick runs and found
        # none matching). Skip $pos to $search so the outer loop doesn't redundantly re-scan
        # those runs as potential new openers.
        if (-not $found) { $pos = $search; continue }
    }
    return $false
}

function Get-MarkdownTitle {
    [CmdletBinding()]
    [OutputType([string])]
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
    [OutputType([string])]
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
    [OutputType([string])]
    param(
        [ValidateNotNullOrEmpty()]
        [string]$Text
    )

    $lines = $Text -split '\r?\n'
    $fenced = Get-FencedLineNumbers -Text $Text
    $markerPattern = '^\s*<!--\s*metadata\s*[-=]\s*(start|end)\s*-->\s*$'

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
    [OutputType([string])]
    param(
        [ValidateNotNullOrEmpty()]
        [string]$Text
    )

    $lines = $Text -split '\r?\n'
    $fenced = Get-FencedLineNumbers -Text $Text
    $markerPattern = '^\s*<!--\s*content\s*[-=]\s*(start|end)\s*-->\s*$'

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
    [OutputType([string])]
    param(
        [ValidateNotNullOrEmpty()]
        [string]$Text
    )

    $lines = $Text -split '\r?\n'
    $fenced = Get-FencedLineNumbers -Text $Text
    $markerPattern = '^\s*<!--\s*exclude\s*[-=]\s*(on|off|start|end)\s*-->\s*$'

    $result = [System.Collections.Generic.List[string]]::new()
    $inExclude = $false

    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($fenced.Contains($i)) {
            $result.Add($lines[$i])
            continue
        }
        if ($lines[$i] -match $markerPattern) {
            $state = $Matches[1]
            if ($state -in 'off', 'end' -and -not $inExclude) {
                Write-Warning "Unmatched <!-- exclude=$state --> at line $($i + 1) — no preceding exclude=on/start (or exclude-on/start)."
            }
            $inExclude = $state -in 'on', 'start'
            continue
        }
        if (-not $inExclude) {
            $result.Add($lines[$i])
        }
    }

    if ($inExclude) {
        Write-Warning 'Unclosed <!-- exclude=on/start --> (or exclude-on/start) — content stripped to end of file.'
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
    [OutputType([string])]
    param(
        [ValidateNotNullOrEmpty()]
        [string]$Text
    )
    foreach ($cmd in $script:preprocessorCommands.GetEnumerator()) {
        $Text = & $cmd.Value $Text
    }
    return $Text
}
