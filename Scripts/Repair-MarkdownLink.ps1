#Requires -Version 7.0
<#
.SYNOPSIS
    Repair local link paths and normalize path separators in markdown files.

.DESCRIPTION
    Walks every *.md file under -RootPath and fixes three common link problems:

    1. Root-relative paths: VS Code generates paths relative to the workspace root
       rather than to the containing markdown file. This script rewrites them to be
       relative to the file they appear in.

    2. Windows path separators: VS Code uses backslashes (\) on Windows. Markdown
       parsers treat \ as an escape character in some contexts. This script normalizes
       all local link paths to use forward slashes.

    3. Moved files — ancestor walk: when a relative link still can't be resolved,
       the leading ./  and ../  segments are stripped to form a stem, and the stem is
       tried at each ancestor directory of the source file up to RootPath. If the file
       exists at any ancestor level, the link is rewritten to that location. This
       strategy uses direct filesystem checks and is not affected by -IgnorePath.

    4. Moved files — basename index: if the ancestor walk also fails, the bare
       filename is looked up against an index of all files under RootPath. If exactly
       one file in the tree shares that name, the link is rewritten to point to it.
       Use -ResolveAmbiguous Closest to automatically pick the best match when
       multiple files share the same name.

    Absolute paths keep their form; only their separators are normalized.
    Remote URLs (https://, etc.) and anchor-only links (#section) are always skipped.
    Paths that cannot be resolved at all are left unchanged and reported as warnings.

    Use -WhatIf to preview changes without modifying any files.

.PARAMETER RootPath
    Root directory to search. All *.md files under this directory are processed.
    This should be the VS Code workspace root (the path VS Code uses as the base
    for relative links when pasting).

.PARAMETER Exclude
    Directory name segments to skip when walking the tree. Any file whose path
    contains one of these segments (case-insensitive) is skipped. Defaults to
    common tooling directories: .git, node_modules, .venv, __pycache__.

.PARAMETER ResolveAmbiguous
    Controls how moved-file lookup handles multiple basename matches:
      None    (default) — warn and leave unchanged.
      Closest — pick the candidate whose directory shares the most trailing path
                segments with the markdown file's own directory. If two candidates
                tie, the link is left unchanged and a warning is emitted.

.PARAMETER IgnorePath
    Relative paths (relative to RootPath) to ignore entirely. Accepts files and
    directories. Matching files are excluded from both the source scan (they are
    not processed as markdown files) and the basename index (they are not
    considered as moved-file candidates). Links whose unresolvable target falls
    under one of these paths are silently skipped rather than warned about.

.PARAMETER IgnoreLink
    Link target patterns to suppress warnings for. Supports PowerShell wildcards
    (* and ?). Any unresolvable link whose target matches one of these patterns
    is silently skipped. Useful for placeholder text (e.g. 'url') or known
    broken patterns (e.g. '*.html#*', '[http*').

    Defaults can also be supplied via .repair-markdown-link.json in RootPath —
    see the Config File section below for the schema.

.NOTES
    Config file: if a file named .repair-markdown-link.json exists directly in
    RootPath, it is loaded automatically. Command-line parameters take precedence
    over config values for scalar settings (Exclude, ResolveAmbiguous); array
    settings (IgnorePath, IgnoreLink) are merged.

    Schema:
    {
      "ignorePaths":       ["_jira", "_people", "_mail"],
      "ignoreLinks":       ["url", "*.html#*", "[http*"],
      "exclude":           [".git", "node_modules", ".obsidian"],
      "resolveAmbiguous":  "Closest"
    }

    HTML self-anchors: links of the form "same-basename.html#N" — where the
    basename matches the containing .md file — are automatically rewritten to
    the anchor-only form "#N", which is valid markdown.

.EXAMPLE
    .\Repair-MarkdownLink.ps1 -RootPath C:\Notes -WhatIf
    Preview what would change across all markdown files under C:\Notes.

.EXAMPLE
    .\Repair-MarkdownLink.ps1 -RootPath .
    Repair all markdown files in the current directory tree.

.EXAMPLE
    .\Repair-MarkdownLink.ps1 -RootPath C:\Notes -Verbose
    Repair and show per-link detail for every change.

.EXAMPLE
    .\Repair-MarkdownLink.ps1 -RootPath C:\Notes -Exclude '.git', '.obsidian'
    Repair, skipping .git and .obsidian directories.

.EXAMPLE
    .\Repair-MarkdownLink.ps1 -RootPath C:\Notes -ResolveAmbiguous Closest
    Auto-fix moved files even when multiple candidates share the same name,
    picking the one closest in directory structure to the referencing file.

.EXAMPLE
    .\Repair-MarkdownLink.ps1 -RootPath C:\Notes -IgnorePath '_jira', 'archive'
    Repair, silently ignoring any links that point into _jira/ or archive/ and
    not processing markdown files from those directories.

.EXAMPLE
    .\Repair-MarkdownLink.ps1 -RootPath C:\Notes -IgnoreLink 'url', '*.html#*'
    Suppress warnings for links whose target is the literal word 'url' or
    matches the pattern '*.html#*'.
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory, Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string]$RootPath,

    [Parameter()]
    [string[]]$Exclude = @('.git', 'node_modules', '.venv', '__pycache__'),

    [Parameter()]
    [ValidateSet('None', 'Closest')]
    [string]$ResolveAmbiguous = 'None',

    [Parameter()]
    [string[]]$IgnorePath = @(),

    [Parameter()]
    [string[]]$IgnoreLink = @()
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. "$PSScriptRoot/MarkdownPreprocessor.ps1"

$script:utf8NoBom       = [System.Text.UTF8Encoding]::new($false)
$script:whitespaceChars = [char[]]@(' ', "`t")
$script:remotePattern   = [regex]::new(
    '^(https?:|ftp:|mailto:|data:|file:|//|#)',
    [System.Text.RegularExpressions.RegexOptions]::Compiled
)

#region Validation

$resolvedRoot = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($RootPath)
if (-not (Test-Path -LiteralPath $resolvedRoot -PathType Container)) {
    $PSCmdlet.ThrowTerminatingError(
        [System.Management.Automation.ErrorRecord]::new(
            [System.IO.DirectoryNotFoundException]::new("RootPath not found or is not a directory: $resolvedRoot"),
            'RootPathNotFound',
            [System.Management.Automation.ErrorCategory]::ObjectNotFound,
            $resolvedRoot
        )
    )
}

# Load per-repo config file, if present — CLI params take precedence for scalars;
# array params (IgnorePath, IgnoreLink) are merged.
$configPath = [System.IO.Path]::Combine($resolvedRoot, '.repair-markdown-link.json')
if (Test-Path -LiteralPath $configPath -PathType Leaf) {
    $cfg = Get-Content -LiteralPath $configPath -Raw | ConvertFrom-Json
    if (-not $PSBoundParameters.ContainsKey('Exclude') -and
            $null -ne $cfg.PSObject.Properties['exclude']) {
        $Exclude = [string[]]$cfg.exclude
    }
    if (-not $PSBoundParameters.ContainsKey('ResolveAmbiguous') -and
            $null -ne $cfg.PSObject.Properties['resolveAmbiguous']) {
        $cfgAmbiguous = [string]$cfg.resolveAmbiguous
        if ($cfgAmbiguous -notin 'None', 'Closest') {
            $PSCmdlet.ThrowTerminatingError(
                [System.Management.Automation.ErrorRecord]::new(
                    [System.ArgumentException]::new(
                        "Config '$configPath': resolveAmbiguous must be 'None' or 'Closest'. Got: '$cfgAmbiguous'"),
                    'InvalidConfigValue',
                    [System.Management.Automation.ErrorCategory]::InvalidData,
                    $configPath
                )
            )
        }
        $ResolveAmbiguous = $cfgAmbiguous
    }
    if ($null -ne $cfg.PSObject.Properties['ignorePaths']) {
        $merged = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($v in $IgnorePath)                    { [void]$merged.Add($v) }
        foreach ($v in [string[]]$cfg.ignorePaths)     { [void]$merged.Add($v) }
        $IgnorePath = [string[]]$merged
    }
    if ($null -ne $cfg.PSObject.Properties['ignoreLinks']) {
        $merged = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($v in $IgnoreLink)                    { [void]$merged.Add($v) }
        foreach ($v in [string[]]$cfg.ignoreLinks)     { [void]$merged.Add($v) }
        $IgnoreLink = [string[]]$merged
    }
    Write-Verbose "Loaded config from $configPath"
}

# Resolve IgnorePath entries to absolute paths for fast prefix matching
$resolvedIgnorePaths = [System.Collections.Generic.List[string]]::new()
foreach ($ip in $IgnorePath) {
    $abs = [System.IO.Path]::GetFullPath([System.IO.Path]::Combine($resolvedRoot, $ip))
    $resolvedIgnorePaths.Add($abs)
}

#endregion

#region Private helpers

function Test-LinkIgnored {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory)]
        [string]$RawPath,

        [Parameter()]
        [AllowEmptyCollection()]
        [string[]]$IgnoreLinks = @()
    )
    foreach ($pattern in $IgnoreLinks) {
        if ($RawPath -like $pattern) { return $true }
    }
    return $false
}

function Test-UnderIgnoredPath {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [string]$FullPath,
        [System.Collections.Generic.List[string]]$IgnoredPaths
    )
    $sep = [string][System.IO.Path]::DirectorySeparatorChar
    foreach ($ip in $IgnoredPaths) {
        if ($FullPath.Equals($ip, [System.StringComparison]::OrdinalIgnoreCase) -or
            $FullPath.StartsWith($ip + $sep, [System.StringComparison]::OrdinalIgnoreCase)) {
            return $true
        }
    }
    return $false
}

function Test-PathExcluded {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [string]$FullName,
        [string]$Root,
        [System.Collections.Generic.HashSet[string]]$ExcludeSet
    )
    $rel = $FullName.Substring($Root.Length).TrimStart(
        [char][System.IO.Path]::DirectorySeparatorChar, [char]'/'
    )
    foreach ($part in ($rel -split '[/\\]')) {
        if ($ExcludeSet.Contains($part)) { return $true }
    }
    return $false
}

function Resolve-ClosestCandidate {
    <#
    Scores each candidate by how many trailing directory segments it shares with MdDir.
    Returns the top-scoring file, or $null when the top two candidates tie.
    #>
    [CmdletBinding()]
    [OutputType([System.IO.FileInfo])]
    param(
        [System.Collections.Generic.List[System.IO.FileInfo]]$Candidates,
        [string]$MdDir
    )
    $mdSegments = $MdDir -split '[/\\]'
    $scored = [System.Collections.Generic.List[pscustomobject]]::new()
    foreach ($c in $Candidates) {
        $candSegments = $c.DirectoryName -split '[/\\]'
        $shared = 0
        $i = $mdSegments.Count - 1
        $j = $candSegments.Count - 1
        while ($i -ge 0 -and $j -ge 0 -and $mdSegments[$i] -ieq $candSegments[$j]) {
            $shared++; $i--; $j--
        }
        $scored.Add([pscustomobject]@{ File = $c; Score = $shared })
    }
    $sorted = $scored | Sort-Object Score -Descending
    if ($sorted.Count -ge 2 -and $sorted[0].Score -eq $sorted[1].Score) { return $null }
    return $sorted[0].File
}

function Resolve-AncestorWalk {
    <#
    Strips leading ./  and ../  segments from DecodedRelative to form a stem,
    then tries Combine(ancestor, stem) at each ancestor of MdDir from MdDir
    up to RootPath inclusive. Returns the full path of the closest match
    (smallest walk distance), or $null when nothing resolves.
    SkipPath1/SkipPath2 are already-tried resolved paths that are bypassed to
    avoid re-discovering a resolution handled by an earlier step.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [string]$DecodedRelative,
        [string]$MdDir,
        [string]$RootPath,
        [string]$SkipPath1 = '',
        [string]$SkipPath2 = ''
    )
    $stem = $DecodedRelative -replace '^(?:\.[\\/]+|\.\.[\\/]+)+', ''
    if ($stem -eq '') { return $null }
    $current = $MdDir
    while ($true) {
        $cand = [System.IO.Path]::GetFullPath([System.IO.Path]::Combine($current, $stem))
        $isSkip = (($SkipPath1 -ne '' -and $cand.Equals($SkipPath1, [System.StringComparison]::OrdinalIgnoreCase)) -or
                   ($SkipPath2 -ne '' -and $cand.Equals($SkipPath2, [System.StringComparison]::OrdinalIgnoreCase)))
        if (-not $isSkip -and (Test-Path -LiteralPath $cand)) {
            return $cand
        }
        if ($current.Equals($RootPath, [System.StringComparison]::OrdinalIgnoreCase)) { break }
        $parent = [System.IO.Path]::GetDirectoryName($current)
        if ([string]::IsNullOrEmpty($parent) -or
            $parent.Equals($current, [System.StringComparison]::OrdinalIgnoreCase)) { break }
        if (-not $parent.StartsWith($RootPath, [System.StringComparison]::OrdinalIgnoreCase)) { break }
        $current = $parent
    }
    return $null
}

function Get-RepairedPath {
    <#
    Classify and, if necessary, repair a single link path value.
    Returns a pscustomobject with:
      NewPath    - the replacement string, or $null if no change is needed
      Action     - one of: Skip-Remote | Skip-Anchor | Unchanged |
                           AbsoluteSlashed | AlreadyCorrect-Slashed | Rewritten |
                           MovedRelative | MovedResolved | MovedResolved-Closest |
                           SelfHtmlAnchor | Ambiguous | Broken | Ignored
      Candidates - [List[FileInfo]] populated only when Action is 'Ambiguous'
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [string]$RawPath,
        [string]$MdDir,
        [string]$RootPath,
        [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[System.IO.FileInfo]]]$BasenameIndex,
        [string]$ResolveAmbiguous = 'None',
        [System.Collections.Generic.List[string]]$IgnoredPaths = $null,

        [AllowEmptyString()]
        [string]$MdBasenameNoExt = '',

        [AllowEmptyCollection()]
        [string[]]$IgnoreLinks = @()
    )

    # Strip angle-bracket wrapping e.g. <https://...> or inline [text](<url>) forms.
    # The reference-def regex already excludes <> from its capture group; this handles
    # inline links where the brackets are included in the matched path group.
    if ($RawPath.StartsWith('<') -and $RawPath.EndsWith('>') -and $RawPath.Length -gt 2) {
        $RawPath = $RawPath.Substring(1, $RawPath.Length - 2)
    }

    # Remote, scheme-based, or anchor-only — skip immediately
    if ($script:remotePattern.IsMatch($RawPath)) {
        return [pscustomobject]@{ NewPath = $null; Action = 'Skip-Remote'; Candidates = $null }
    }

    # Split off any #fragment or ?query suffix for filesystem resolution
    $pathOnly = $RawPath
    $suffix   = ''
    if ($pathOnly -match '^(?<p>[^#?]*)(?<s>[#?].*)$') {
        $pathOnly = $Matches['p']
        $suffix   = $Matches['s']
    }

    if ($pathOnly -eq '') {
        return [pscustomobject]@{ NewPath = $null; Action = 'Skip-Anchor'; Candidates = $null }
    }

    # URL-decode for filesystem resolution (VS Code encodes spaces as %20)
    $wasEncoded = $pathOnly -match '%[0-9A-Fa-f]{2}'
    $decoded    = [Uri]::UnescapeDataString($pathOnly)

    # HTML self-anchor: "same-basename.html#N" in a file "same-basename.md" → "#N".
    # Restricted to bare filenames (no directory components) to avoid false matches.
    if ($suffix -ne '' -and $MdBasenameNoExt -ne '' -and
        -not $decoded.Contains('/') -and -not $decoded.Contains('\') -and
        [System.IO.Path]::GetExtension($decoded) -ieq '.html') {
        $htmlBase = [System.IO.Path]::GetFileNameWithoutExtension($decoded)
        if ($htmlBase -ieq $MdBasenameNoExt) {
            return [pscustomobject]@{ NewPath = $suffix; Action = 'SelfHtmlAnchor'; Candidates = $null }
        }
    }

    # Absolute path — normalize separators only
    if ([System.IO.Path]::IsPathRooted($decoded)) {
        $normalized = $decoded.Replace('\', '/') + $suffix
        if ($normalized -ceq $RawPath) {
            return [pscustomobject]@{ NewPath = $null; Action = 'Unchanged'; Candidates = $null }
        }
        return [pscustomobject]@{ NewPath = $normalized; Action = 'AbsoluteSlashed'; Candidates = $null }
    }

    # Relative — try file-relative resolution first (already-correct case)
    $fileRelAbs = [System.IO.Path]::GetFullPath([System.IO.Path]::Combine($MdDir, $decoded))
    if (Test-Path -LiteralPath $fileRelAbs) {
        $normalized = $pathOnly.Replace('\', '/') + $suffix
        if ($normalized -ceq $RawPath) {
            return [pscustomobject]@{ NewPath = $null; Action = 'Unchanged'; Candidates = $null }
        }
        return [pscustomobject]@{ NewPath = $normalized; Action = 'AlreadyCorrect-Slashed'; Candidates = $null }
    }

    # Relative — try root-relative resolution (VS Code workspace-root paste case)
    $rootRelAbs = [System.IO.Path]::GetFullPath([System.IO.Path]::Combine($RootPath, $decoded))
    if (Test-Path -LiteralPath $rootRelAbs) {
        $relative   = [System.IO.Path]::GetRelativePath($MdDir, $rootRelAbs)
        $normalized = $relative.Replace('\', '/')
        if ($wasEncoded) { $normalized = $normalized -replace ' ', '%20' }
        $new = $normalized + $suffix
        if ($new -ceq $RawPath) {
            return [pscustomobject]@{ NewPath = $null; Action = 'Unchanged'; Candidates = $null }
        }
        return [pscustomobject]@{ NewPath = $new; Action = 'Rewritten'; Candidates = $null }
    }

    # Ancestor walk — try stem (decoded with leading ./  ../  stripped) at each
    # ancestor of MdDir up to RootPath. Operates on the filesystem directly so it
    # is independent of the basename index and not affected by -IgnorePath.
    $ancestorHit = Resolve-AncestorWalk -DecodedRelative $decoded -MdDir $MdDir `
                       -RootPath $RootPath -SkipPath1 $fileRelAbs -SkipPath2 $rootRelAbs
    if ($ancestorHit) {
        $relative   = [System.IO.Path]::GetRelativePath($MdDir, $ancestorHit)
        $normalized = $relative.Replace('\', '/')
        if ($wasEncoded) { $normalized = $normalized -replace ' ', '%20' }
        return [pscustomobject]@{ NewPath = ($normalized + $suffix); Action = 'MovedRelative'; Candidates = $null }
    }

    # Neither resolved — try basename index (moved-file detection)
    $basename = [System.IO.Path]::GetFileName($decoded)
    if ($basename -and $BasenameIndex.ContainsKey($basename)) {
        $candidates = $BasenameIndex[$basename]

        if ($candidates.Count -eq 1) {
            $relative   = [System.IO.Path]::GetRelativePath($MdDir, $candidates[0].FullName)
            $normalized = $relative.Replace('\', '/')
            if ($wasEncoded) { $normalized = $normalized -replace ' ', '%20' }
            return [pscustomobject]@{ NewPath = ($normalized + $suffix); Action = 'MovedResolved'; Candidates = $null }
        }

        if ($ResolveAmbiguous -eq 'Closest') {
            $best = Resolve-ClosestCandidate -Candidates $candidates -MdDir $MdDir
            if ($best) {
                $relative   = [System.IO.Path]::GetRelativePath($MdDir, $best.FullName)
                $normalized = $relative.Replace('\', '/')
                if ($wasEncoded) { $normalized = $normalized -replace ' ', '%20' }
                return [pscustomobject]@{ NewPath = ($normalized + $suffix); Action = 'MovedResolved-Closest'; Candidates = $null }
            }
        }

        if ($IgnoredPaths -and $IgnoredPaths.Count -gt 0 -and
            ((Test-UnderIgnoredPath -FullPath $fileRelAbs -IgnoredPaths $IgnoredPaths) -or
             (Test-UnderIgnoredPath -FullPath $rootRelAbs -IgnoredPaths $IgnoredPaths))) {
            return [pscustomobject]@{ NewPath = $null; Action = 'Ignored'; Candidates = $null }
        }
        if (Test-LinkIgnored -RawPath $RawPath -IgnoreLinks $IgnoreLinks) {
            return [pscustomobject]@{ NewPath = $null; Action = 'Ignored'; Candidates = $null }
        }
        return [pscustomobject]@{ NewPath = $null; Action = 'Ambiguous'; Candidates = $candidates }
    }

    if ($IgnoredPaths -and $IgnoredPaths.Count -gt 0 -and
        ((Test-UnderIgnoredPath -FullPath $fileRelAbs -IgnoredPaths $IgnoredPaths) -or
         (Test-UnderIgnoredPath -FullPath $rootRelAbs -IgnoredPaths $IgnoredPaths))) {
        return [pscustomobject]@{ NewPath = $null; Action = 'Ignored'; Candidates = $null }
    }
    if (Test-LinkIgnored -RawPath $RawPath -IgnoreLinks $IgnoreLinks) {
        return [pscustomobject]@{ NewPath = $null; Action = 'Ignored'; Candidates = $null }
    }
    return [pscustomobject]@{ NewPath = $null; Action = 'Broken'; Candidates = $null }
}

#endregion

#region Scan patterns

# Each entry: Pattern string, the named group holding the path value, and a display label.
# Reuses the canonical inline-image/link regexes from Save-ConfluencePage.ps1 (L418, L440).
$scanPatterns = @(
    [pscustomobject]@{
        Pattern = '!\[(?<alt>[^\]]*)\]\((?<path>[^)\s"]+?)(?:\s+"[^"]*")?\)'
        Group   = 'path'
        Desc    = 'inline image'
    }
    [pscustomobject]@{
        Pattern = '(?<!!)\[(?<text>[^\]]*)\]\((?<path>[^)\s"]+?)(?:\s+"[^"]*")?\)'
        Group   = 'path'
        Desc    = 'inline link'
    }
    [pscustomobject]@{
        Pattern = '(?m)^\s*\[(?<ref>[^\]]+)\]:\s+(?<dest><(?<path>[^>\r\n]*)>|(?<path>\S.*?))(?:\s+"[^"]*")?\s*$'
        Group   = 'path'
        Span    = 'dest'
        Desc    = 'reference def'
    }
    [pscustomobject]@{
        Pattern = '(?i)<a\s+[^>]*\bhref="(?<path>[^"]*)"'
        Group   = 'path'
        Desc    = 'HTML href'
    }
    [pscustomobject]@{
        Pattern = '(?i)<img\s+[^>]*\bsrc="(?<path>[^"]*)"'
        Group   = 'path'
        Desc    = 'HTML src'
    }
)

#endregion

#region Discover markdown files and build basename index

$excludeSet = [System.Collections.Generic.HashSet[string]]::new(
    [string[]]$Exclude,
    [System.StringComparer]::OrdinalIgnoreCase
)

$allFiles = [System.Collections.Generic.List[System.IO.FileInfo]]::new()
$basenameIndex = [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[System.IO.FileInfo]]]::new(
    [System.StringComparer]::OrdinalIgnoreCase
)

# Single pass: collect .md files for processing and index all files by basename
foreach ($f in (Get-ChildItem -LiteralPath $resolvedRoot -Recurse -File)) {
    if (Test-PathExcluded -FullName $f.FullName -Root $resolvedRoot -ExcludeSet $excludeSet) { continue }
    if ($resolvedIgnorePaths.Count -gt 0 -and
        (Test-UnderIgnoredPath -FullPath $f.FullName -IgnoredPaths $resolvedIgnorePaths)) { continue }
    if ($f.Extension -ieq '.md') { [void]$allFiles.Add($f) }
    if (-not $basenameIndex.ContainsKey($f.Name)) {
        $basenameIndex[$f.Name] = [System.Collections.Generic.List[System.IO.FileInfo]]::new()
    }
    $basenameIndex[$f.Name].Add($f)
}

#endregion

#region Per-file processing

$totalScanned    = 0
$totalModified   = 0
$countRewritten  = 0
$countSlashed    = 0
$countMoved      = 0
$countAncestor   = 0
$countHtmlAnchor = 0
$countBracketed  = 0
$brokenLinks     = [System.Collections.Generic.List[string]]::new()
$ambiguousLinks  = [System.Collections.Generic.List[string]]::new()

foreach ($file in $allFiles) {
    $totalScanned++
    $mdDir  = $file.DirectoryName
    $text   = [System.IO.File]::ReadAllText($file.FullName, $script:utf8NoBom)
    $fenced = Get-FencedLineNumbers -Text $text

    $replacements = [System.Collections.Generic.List[pscustomobject]]::new()

    foreach ($sp in $scanPatterns) {
        foreach ($m in [regex]::Matches($text, $sp.Pattern)) {
            $pathGroup = $m.Groups[$sp.Group]
            if ($pathGroup.Length -eq 0) { continue }

            $zeroLine = Get-MatchLineNumber -Text $text -Index $m.Index
            $lineNum  = $zeroLine + 1

            if ($fenced.Contains($zeroLine)) { continue }

            $rawPath   = $pathGroup.Value
            $spanGroup = if ($sp.PSObject.Properties['Span'] -and $sp.Span) { $m.Groups[$sp.Span] } else { $pathGroup }
            $result    = Get-RepairedPath -RawPath $rawPath -MdDir $mdDir -RootPath $resolvedRoot `
                             -BasenameIndex $basenameIndex -ResolveAmbiguous $ResolveAmbiguous `
                             -IgnoredPaths $resolvedIgnorePaths `
                             -MdBasenameNoExt ([System.IO.Path]::GetFileNameWithoutExtension($file.Name)) `
                             -IgnoreLinks $IgnoreLink

            switch ($result.Action) {
                'Broken' {
                    $rel = [System.IO.Path]::GetRelativePath($resolvedRoot, $file.FullName)
                    $brokenLinks.Add("  ${rel}:${lineNum}  $rawPath")
                    Write-Warning "Broken link — cannot resolve '$rawPath' at $($file.FullName):$lineNum"
                }
                'Ambiguous' {
                    $rel = [System.IO.Path]::GetRelativePath($resolvedRoot, $file.FullName)
                    $relCandidates = [System.Collections.Generic.List[string]]::new()
                    foreach ($c in $result.Candidates) {
                        [void]$relCandidates.Add([System.IO.Path]::GetRelativePath($resolvedRoot, $c.FullName))
                    }
                    $candidateList = $relCandidates -join ', '
                    $ambiguousLinks.Add("  ${rel}:${lineNum}  $rawPath  [candidates: $candidateList]")
                    Write-Warning "Ambiguous link '$rawPath' at $($file.FullName):$lineNum — $($result.Candidates.Count) candidates: $candidateList"
                }
                { $_ -in 'Skip-Remote', 'Skip-Anchor', 'Ignored' } { <# nothing to do #> }
                'Unchanged' {
                    # For ref defs: if the path content is already correct but the destination
                    # lacks <> wrapping around a spaced path, we still need to bracket it.
                    if ($sp.Desc -eq 'reference def') {
                        $wasBracketed = $spanGroup.Value.StartsWith('<')
                        $hasSpaces    = $rawPath.IndexOfAny($script:whitespaceChars) -ge 0
                        if (-not $wasBracketed -and $hasSpaces) {
                            $replacements.Add([pscustomobject]@{
                                Index   = $spanGroup.Index
                                Length  = $spanGroup.Length
                                OldPath = $spanGroup.Value
                                NewPath = "<$rawPath>"
                                Action  = 'BracketAdded'
                                LineNum = $lineNum
                                Kind    = $sp.Desc
                            })
                        }
                    }
                }
                default {
                    # For reference defs: preserve existing <> wrapping; add it when the new
                    # path contains whitespace.
                    $effectiveNew = $result.NewPath
                    if ($sp.Desc -eq 'reference def') {
                        $wasBracketed = $spanGroup.Value.StartsWith('<')
                        $needsBrackets = $wasBracketed -or
                                         $effectiveNew.IndexOfAny($script:whitespaceChars) -ge 0
                        if ($needsBrackets) { $effectiveNew = "<$effectiveNew>" }
                    }
                    $replacements.Add([pscustomobject]@{
                        Index   = $spanGroup.Index
                        Length  = $spanGroup.Length
                        OldPath = $spanGroup.Value
                        NewPath = $effectiveNew
                        Action  = $result.Action
                        LineNum = $lineNum
                        Kind    = $sp.Desc
                    })
                }
            }
        }
    }

    if ($replacements.Count -eq 0) { continue }

    # Deduplicate by path-group start index (safety net for overlapping patterns),
    # then sort descending so earlier spans remain valid after each edit.
    $seenIdx = [System.Collections.Generic.HashSet[int]]::new()
    $sorted  = $replacements | Sort-Object -Property Index -Descending
    $deduped = [System.Collections.Generic.List[pscustomobject]]::new()
    foreach ($r in $sorted) {
        if ($seenIdx.Add($r.Index)) { [void]$deduped.Add($r) }
    }

    $newText = $text
    foreach ($r in $deduped) {
        $newText = $newText.Remove($r.Index, $r.Length).Insert($r.Index, $r.NewPath)
        Write-Verbose "$($file.Name):$($r.LineNum) [$($r.Kind) / $($r.Action)] '$($r.OldPath)' -> '$($r.NewPath)'"
    }

    if ($newText -ceq $text) { continue }

    if ($PSCmdlet.ShouldProcess($file.FullName, 'Repair markdown links')) {
        [System.IO.File]::WriteAllText($file.FullName, $newText, $script:utf8NoBom)
        $totalModified++
        foreach ($r in $deduped) {
            switch ($r.Action) {
                { $_ -in 'MovedResolved', 'MovedResolved-Closest' } { $countMoved++ }
                'MovedRelative'                                      { $countAncestor++ }
                'Rewritten'                                          { $countRewritten++ }
                'SelfHtmlAnchor'                                     { $countHtmlAnchor++ }
                'BracketAdded'                                       { $countBracketed++ }
                default                                              { $countSlashed++ }
            }
        }
    }
}

#endregion

#region Summary

$brokenCount    = $brokenLinks.Count
$ambiguousCount = $ambiguousLinks.Count
Write-Host ''
Write-Host 'Repair-MarkdownLink summary' -ForegroundColor Cyan
Write-Host "  Files scanned : $totalScanned"
Write-Host "  Files modified: $totalModified"    -ForegroundColor $(if ($totalModified  -gt 0) { 'Green'  } else { 'Gray' })
Write-Host "  Re-rooted     : $countRewritten (root-relative -> file-relative)"   -ForegroundColor $(if ($countRewritten  -gt 0) { 'Green'  } else { 'Gray' })
Write-Host "  Moved         : $countMoved (basename matched elsewhere)"          -ForegroundColor $(if ($countMoved      -gt 0) { 'Green'  } else { 'Gray' })
Write-Host "  Ancestor walk : $countAncestor (stem matched at different ancestor level)" -ForegroundColor $(if ($countAncestor -gt 0) { 'Green'  } else { 'Gray' })
Write-Host "  HTML anchors  : $countHtmlAnchor (same-file .html#N -> #N)"        -ForegroundColor $(if ($countHtmlAnchor -gt 0) { 'Green'  } else { 'Gray' })
Write-Host "  Slashes only  : $countSlashed (separators normalized)"             -ForegroundColor $(if ($countSlashed    -gt 0) { 'Yellow' } else { 'Gray' })
Write-Host "  Ref bracketed : $countBracketed (added <> for spaced ref-def paths)"  -ForegroundColor $(if ($countBracketed  -gt 0) { 'Yellow' } else { 'Gray' })
Write-Host "  Ambiguous     : $ambiguousCount (multiple candidates — not modified)" -ForegroundColor $(if ($ambiguousCount -gt 0) { 'Yellow' } else { 'Gray' })
Write-Host "  Broken (warn) : $brokenCount (could not resolve)"                 -ForegroundColor $(if ($brokenCount   -gt 0) { 'Red'    } else { 'Gray' })
if ($ambiguousCount -gt 0) {
    foreach ($a in $ambiguousLinks) { Write-Host $a -ForegroundColor DarkYellow }
}
if ($brokenCount -gt 0) {
    foreach ($b in $brokenLinks) { Write-Host $b -ForegroundColor DarkYellow }
}

#endregion
