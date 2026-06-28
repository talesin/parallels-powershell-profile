#!/usr/bin/env pwsh
#Requires -Version 7.0
<#
.SYNOPSIS
    Lint and format markdown files using the reference tool scripts.

.DESCRIPTION
    Wrapper around format_markdown.py from $env:REFERENCES\.tools\, which orchestrates:
      - lint_markdown.py           — lints against markdownlint rules with optional auto-fix
      - convert_reference_links.py — converts inline links/images to reference style (opt-in via -ReferenceLinks)
      - format_md_tables.py        — aligns and formats markdown tables
      - wrap_markdown.py           — re-flows paragraphs/lists/blockquotes to a target width (opt-in via -Wrap)
                                    or collapses them back to single long lines (opt-in via -Unwrap)
      - repair_markdown_links.py   — repairs broken and mis-rooted local links (opt-in via -RepairLinks)

    By default both lint and table-format run in report/preview mode (no files modified).
    Use -InPlace to write changes back. Use -Fix to enable auto-correction in the linter.

    When processing a directory, -InPlace is required (all Python tools mandate it for
    directory mode).

    When -Fix is specified without -InPlace on a single file, lint output goes to stdout
    as fixed content. The table formatter (and reference-link converter) read from the
    file path (not stdin), so they would process the unfixed original. In that case both
    steps are skipped and a warning is emitted. Use -Fix -InPlace together for the full
    fix-and-format workflow.

.PARAMETER Path
    File or directory to process.

.PARAMETER Fix
    Enable auto-fix in the linter (lint_markdown.py --fix).

.PARAMETER InPlace
    Write changes back to files for both tools (--inplace).

.PARAMETER Quiet
    Suppress tool output passthrough to the console (passes --quiet to each tool).

.PARAMETER SkipLint
    Skip the lint step entirely.

.PARAMETER ReferenceLinks
    Convert all inline links and images to reference-style. Runs before table formatting.
    Consolidates [id]: url definitions into a single block at the bottom of each file.
    Reuses existing reference definition IDs where URLs match.

.PARAMETER SkipTableFormat
    Skip the table format step entirely.

.PARAMETER RepairLinks
    Repair broken and mis-rooted local links. Requires -InPlace.
    When -Path is a file, only that file is scanned for broken links; the current
    working directory is used as the workspace root for resolution and moved-file
    detection. Config is picked up from .repair-markdown-link.json in the root
    directory if present.

.PARAMETER Wrap
    Re-flow plain paragraphs, bullet/ordered list items, and blockquotes so that
    every line fits within -WrapWidth columns. Runs after table formatting. Opt-in.
    Fenced code blocks, tables, headings, HTML comments, and link reference
    definitions are left untouched.

.PARAMETER WrapWidth
    Target line width for -Wrap (default: 100, range: 40-200).

.PARAMETER Unwrap
    Collapse already-wrapped paragraphs, bullet/ordered list items, and blockquotes back
    to single long lines (the inverse of -Wrap). Mutually exclusive with -Wrap.

.PARAMETER All
    Shorthand for -Fix -InPlace -ReferenceLinks -RepairLinks -Unwrap. Belongs to the
    'All' parameter set and cannot be combined with any of those switches (or -Wrap).

.PARAMETER Config
    Path to a lint config JSON file (--config).

.PARAMETER Disable
    Comma-separated rule IDs to disable in the linter (--disable).

.PARAMETER Enable
    Comma-separated rule IDs to enable in the linter (--enable).

.PARAMETER OutputFormat
    Lint output format: default, json, or github (--output-format).

.EXAMPLE
    .\Format-Markdown.ps1 .\README.md
    Lint and preview table formatting for README.md. No files modified.

.EXAMPLE
    .\Format-Markdown.ps1 .\README.md -Fix -InPlace
    Lint with auto-fix and format tables in-place.

.EXAMPLE
    .\Format-Markdown.ps1 .\docs\ -InPlace
    Process all markdown files in the docs directory in-place.

.EXAMPLE
    .\Format-Markdown.ps1 .\README.md -ReferenceLinks -InPlace
    Convert inline links to reference style and format tables in-place.

.EXAMPLE
    .\Format-Markdown.ps1 .\README.md -SkipTableFormat -OutputFormat github
    Lint only, output in GitHub Actions annotation format.

.EXAMPLE
    .\Format-Markdown.ps1 .\docs\ -RepairLinks -InPlace
    Repair broken links, lint, and format tables across the docs directory.

.EXAMPLE
    .\Format-Markdown.ps1 .\README.md -Wrap -InPlace
    Re-flow paragraphs and lists to the default width of 100 columns, in-place.

.EXAMPLE
    .\Format-Markdown.ps1 .\README.md -Wrap -WrapWidth 80 -InPlace
    Re-flow to 80 columns in-place.

.EXAMPLE
    .\Format-Markdown.ps1 .\README.md -Unwrap -InPlace
    Collapse all wrapped paragraphs and lists back to single long lines.

.EXAMPLE
    .\Format-Markdown.ps1 .\README.md -All
    Equivalent to -Fix -InPlace -ReferenceLinks -RepairLinks -Unwrap.

.EXAMPLE
    .\Format-Markdown.ps1 .\README.md -WhatIf
    Show what would be done without executing anything.
#>
[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Individual')]
[OutputType([void])]
param(
    [Parameter(Mandatory, Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string]$Path,

    [Parameter(ParameterSetName = 'Individual')]
    [switch]$Fix,

    [Parameter(ParameterSetName = 'Individual')]
    [switch]$InPlace,

    [switch]$Quiet,

    [switch]$SkipLint,

    [Parameter(ParameterSetName = 'Individual')]
    [switch]$ReferenceLinks,

    [switch]$SkipTableFormat,

    [Parameter(ParameterSetName = 'Individual')]
    [switch]$RepairLinks,

    [Parameter(ParameterSetName = 'Individual')]
    [switch]$Wrap,

    [Parameter(ParameterSetName = 'Individual')]
    [ValidateRange(40, 200)]
    [int]$WrapWidth = 100,

    [Parameter(ParameterSetName = 'Individual')]
    [switch]$Unwrap,

    [Parameter(ParameterSetName = 'All')]
    [switch]$All,

    [ValidateNotNullOrEmpty()]
    [string]$Config,

    [ValidateNotNullOrEmpty()]
    [string]$Disable,

    [ValidateNotNullOrEmpty()]
    [string]$Enable,

    [ValidateSet('default', 'json', 'github')]
    [string]$OutputFormat
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $false

#region Validation

# Note: synthesised flags do NOT appear in $PSBoundParameters — test variables, not ContainsKey().
if ($All) {
    $Fix = $InPlace = $ReferenceLinks = $RepairLinks = $Unwrap = $true
}

$resolvedPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
if (-not (Test-Path -LiteralPath $resolvedPath)) {
    $PSCmdlet.ThrowTerminatingError(
        [System.Management.Automation.ErrorRecord]::new(
            [System.IO.FileNotFoundException]::new("Path not found: $resolvedPath"),
            'PathNotFound',
            [System.Management.Automation.ErrorCategory]::ObjectNotFound,
            $resolvedPath
        )
    )
}

$isDirectory = (Get-Item -LiteralPath $resolvedPath).PSIsContainer

if ($isDirectory -and -not $InPlace) {
    $PSCmdlet.ThrowTerminatingError(
        [System.Management.Automation.ErrorRecord]::new(
            [System.ArgumentException]::new('Directory mode requires -InPlace. Both tools can only process directories by modifying files directly.'),
            'DirectoryRequiresInPlace',
            [System.Management.Automation.ErrorCategory]::InvalidArgument,
            $resolvedPath
        )
    )
}

if ($RepairLinks -and -not $InPlace) {
    $PSCmdlet.ThrowTerminatingError(
        [System.Management.Automation.ErrorRecord]::new(
            [System.ArgumentException]::new('-RepairLinks requires -InPlace. repair_markdown_links.py always modifies files directly.'),
            'RepairLinksRequiresInPlace',
            [System.Management.Automation.ErrorCategory]::InvalidArgument,
            $null
        )
    )
}

if ($Wrap -and $Unwrap) {
    $PSCmdlet.ThrowTerminatingError(
        [System.Management.Automation.ErrorRecord]::new(
            [System.ArgumentException]::new('-Wrap and -Unwrap are mutually exclusive.'),
            'WrapUnwrapMutuallyExclusive',
            [System.Management.Automation.ErrorCategory]::InvalidArgument,
            $null
        )
    )
}

if ($PSBoundParameters.ContainsKey('WrapWidth') -and -not $Wrap) {
    Write-Warning $(if ($Unwrap) {
        '-WrapWidth has no effect with -Unwrap; width is ignored when unwrapping.'
    } else {
        '-WrapWidth has no effect without -Wrap.'
    })
}

# Locate format_markdown.py
$toolsDir = $null
if ($env:REFERENCES) {
    $candidate = Join-Path $env:REFERENCES '.tools'
    if (Test-Path $candidate) { $toolsDir = $candidate }
}
if (-not $toolsDir) {
    $PSCmdlet.ThrowTerminatingError(
        [System.Management.Automation.ErrorRecord]::new(
            [System.IO.DirectoryNotFoundException]::new(
                "Cannot locate tools directory. Set `$env:REFERENCES to the agent reference guides root, or ensure '$candidate' exists."),
            'ToolsDirNotFound',
            [System.Management.Automation.ErrorCategory]::ObjectNotFound,
            $null
        )
    )
}

$fmScript = Join-Path $toolsDir 'format_markdown.py'
if (-not (Test-Path $fmScript)) {
    $PSCmdlet.ThrowTerminatingError(
        [System.Management.Automation.ErrorRecord]::new(
            [System.IO.FileNotFoundException]::new("Tool script not found: $fmScript"),
            'ToolScriptNotFound',
            [System.Management.Automation.ErrorCategory]::ObjectNotFound,
            $fmScript
        )
    )
}

if (-not (Get-Command python -ErrorAction SilentlyContinue)) {
    $PSCmdlet.ThrowTerminatingError(
        [System.Management.Automation.ErrorRecord]::new(
            [System.InvalidOperationException]::new('python is not available on PATH. Install Python 3 and ensure it is accessible.'),
            'PythonNotFound',
            [System.Management.Automation.ErrorCategory]::NotInstalled,
            $null
        )
    )
}

#endregion

#region Execution

$fmArgs = [System.Collections.Generic.List[string]]::new()
$fmArgs.Add($fmScript)
$fmArgs.Add($resolvedPath)

if ($Fix)            { $fmArgs.Add('--fix') }
if ($InPlace)        { $fmArgs.Add('--inplace') }
if ($Quiet)          { $fmArgs.Add('--quiet') }
if ($SkipLint)       { $fmArgs.Add('--skip-lint') }
if ($ReferenceLinks) { $fmArgs.Add('--reference-links') }
if ($SkipTableFormat){ $fmArgs.Add('--skip-table-format') }
if ($RepairLinks)    { $fmArgs.Add('--repair-links') }
if ($Wrap)           { $fmArgs.Add('--wrap'); $fmArgs.Add('--width'); $fmArgs.Add($WrapWidth.ToString()) }
if ($Unwrap)         { $fmArgs.Add('--unwrap') }
if ($Config)         { $fmArgs.Add('--config'); $fmArgs.Add($Config) }
if ($Disable)        { $fmArgs.Add('--disable'); $fmArgs.Add($Disable) }
if ($Enable)         { $fmArgs.Add('--enable'); $fmArgs.Add($Enable) }
if ($OutputFormat)   { $fmArgs.Add('--output-format'); $fmArgs.Add($OutputFormat) }

if ($VerbosePreference -ne 'SilentlyContinue') { $fmArgs.Add('--verbose') }

$exitCode = 0
$action = if ($WhatIfPreference) { 'format markdown (dry-run)' } else { 'format markdown' }

if ($PSCmdlet.ShouldProcess($resolvedPath, $action)) {
    $displayArgs = $fmArgs | ForEach-Object { if ($_ -match '\s') { "'$_'" } else { $_ } }
    Write-Verbose "Running: python $($displayArgs -join ' ')"
    & python @fmArgs 2>&1 | ForEach-Object {
        if ($_ -is [System.Management.Automation.ErrorRecord]) {
            Write-Warning $_.ToString()
        } else {
            Write-Information $_ -InformationAction Continue
        }
    }
    $exitCode = $LASTEXITCODE
} else {
    Write-Verbose 'Skipped by user.'
}

if ($exitCode -eq 1) {
    Write-Warning "Lint found issues in: $resolvedPath"
} elseif ($exitCode -gt 1) {
    $PSCmdlet.ThrowTerminatingError(
        [System.Management.Automation.ErrorRecord]::new(
            [System.Exception]::new("format_markdown.py failed with exit code $exitCode for: $resolvedPath"),
            'FormatMarkdownFailed',
            [System.Management.Automation.ErrorCategory]::OperationStopped,
            $resolvedPath
        )
    )
}

#endregion
