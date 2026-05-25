#Requires -Version 7.0
<#
.SYNOPSIS
    Lint and format markdown files via the format_markdown.py orchestrator.

.DESCRIPTION
    Thin PowerShell shim over format_markdown.py from $env:REFERENCES\.tools\.
    All orchestration logic (lint, reference-link conversion, table formatting,
    link repair) lives in Python; this wrapper maps PowerShell parameters to the
    Python CLI and delegates immediately.

    By default both lint and table-format run in report/preview mode (no files
    modified). Use -InPlace to write changes back. Use -Fix to enable
    auto-correction in the linter.

    Supported Python flags forwarded verbatim:
      --fix, --inplace, --quiet, --skip-lint, --reference-links,
      --skip-table-format, --repair-links, --config, --disable, --enable,
      --output-format, --dry-run, --verbose

.PARAMETER Path
    File or directory to process.

.PARAMETER Fix
    Enable auto-fix in the linter (--fix).

.PARAMETER InPlace
    Write changes back to files for all tools (--inplace).

.PARAMETER Quiet
    Suppress tool output passthrough to the console (--quiet).

.PARAMETER SkipLint
    Skip the lint step entirely (--skip-lint).

.PARAMETER ReferenceLinks
    Convert inline links and images to reference style (--reference-links).

.PARAMETER SkipTableFormat
    Skip the table format step entirely (--skip-table-format).

.PARAMETER RepairLinks
    Repair broken/mis-rooted local links before linting (--repair-links).
    Requires -InPlace.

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
    .\Format-Markdown.ps1 .\README.md -WhatIf -Verbose
    Dry-run: print each step's command without executing anything.
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory, Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string]$Path,

    [switch]$Fix,

    [switch]$InPlace,

    [switch]$Quiet,

    [switch]$SkipLint,

    [switch]$ReferenceLinks,

    [switch]$SkipTableFormat,

    [switch]$RepairLinks,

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

# Resolve path without requiring it to exist — Python emits the canonical error.
$resolvedPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)

# Locate format_markdown.py
$toolsDir = $null
if ($env:REFERENCES) {
    $candidate = Join-Path $env:REFERENCES '.tools'
    if (Test-Path -LiteralPath $candidate) { $toolsDir = $candidate }
}
if (-not $toolsDir) {
    $fallback = Join-Path $env:USERPROFILE 'Repositories\_agent_reference_guides\.tools'
    if (Test-Path -LiteralPath $fallback) { $toolsDir = $fallback }
    else {
        throw "Cannot locate tools directory. Set `$env:REFERENCES to the agent reference guides root, or ensure '$fallback' exists."
    }
}

$script = Join-Path $toolsDir 'format_markdown.py'
if (-not (Test-Path -LiteralPath $script)) {
    throw "format_markdown.py not found at: $script"
}

if (-not (Get-Command python -ErrorAction SilentlyContinue)) {
    throw "python is not available on PATH. Install Python 3 and ensure it is accessible."
}

# Build argument list
$argList = [System.Collections.Generic.List[string]]::new()
$argList.Add($script)
$argList.Add($resolvedPath)

if ($Fix)            { $argList.Add('--fix') }
if ($InPlace)        { $argList.Add('--inplace') }
if ($Quiet)          { $argList.Add('--quiet') }
if ($SkipLint)       { $argList.Add('--skip-lint') }
if ($ReferenceLinks) { $argList.Add('--reference-links') }
if ($SkipTableFormat){ $argList.Add('--skip-table-format') }
if ($RepairLinks)    { $argList.Add('--repair-links') }
if ($Config)         { $argList.Add('--config');        $argList.Add($Config) }
if ($Disable)        { $argList.Add('--disable');       $argList.Add($Disable) }
if ($Enable)         { $argList.Add('--enable');        $argList.Add($Enable) }
if ($OutputFormat)   { $argList.Add('--output-format'); $argList.Add($OutputFormat) }

# -WhatIf → --dry-run (Python handles the dry-run reporting)
if ($WhatIfPreference -or -not $PSCmdlet.ShouldProcess($resolvedPath, 'format markdown')) {
    $argList.Add('--dry-run')
}

if ($VerbosePreference -ne 'SilentlyContinue') { $argList.Add('--verbose') }

& python @argList
exit $LASTEXITCODE
