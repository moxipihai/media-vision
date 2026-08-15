[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [ValidateSet("both", "ocr", "vision")]
    [string]$Mode = "both",

    [string]$Prompt = "Extract visible text accurately and explain the layout, charts, or errors.",
    [string]$Model = "",
    [string]$Slides = "",
    [ValidateRange(1, 500)]
    [int]$MaxSlides = 30,
    [ValidateRange(1, 100)]
    [int]$BatchSize = 8,
    [ValidateRange(1, 100000000)]
    [int]$MaxRequestBytes = 20000000,
    [ValidateRange(1, 3600)]
    [int]$Timeout = 240,
    [ValidateRange(1, 65536)]
    [int]$MaxTokens = 4096,
    [ValidateRange(0, 10)]
    [int]$Retries = 2,
    [ValidateSet("markdown", "json")]
    [string]$OutputFormat = "markdown",
    [string]$Output = "",
    [switch]$IncludeSourcePath,
    [string]$Python = "python"
)

$ErrorActionPreference = "Stop"
$skillRoot = Split-Path -Parent $PSScriptRoot
$runtimeDir = Join-Path $skillRoot ".runtime"
$entryPoint = Join-Path $PSScriptRoot "media_vision.py"

if (-not (Test-Path -LiteralPath (Join-Path $runtimeDir "rapidocr"))) {
    throw "OCR runtime is not installed. Run: powershell -NoProfile -ExecutionPolicy Bypass -File `"$PSScriptRoot\setup.ps1`""
}

$pythonCommand = Get-Command $Python -ErrorAction SilentlyContinue
if (-not $pythonCommand) {
    throw "Python was not found."
}

$previousPythonPath = $env:PYTHONPATH
try {
    if ($previousPythonPath) {
        $env:PYTHONPATH = "$runtimeDir;$previousPythonPath"
    } else {
        $env:PYTHONPATH = $runtimeDir
    }
    $env:PYTHONUTF8 = "1"

    $mediaArgs = @(
        $entryPoint,
        $InputPath,
        "--mode", $Mode,
        "--prompt", $Prompt,
        "--max-slides", "$MaxSlides",
        "--batch-size", "$BatchSize",
        "--max-request-bytes", "$MaxRequestBytes",
        "--timeout", "$Timeout",
        "--max-tokens", "$MaxTokens",
        "--retries", "$Retries",
        "--output-format", $OutputFormat
    )

    if ($Model) {
        $mediaArgs += @("--model", $Model)
    }
    if ($Slides) {
        $mediaArgs += @("--slides", $Slides)
    }
    if ($Output) {
        $mediaArgs += @("--output", $Output)
    }
    if ($IncludeSourcePath) {
        $mediaArgs += "--include-source-path"
    }

    & $pythonCommand.Source @mediaArgs
    if ($LASTEXITCODE -ne 0) {
        throw "Media Vision exited with code $LASTEXITCODE."
    }
} finally {
    $env:PYTHONPATH = $previousPythonPath
}
