[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [ValidateSet("both", "ocr", "vision")]
    [string]$Mode = "both",

    [string]$Prompt = "Extract visible text accurately and explain the layout, charts, or errors.",
    [string]$Model = "qwen3.7-plus",
    [string]$Slides = "",
    [ValidateRange(1, 500)]
    [int]$MaxSlides = 30,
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
        "--model", $Model,
        "--max-slides", "$MaxSlides",
        "--output-format", $OutputFormat
    )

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
