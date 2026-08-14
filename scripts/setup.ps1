[CmdletBinding()]
param(
    [string]$Python = "python",
    [switch]$Force
)

$ErrorActionPreference = "Stop"
$skillRoot = Split-Path -Parent $PSScriptRoot
$runtimeDir = Join-Path $skillRoot ".runtime"
$rapidOcrDir = Join-Path $runtimeDir "rapidocr"
$requirements = Join-Path $PSScriptRoot "requirements.txt"

if ((Test-Path -LiteralPath $rapidOcrDir) -and -not $Force) {
    Write-Output "Media Vision OCR runtime is already installed: $runtimeDir"
    exit 0
}

if (-not (Get-Command $Python -ErrorAction SilentlyContinue)) {
    throw "Python was not found. Install Python 3.10+ or pass -Python with its executable path."
}

New-Item -ItemType Directory -Path $runtimeDir -Force | Out-Null
& $Python -m pip install --disable-pip-version-check --upgrade --target $runtimeDir -r $requirements
if ($LASTEXITCODE -ne 0) {
    throw "OCR runtime installation failed with exit code $LASTEXITCODE."
}

# Files downloaded by pip can retain restrictive temporary-directory ACLs on Windows.
# Re-enable inheritance so the runtime follows the skill directory's access rules.
$icacls = Get-Command "icacls.exe" -ErrorAction SilentlyContinue
if ($icacls) {
    & $icacls.Source $runtimeDir /inheritance:e /T /C /Q | Out-Null
}

Write-Output "Media Vision OCR runtime installed: $runtimeDir"
