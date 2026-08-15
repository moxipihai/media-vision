[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [Parameter(Mandatory = $true)]
    [string]$OutputDirectory,

    [ValidateRange(640, 4096)]
    [int]$Width = 1920
)

$ErrorActionPreference = "Stop"
$sourcePath = (Resolve-Path -LiteralPath $InputPath).Path
$destination = [System.IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Path $destination -Force | Out-Null

$powerPoint = $null
$presentation = $null
try {
    $powerPoint = New-Object -ComObject PowerPoint.Application
    # Disable VBA macros and suppress interactive alerts before opening untrusted presentations.
    # Office MsoAutomationSecurity: msoAutomationSecurityForceDisable = 3
    # PowerPoint PpAlertLevel: ppAlertsNone = 1
    $powerPoint.AutomationSecurity = 3
    $powerPoint.DisplayAlerts = 1
    $presentation = $powerPoint.Presentations.Open($sourcePath, $true, $true, $false)
    $slideWidth = [double]$presentation.PageSetup.SlideWidth
    $slideHeight = [double]$presentation.PageSetup.SlideHeight
    $height = [int][Math]::Round($Width * $slideHeight / $slideWidth)

    foreach ($slide in $presentation.Slides) {
        $fileName = "slide_{0:D3}.png" -f [int]$slide.SlideIndex
        $targetPath = Join-Path $destination $fileName
        $slide.Export($targetPath, "PNG", $Width, $height)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($slide)
    }
} finally {
    if ($presentation) {
        $presentation.Close()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($presentation)
    }
    if ($powerPoint) {
        $powerPoint.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($powerPoint)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

Get-ChildItem -LiteralPath $destination -Filter "slide_*.png" | Sort-Object Name | Select-Object -ExpandProperty FullName
