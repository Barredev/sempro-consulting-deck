param(
    [Parameter(Mandatory=$true)][string]$PptxPath,
    [Parameter(Mandatory=$true)][string]$OutDir,
    [int]$Width = 1920,
    [int]$Height = 1080
)

$ErrorActionPreference = "Stop"
$absPptx = (Resolve-Path -Path $PptxPath).Path
if (-not (Test-Path -Path $OutDir)) {
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
}
$absOut = (Resolve-Path -Path $OutDir).Path

# Clear previous slide PNGs to avoid stale files
Get-ChildItem -Path $absOut -Filter "slide_*.png" -ErrorAction SilentlyContinue | Remove-Item -Force

$ppApp = $null
$pres = $null
try {
    $ppApp = New-Object -ComObject PowerPoint.Application
    # Never set $ppApp.Visible = 0 (PowerPoint COM rejects hiding the window).
    # Instead open with ReadOnly=-1 (msoTrue), Untitled=0, WithWindow=0 (msoFalse).
    $pres = $ppApp.Presentations.Open($absPptx, -1, 0, 0)
    $count = $pres.Slides.Count
    for ($i = 1; $i -le $count; $i++) {
        $slide = $pres.Slides.Item($i)
        $outFile = Join-Path $absOut ("slide_{0:D2}.png" -f $i)
        $slide.Export($outFile, "PNG", $Width, $Height)
    }
    Write-Output "EXPORTED $count slides to $absOut"
}
finally {
    if ($pres -ne $null) {
        $pres.Close()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null
    }
    if ($ppApp -ne $null) {
        $ppApp.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppApp) | Out-Null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
