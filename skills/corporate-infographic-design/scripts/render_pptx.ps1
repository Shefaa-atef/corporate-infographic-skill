param(
    [Parameter(Mandatory = $true)][string]$Pptx,
    [Parameter(Mandatory = $true)][string]$OutDir,
    [int]$Width = 1600
)
# Hardened Windows PowerPoint COM slide renderer with guaranteed cleanup.
$ErrorActionPreference = 'Stop'
$wasRunning = Get-Process POWERPNT -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force $OutDir | Out-Null
$out = (Resolve-Path $OutDir).Path
$src = (Resolve-Path $Pptx).Path

$app = $null
$pres = $null
$count = 0
try {
    $app = New-Object -ComObject PowerPoint.Application
    # Open(FileName, ReadOnly=-1, Untitled=0, WithWindow=0)
    $pres = $app.Presentations.Open($src, -1, 0, 0)
    $h = [int]($Width * $pres.PageSetup.SlideHeight / $pres.PageSetup.SlideWidth)
    if ($pres.Slides.Count -eq 0) {
        throw "PowerPoint opened '$src' but found 0 slides."
    }
    $i = 1
    foreach ($s in $pres.Slides) {
        $s.Export((Join-Path $out ("slide{0:D2}.png" -f $i)), "PNG", $Width, $h)
        $i++
    }
    $count = $i - 1
    Write-Output "rendered $count slides to $out"
}
finally {
    if ($null -ne $pres) {
        try { $pres.Close() } catch {}
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($pres) | Out-Null
    }
    if ($null -ne $app) {
        if (-not $wasRunning) {
            try { $app.Quit() } catch {}
        }
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($app) | Out-Null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
if ($count -eq 0) { exit 1 }
