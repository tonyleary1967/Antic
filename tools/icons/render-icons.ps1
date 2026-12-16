# Renders the Antic "pie ant" icons (tools\icons\*.svg) to PNG files for the add-in and the web site.
# Each SVG is drawn at 512 px by headless Edge (transparent background), then scaled down with System.Drawing.
# The 16 px icon uses the simplified drawing (antic-ant-tile-small.svg). Run in this session: & tools\icons\render-icons.ps1
# Office caches icons by address, so if the drawing changes again, give the files new names (and the manifests).
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$here = $PSScriptRoot
$root = Split-Path (Split-Path $here)
$edge = 'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
$tmp = Join-Path $env:TEMP 'antic-icons'
New-Item -ItemType Directory -Force $tmp | Out-Null

function Render-Big([string]$svgName) {
    $svg = [IO.File]::ReadAllText((Join-Path $here $svgName))
    $svg = $svg.Replace('<svg ', '<svg width="512" height="512" ')
    $html = Join-Path $tmp ($svgName + '.html')
    [IO.File]::WriteAllText($html, "<!doctype html><html><body style=`"margin:0;background:transparent`">$svg</body></html>")
    $png = Join-Path $tmp ($svgName + '.png')
    if (Test-Path $png) { Remove-Item $png }
    $uri = ([Uri]$html).AbsoluteUri
    # Start-Process: Edge writes harmless messages to stderr, which would stop a script run with ErrorActionPreference Stop.
    Start-Process -FilePath $edge -Wait -WindowStyle Hidden -ArgumentList @('--headless=new', '--disable-gpu', '--hide-scrollbars',
        '--default-background-color=00000000', '--window-size=512,512', "`"--user-data-dir=$tmp\profile`"", "`"--screenshot=$png`"", $uri)
    for ($i = 0; $i -lt 50 -and -not (Test-Path $png); $i++) { Start-Sleep -Milliseconds 200 }
    if (-not (Test-Path $png)) { throw "Edge did not draw $svgName" }
    return $png
}

function Save-Scaled([string]$bigPng, [int]$size, [string]$out) {
    $src = [Drawing.Image]::FromFile($bigPng)
    try {
        $bmp = New-Object Drawing.Bitmap $size, $size, ([Drawing.Imaging.PixelFormat]::Format32bppArgb)
        $g = [Drawing.Graphics]::FromImage($bmp)
        $g.InterpolationMode = [Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $g.SmoothingMode = [Drawing.Drawing2D.SmoothingMode]::HighQuality
        $g.PixelOffsetMode = [Drawing.Drawing2D.PixelOffsetMode]::HighQuality
        $g.CompositingQuality = [Drawing.Drawing2D.CompositingQuality]::HighQuality
        $g.Clear([Drawing.Color]::Transparent)
        $g.DrawImage($src, (New-Object Drawing.Rectangle 0, 0, $size, $size))
        $g.Dispose()
        $bmp.Save($out, [Drawing.Imaging.ImageFormat]::Png)
        $bmp.Dispose()
        "  $out"
    } finally { $src.Dispose() }
}

$tile = Render-Big 'antic-ant-tile.svg'
$small = Render-Big 'antic-ant-tile-small.svg'
$addin = Join-Path $root 'addin\assets'
$site = Join-Path $root 'website\assets'
Save-Scaled $small 16 (Join-Path $addin 'antic-ant-16.png')
foreach ($s in 32, 64, 80, 128) { Save-Scaled $tile $s (Join-Path $addin "antic-ant-$s.png") }
Save-Scaled $tile 64 (Join-Path $site 'antic-ant-64.png')
Save-Scaled $tile 180 (Join-Path $site 'antic-ant-180.png')
Copy-Item (Join-Path $here 'antic-ant-tile.svg') (Join-Path $site 'antic-ant.svg') -Force
"  $(Join-Path $site 'antic-ant.svg')"
# Older manifests still point at antic-*.png (1.1/1.2) and icon-*.png (1.0): give them the ant too, so a fresh install
# from an old manifest shows the current icon. (Office's cache keeps the old picture for existing installs.)
foreach ($s in 16, 32, 64, 80, 128) {
    $from = Join-Path $addin "antic-ant-$s.png"
    Copy-Item $from (Join-Path $addin "antic-$s.png") -Force
    Copy-Item $from (Join-Path $addin "icon-$s.png") -Force
}
"  older names (antic-*.png, icon-*.png) refreshed"
