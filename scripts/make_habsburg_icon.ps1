$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$src1 = "C:\Users\bao.nguyenduong\AppData\Local\LeonardoAntigravity\3181af86985ec1021ab7\habsburg-gold-crest.png"
$src2 = "C:\Users\bao.nguyenduong\.gemini\config\plugins\codex-hub\assets\habsburg-gold-crest.png"
$srcPath = if (Test-Path $src1) { $src1 } elseif (Test-Path $src2) { $src2 } else { throw "Missing habsburg-gold-crest.png" }

$outPng = Join-Path $root "assets\app.png"
$outIco = Join-Path $root "assets\app.ico"

$orig = New-Object System.Drawing.Bitmap($srcPath)
$w = $orig.Width
$h = $orig.Height
$canvas = New-Object System.Drawing.Bitmap($w, $h, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
$gInit = [System.Drawing.Graphics]::FromImage($canvas)
$gInit.DrawImage($orig, 0, 0, $w, $h)
$gInit.Dispose()
$orig.Dispose()

# Surgically clear ONLY the old gold emblems clutched in left & right talons while preserving legs & claws
for ($y = 688; $y -lt [Math]::Min($h, 845); $y++) {
    for ($x = 140; $x -le 362; $x++) {
        $c = $canvas.GetPixel($x, $y)
        if ($c.A -eq 0) { continue }
        $isGold = ($c.R -gt 105 -and $c.G -gt 80 -and $c.B -lt 150)
        if ($y -ge 720 -or $isGold -or ($x -lt 236) -or ($y -ge 708 -and $x -lt 282)) {
            $canvas.SetPixel($x, $y, [System.Drawing.Color]::FromArgb(0, 0, 0, 0))
        }
    }
    for ($x = 640; $x -le 870; $x++) {
        $c = $canvas.GetPixel($x, $y)
        if ($c.A -eq 0) { continue }
        $isGold = ($c.R -gt 105 -and $c.G -gt 80 -and $c.B -lt 150)
        if ($y -ge 720 -or $isGold -or ($x -gt 758) -or ($y -ge 708 -and $x -gt 718)) {
            $canvas.SetPixel($x, $y, [System.Drawing.Color]::FromArgb(0, 0, 0, 0))
        }
    }
}

$g = [System.Drawing.Graphics]::FromImage($canvas)
$g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
$g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
$g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality

$goldBright = [System.Drawing.Color]::FromArgb(255, 236, 211, 158)
$goldMid    = [System.Drawing.Color]::FromArgb(255, 213, 180, 119)
$goldDeep   = [System.Drawing.Color]::FromArgb(255, 146, 114, 58)
$obsidian   = [System.Drawing.Color]::FromArgb(255, 24, 23, 27)
$clawDark   = [System.Drawing.Color]::FromArgb(255, 20, 19, 23)
$clawEdge   = [System.Drawing.Color]::FromArgb(255, 102, 98, 108)

$outlinePen = New-Object System.Drawing.Pen($obsidian, 5.5)
$outlinePen.LineJoin = [System.Drawing.Drawing2D.LineJoin]::Round
$outlinePen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
$outlinePen.EndCap = [System.Drawing.Drawing2D.LineCap]::Round

$innerHighlightPen = New-Object System.Drawing.Pen($goldBright, 2.5)
$innerHighlightPen.LineJoin = [System.Drawing.Drawing2D.LineJoin]::Round

function Pt([float]$px, [float]$py) {
    return (New-Object System.Drawing.PointF($px, $py))
}

# =========================================================================
# LEFT TALON: IMPERIAL GOLD COMBINATION ENGINEER WRENCH (cx=250, cy=746)
# =========================================================================
$stateL = $g.Save()
$g.TranslateTransform(256, 738)
$g.RotateTransform(-38)

$wrenchBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
    (Pt -105 -40), (Pt 105 40), $goldBright, $goldDeep
)
$cb = New-Object System.Drawing.Drawing2D.ColorBlend
$cb.Colors = @($goldBright, $goldMid, $goldBright, $goldDeep)
$cb.Positions = @(0.0, 0.35, 0.65, 1.0)
$wrenchBrush.InterpolationColors = $cb

$wrenchPath = New-Object System.Drawing.Drawing2D.GraphicsPath
$jawPts = [System.Drawing.PointF[]]@(
    (Pt -46 -15), (Pt -60 -34), (Pt -84 -36), (Pt -106 -24), (Pt -108 -14),
    (Pt -78 -14), (Pt -70 0), (Pt -78 14), (Pt -108 14), (Pt -106 24),
    (Pt -84 36), (Pt -60 34), (Pt -46 15), (Pt 52 13), (Pt 66 28),
    (Pt 90 28), (Pt 104 14), (Pt 104 -14), (Pt 90 -28), (Pt 66 -28), (Pt 52 -13)
)
$wrenchPath.AddClosedCurve($jawPts, 0.12)
$g.FillPath($wrenchBrush, $wrenchPath)
$g.DrawPath($outlinePen, $wrenchPath)

$holeBrush = New-Object System.Drawing.SolidBrush($obsidian)
$g.FillEllipse($holeBrush, 65, -13, 26, 26)
$g.DrawEllipse($innerHighlightPen, 65, -13, 26, 26)

$grooveBrush = New-Object System.Drawing.SolidBrush($goldDeep)
$g.FillRectangle($grooveBrush, -34, -5, 76, 10)
$g.DrawLine($innerHighlightPen, -32, -5, 40, -5)

$clawBrush = New-Object System.Drawing.SolidBrush($clawDark)
$clawRimPen = New-Object System.Drawing.Pen($clawEdge, 2.2)
for ($t = -1; $t -le 1; $t++) {
    $tx = $t * 14 - 4
    $toePath = New-Object System.Drawing.Drawing2D.GraphicsPath
    $toePath.AddEllipse($tx - 5, -19, 11, 26)
    $g.FillPath($clawBrush, $toePath)
    $g.DrawPath($clawRimPen, $toePath)
    $toePath.Dispose()
}

$wrenchPath.Dispose()
$wrenchBrush.Dispose()
$holeBrush.Dispose()
$grooveBrush.Dispose()
$g.Restore($stateL)

# =========================================================================
# RIGHT TALON: IMPERIAL GOLD ENGINEER SCREWDRIVER (cx=748, cy=746)
# =========================================================================
$stateR = $g.Save()
$g.TranslateTransform(744, 738)
$g.RotateTransform(38)

$sdShaftBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
    (Pt -105 -24), (Pt 105 24), $goldBright, $goldDeep
)
$cb2 = New-Object System.Drawing.Drawing2D.ColorBlend
$cb2.Colors = @($goldBright, $goldMid, $goldBright, $goldDeep)
$cb2.Positions = @(0.0, 0.4, 0.72, 1.0)
$sdShaftBrush.InterpolationColors = $cb2

$shaftPath = New-Object System.Drawing.Drawing2D.GraphicsPath
$shaftPts = [System.Drawing.PointF[]]@(
    (Pt -112 -13), (Pt -84 -15), (Pt -68 -7), (Pt 14 -7),
    (Pt 14 7), (Pt -68 7), (Pt -84 15), (Pt -112 13)
)
$shaftPath.AddPolygon($shaftPts)
$g.FillPath($sdShaftBrush, $shaftPath)
$g.DrawPath($outlinePen, $shaftPath)
$g.DrawLine($innerHighlightPen, -104, -3, 10, -3)

$collarRect = New-Object System.Drawing.RectangleF(8, -14, 16, 28)
$g.FillRectangle($sdShaftBrush, $collarRect)
$g.DrawRectangle($outlinePen, 8, -14, 16, 28)

$handlePath = New-Object System.Drawing.Drawing2D.GraphicsPath
$hPts = [System.Drawing.PointF[]]@(
    (Pt 22 -16), (Pt 34 -23), (Pt 86 -24), (Pt 104 -16), (Pt 108 0),
    (Pt 104 16), (Pt 86 24), (Pt 34 23), (Pt 22 16)
)
$handlePath.AddClosedCurve($hPts, 0.20)
$g.FillPath($sdShaftBrush, $handlePath)
$g.DrawPath($outlinePen, $handlePath)

$fluteBrush = New-Object System.Drawing.SolidBrush($obsidian)
$g.FillRectangle($fluteBrush, 36, -15, 52, 6)
$g.FillRectangle($fluteBrush, 36, -3, 56, 6)
$g.FillRectangle($fluteBrush, 36, 9, 52, 6)
$g.DrawLine($innerHighlightPen, 38, -17, 86, -17)

for ($t = -1; $t -le 1; $t++) {
    $tx = $t * 13 - 10
    $toePath = New-Object System.Drawing.Drawing2D.GraphicsPath
    $toePath.AddEllipse($tx - 5, -18, 11, 24)
    $g.FillPath($clawBrush, $toePath)
    $g.DrawPath($clawRimPen, $toePath)
    $toePath.Dispose()
}

$shaftPath.Dispose()
$handlePath.Dispose()
$sdShaftBrush.Dispose()
$fluteBrush.Dispose()
$g.Restore($stateR)

$clawBrush.Dispose()
$clawRimPen.Dispose()
$outlinePen.Dispose()
$innerHighlightPen.Dispose()
$g.Dispose()

# Crop & save crisp 512x512 assets\app.png
$minX = $w; $minY = $h; $maxX = 0; $maxY = 0
for ($y = 0; $y -lt $h; $y += 2) {
    for ($x = 0; $x -lt $w; $x += 2) {
        if ($canvas.GetPixel($x, $y).A -gt 15) {
            if ($x -lt $minX) { $minX = $x }
            if ($x -gt $maxX) { $maxX = $x }
            if ($y -lt $minY) { $minY = $y }
            if ($y -gt $maxY) { $maxY = $y }
        }
    }
}
$bw = $maxX - $minX + 1
$bh = $maxY - $minY + 1
$side = [Math]::Max($bw, $bh)
$finalSize = 512

$outBmp = New-Object System.Drawing.Bitmap($finalSize, $finalSize, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
$go = [System.Drawing.Graphics]::FromImage($outBmp)
$go.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
$go.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
$go.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
$go.Clear([System.Drawing.Color]::Transparent)

$scale = ($finalSize - 24) / [double]$side
$dw = [int]([Math]::Round($bw * $scale))
$dh = [int]([Math]::Round($bh * $scale))
$dx = [int](($finalSize - $dw) / 2)
$dy = [int](($finalSize - $dh) / 2)

$srcRect = New-Object System.Drawing.Rectangle($minX, $minY, $bw, $bh)
$dstRect = New-Object System.Drawing.Rectangle($dx, $dy, $dw, $dh)
$go.DrawImage($canvas, $dstRect, $srcRect, [System.Drawing.GraphicsUnit]::Pixel)
$go.Dispose()
$canvas.Dispose()

$outBmp.Save($outPng, [System.Drawing.Imaging.ImageFormat]::Png)
$outBmp.Dispose()

Write-Host "Saved Habsburg engineer crest PNG: $outPng"

$icoScript = Join-Path $root "scripts\png_to_ico.ps1"
& $icoScript -InputPng $outPng -OutputIco $outIco
Write-Host "Generated multi-size ICO: $outIco"
