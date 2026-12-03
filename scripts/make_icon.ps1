$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$pngPath = Join-Path $root "assets\app.png"

$sz = 512
$bmp = New-Object System.Drawing.Bitmap($sz, $sz, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
$g.Clear([System.Drawing.Color]::Transparent)

function New-RoundedRectPath([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $p = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = $r * 2.0
    $p.AddArc($x, $y, $d, $d, 180, 90)
    $p.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
    $p.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90)
    $p.AddArc($x, $y + $h - $d, $d, $d, 90, 90)
    $p.CloseFigure()
    return $p
}

# 1. Obsidian Black Base Plate with subtle radial sheen & machined gold-tinted border
$bgPath = New-RoundedRectPath 14 14 484 484 96
$bgBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
    (New-Object System.Drawing.PointF(14, 14)),
    (New-Object System.Drawing.PointF(498, 498)),
    [System.Drawing.Color]::FromArgb(255, 22, 22, 27),
    [System.Drawing.Color]::FromArgb(255, 8, 8, 10)
)
$g.FillPath($bgBrush, $bgPath)
$borderPen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(255, 68, 60, 32), 10)
$g.DrawPath($borderPen, $bgPath)

$innerPath = New-RoundedRectPath 32 32 448 448 80
$innerPen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(70, 245, 197, 24), 2.5)
$g.DrawPath($innerPen, $innerPath)

# Colors
$goldMain = [System.Drawing.Color]::FromArgb(255, 245, 197, 24)
$goldBright = [System.Drawing.Color]::FromArgb(255, 255, 220, 74)
$goldDeep = [System.Drawing.Color]::FromArgb(255, 212, 160, 14)
$cutoutColor = [System.Drawing.Color]::FromArgb(255, 11, 11, 14)

$goldGrad = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
    (New-Object System.Drawing.PointF(90, 80)),
    (New-Object System.Drawing.PointF(400, 430)),
    $goldBright,
    $goldDeep
)

# 2. Bold Geometric Signal-Yellow "L" (left & bottom anchor)
$lPath = New-Object System.Drawing.Drawing2D.GraphicsPath
$ptsL = @(
    (New-Object System.Drawing.PointF(108, 96)),
    (New-Object System.Drawing.PointF(184, 96)),
    (New-Object System.Drawing.PointF(184, 336)),
    (New-Object System.Drawing.PointF(380, 336)),
    (New-Object System.Drawing.PointF(380, 412)),
    (New-Object System.Drawing.PointF(108, 412))
)
$lPath.AddPolygon($ptsL)
$g.FillPath($goldGrad, $lPath)

# 3. Crossed Wrench & Screwdriver nested cleanly in the L's upper-right quadrant (center ~ 305, 208)
$cx = 305.0
$cy = 205.0

# 3a. Wrench (-45 deg: bottom-left to top-right)
$stateW = $g.Save()
$g.TranslateTransform($cx, $cy)
$g.RotateTransform(-45)

# Dark cutout halo around wrench so it separates crisply from overlapping elements
$haloPen = New-Object System.Drawing.Pen($cutoutColor, 18)
$haloPen.LineJoin = [System.Drawing.Drawing2D.LineJoin]::Round
$shaftRect = New-Object System.Drawing.RectangleF(-115, -15, 196, 30)
$g.FillRectangle((New-Object System.Drawing.SolidBrush($cutoutColor)), -124, -23, 214, 46)

# Wrench shaft + tail end
$wrenchBrush = New-Object System.Drawing.SolidBrush($goldBright)
$g.FillEllipse($wrenchBrush, -130, -20, 40, 40)
$g.FillRectangle($wrenchBrush, -110, -14, 190, 28)

# Wrench open-jaw head on right (+80..+140)
$headPath = New-Object System.Drawing.Drawing2D.GraphicsPath
$headPath.AddEllipse(56, -42, 86, 84)
$g.FillPath($wrenchBrush, $headPath)

# Cutout hex/slot jaw opening
$jawCut = New-Object System.Drawing.Drawing2D.GraphicsPath
$jawPts = @(
    (New-Object System.Drawing.PointF(94, -18)),
    (New-Object System.Drawing.PointF(152, -22)),
    (New-Object System.Drawing.PointF(152, 22)),
    (New-Object System.Drawing.PointF(94, 18)),
    (New-Object System.Drawing.PointF(80, 0))
)
$jawCut.AddPolygon($jawPts)
$g.FillPath((New-Object System.Drawing.SolidBrush($cutoutColor)), $jawCut)

# Tail ring cutout
$g.FillEllipse((New-Object System.Drawing.SolidBrush($cutoutColor)), -118, -8, 16, 16)
$g.Restore($stateW)

# 3b. Screwdriver (+45 deg: top-left handle to bottom-right blade)
$stateS = $g.Save()
$g.TranslateTransform($cx, $cy)
$g.RotateTransform(45)

# Cutout halo around screwdriver so crossing over wrench reads cleanly
$g.FillRectangle((New-Object System.Drawing.SolidBrush($cutoutColor)), -132, -30, 126, 60)
$g.FillRectangle((New-Object System.Drawing.SolidBrush($cutoutColor)), -12, -16, 148, 32)

# Handle (-122 to -16)
$handlePath = New-RoundedRectPath -124 -22 108 44 16
$g.FillPath((New-Object System.Drawing.SolidBrush($goldMain)), $handlePath)
# Handle bolster collar
$g.FillRectangle((New-Object System.Drawing.SolidBrush($goldDeep)), -24, -24, 16, 48)
# Handle grip flutes
$fluteBrush = New-Object System.Drawing.SolidBrush($cutoutColor)
$g.FillRectangle($fluteBrush, -106, -9, 64, 6)
$g.FillRectangle($fluteBrush, -106, 3, 64, 6)

# Steel-gold shank & flathead tip (-8 to +132)
$shankBrush = New-Object System.Drawing.SolidBrush($goldBright)
$g.FillRectangle($shankBrush, -8, -8, 114, 16)
$tipPath = New-Object System.Drawing.Drawing2D.GraphicsPath
$tipPts = @(
    (New-Object System.Drawing.PointF(104, -8)),
    (New-Object System.Drawing.PointF(134, -14)),
    (New-Object System.Drawing.PointF(138, -10)),
    (New-Object System.Drawing.PointF(138, 10)),
    (New-Object System.Drawing.PointF(134, 14)),
    (New-Object System.Drawing.PointF(104, 8))
)
$tipPath.AddPolygon($tipPts)
$g.FillPath($shankBrush, $tipPath)
$g.Restore($stateS)

$g.Dispose()
$bmp.Save($pngPath, [System.Drawing.Imaging.ImageFormat]::Png)
$bmp.Dispose()
Write-Output ("PNG generated: " + $pngPath)
