$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$pngPath = Join-Path $root "assets\app.png"
$icoPath = Join-Path $root "assets\app.ico"

if (-not (Test-Path $pngPath)) {
    throw "Missing source PNG: $pngPath"
}

$src = [System.Drawing.Bitmap]::FromFile($pngPath)
try {
    # Crop or fit square center
    $dim = [Math]::Min($src.Width, $src.Height)
    $sx = [int](($src.Width - $dim) / 2)
    $sy = [int](($src.Height - $dim) / 2)

    $dibSizes = @(16, 24, 32, 48, 64)
    $frames = New-Object System.Collections.Generic.List[object]

    foreach ($sz in $dibSizes) {
        $bmp = New-Object System.Drawing.Bitmap($sz, $sz, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
        $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
        $g.Clear([System.Drawing.Color]::Transparent)

        # Rounded obsidian frame clip for clean Windows taskbar corners
        $path = New-Object System.Drawing.Drawing2D.GraphicsPath
        $rad = [Math]::Max(2.0, $sz * 0.18)
        $rect = New-Object System.Drawing.RectangleF(0, 0, $sz, $sz)
        $d = $rad * 2
        $path.AddArc($rect.X, $rect.Y, $d, $d, 180, 90)
        $path.AddArc($rect.Right - $d, $rect.Y, $d, $d, 270, 90)
        $path.AddArc($rect.Right - $d, $rect.Bottom - $d, $d, $d, 0, 90)
        $path.AddArc($rect.X, $rect.Bottom - $d, $d, $d, 90, 90)
        $path.CloseFigure()
        $g.SetClip($path)
        $g.DrawImage($src, (New-Object System.Drawing.Rectangle(0, 0, $sz, $sz)), $sx, $sy, $dim, $dim, [System.Drawing.GraphicsUnit]::Pixel)
        $g.ResetClip()
        $path.Dispose()
        $g.Dispose()

        # Encode as 32-bit BGRA DIB + 1bpp AND mask (compatible with .NET 4.8 Icon)
        $lock = $bmp.LockBits((New-Object System.Drawing.Rectangle(0, 0, $sz, $sz)), [System.Drawing.Imaging.ImageLockMode]::ReadOnly, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
        $stride = $sz * 4
        $pixels = New-Object byte[] ($stride * $sz)
        [System.Runtime.InteropServices.Marshal]::Copy($lock.Scan0, $pixels, 0, $pixels.Length)
        $bmp.UnlockBits($lock)
        $bmp.Dispose()

        $andRowBytes = [int]([Math]::Ceiling($sz / 32.0) * 4)
        $andMask = New-Object byte[] ($andRowBytes * $sz)
        $ms = New-Object System.IO.MemoryStream
        $bw = New-Object System.IO.BinaryWriter($ms)
        # BITMAPINFOHEADER (40 bytes)
        $bw.Write([int]40)
        $bw.Write([int]$sz)
        $bw.Write([int]($sz * 2))
        $bw.Write([int16]1)
        $bw.Write([int16]32)
        $bw.Write([int]0)
        $bw.Write([int]($pixels.Length + $andMask.Length))
        $bw.Write([int]0)
        $bw.Write([int]0)
        $bw.Write([int]0)
        $bw.Write([int]0)

        # Bottom-up BGRA rows
        for ($y = $sz - 1; $y -ge 0; $y--) {
            $bw.Write($pixels, $y * $stride, $stride)
        }
        $bw.Write($andMask)
        $bw.Flush()
        $frames.Add(@{ Size = $sz; Data = $ms.ToArray() })
        $ms.Dispose()
    }

    # Add 256x256 PNG frame for Windows 10/11 Explorer
    $bmp256 = New-Object System.Drawing.Bitmap(256, 256, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g256 = [System.Drawing.Graphics]::FromImage($bmp256)
    $g256.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
    $g256.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $path256 = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d256 = 256.0 * 0.36
    $path256.AddArc(0, 0, $d256, $d256, 180, 90)
    $path256.AddArc(256 - $d256, 0, $d256, $d256, 270, 90)
    $path256.AddArc(256 - $d256, 256 - $d256, $d256, $d256, 0, 90)
    $path256.AddArc(0, 256 - $d256, $d256, $d256, 90, 90)
    $path256.CloseFigure()
    $g256.SetClip($path256)
    $g256.DrawImage($src, (New-Object System.Drawing.Rectangle(0, 0, 256, 256)), $sx, $sy, $dim, $dim, [System.Drawing.GraphicsUnit]::Pixel)
    $g256.Dispose()
    $path256.Dispose()

    $msPng = New-Object System.IO.MemoryStream
    $bmp256.Save($msPng, [System.Drawing.Imaging.ImageFormat]::Png)
    $bmp256.Dispose()
    $frames.Add(@{ Size = 256; Data = $msPng.ToArray() })
    $msPng.Dispose()

    # Write ICO container
    $fs = New-Object System.IO.FileStream($icoPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
    $bwIco = New-Object System.IO.BinaryWriter($fs)
    $bwIco.Write([int16]0)
    $bwIco.Write([int16]1)
    $bwIco.Write([int16]$frames.Count)

    $offset = 6 + (16 * $frames.Count)
    foreach ($f in $frames) {
        $dimByte = if ($f.Size -eq 256) { [byte]0 } else { [byte]$f.Size }
        $bwIco.Write($dimByte)
        $bwIco.Write($dimByte)
        $bwIco.Write([byte]0)
        $bwIco.Write([byte]0)
        $bwIco.Write([int16]1)
        $bwIco.Write([int16]32)
        $bwIco.Write([int]$f.Data.Length)
        $bwIco.Write([int]$offset)
        $offset += $f.Data.Length
    }
    foreach ($f in $frames) {
        $bwIco.Write($f.Data)
    }
    $bwIco.Flush()
    $fs.Close()
}
finally {
    $src.Dispose()
}

# Verify .NET System.Drawing.Icon loads cleanly
$testIcon = New-Object System.Drawing.Icon($icoPath)
Write-Output ("ICO created: {0} ({1} bytes, Icon={2}x{3})" -f $icoPath, (Get-Item $icoPath).Length, $testIcon.Width, $testIcon.Height)
$testIcon.Dispose()
