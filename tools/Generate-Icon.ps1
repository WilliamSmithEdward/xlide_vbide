<#
.SYNOPSIS
    Builds xlide's icon: the one xlide.exe, the add-in's windows and the installer show.

.DESCRIPTION
    The icon is a flat #5865F2 square with "XL" above "IDE" in white regular Segoe UI. The
    lettering is drawn at every size rather than scaled from one picture: Windows picks a different
    size depending on where it draws the icon -- 16 pixels in a file list, 32 on the desktop,
    256 in the preview pane.

    -Source still scales a picture instead, for an icon made from a logo.

    The result is committed. This runs when the mark changes, not as part of a build, which is why
    the icon is in source control and this script is not wired into anything.

.EXAMPLE
    tools\Generate-Icon.ps1
    Draws the XL IDE mark into assets\xlide.ico.

.EXAMPLE
    tools\Generate-Icon.ps1 -Source assets\images\extension_logo.png
    Scales a picture into the icon instead.
#>
[CmdletBinding()]
param(
    [string] $Source,
    [string] $Destination
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
if (-not $Destination) { $Destination = Join-Path $repoRoot 'assets\xlide.ico' }
if ($Source -and -not [System.IO.Path]::IsPathRooted($Source)) { $Source = Join-Path $repoRoot $Source }
if ($Source -and -not (Test-Path $Source)) { throw "No picture at $Source." }

Add-Type -AssemblyName System.Drawing

$markBlue = [System.Drawing.Color]::FromArgb(255, 88, 101, 242)

function Write-Mark([System.Drawing.Graphics] $graphics, [int] $size) {
    $graphics.Clear($markBlue)
    $graphics.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::Half
    $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $graphics.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $white = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
    $format = New-Object System.Drawing.StringFormat
    try {
        $format.Alignment = [System.Drawing.StringAlignment]::Center
        $format.LineAlignment = [System.Drawing.StringAlignment]::Center
        $scale = $size / 256.0
        if ($size -le 20) {
            # Tiny icons need more of their square for lettering to survive at one-to-one size.
            $fontPixels = $size * 0.58
            $xlBounds = New-Object System.Drawing.RectangleF(0, ($size * 0.05), $size, ($size * 0.45))
            $ideBounds = New-Object System.Drawing.RectangleF(0, ($size * 0.50), $size, ($size * 0.45))
        } else {
            $fontPixels = 112 * $scale
            $xlBounds = New-Object System.Drawing.RectangleF(0, (34 * $scale), $size, (104 * $scale))
            $ideBounds = New-Object System.Drawing.RectangleF(0, (118 * $scale), $size, (104 * $scale))
        }
        $xlFont = New-Object System.Drawing.Font('Segoe UI', $fontPixels, [System.Drawing.FontStyle]::Regular, [System.Drawing.GraphicsUnit]::Pixel)
        $ideFont = New-Object System.Drawing.Font('Segoe UI', $fontPixels, [System.Drawing.FontStyle]::Regular, [System.Drawing.GraphicsUnit]::Pixel)
        try {
            $graphics.DrawString('XL', $xlFont, $white, $xlBounds, $format)
            $graphics.DrawString('IDE', $ideFont, $white, $ideBounds, $format)
        } finally {
            $ideFont.Dispose()
            $xlFont.Dispose()
        }
    } finally {
        $format.Dispose()
        $white.Dispose()
    }
}

# 256 is stored last on purpose: Windows reads the directory in order and some shells stop at the
# first entry large enough, so the small, hand-tuned sizes want to come first.
$sizes = @(16, 20, 24, 32, 40, 48, 64, 96, 128, 256)

$logo = if ($Source) { [System.Drawing.Image]::FromFile($Source) } else { $null }
try {
    $images = @()
    foreach ($size in $sizes) {
        $bitmap = New-Object System.Drawing.Bitmap($size, $size, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
        $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
        try {
            if ($logo) {
                $graphics.CompositingMode = [System.Drawing.Drawing2D.CompositingMode]::SourceCopy
                $graphics.CompositingQuality = [System.Drawing.Drawing2D.CompositingQuality]::HighQuality
                $graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
                $graphics.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
                $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
                $graphics.DrawImage($logo, (New-Object System.Drawing.Rectangle(0, 0, $size, $size)))
            } else {
                Write-Mark $graphics $size
            }
        } finally {
            $graphics.Dispose()
        }

        $buffer = New-Object System.IO.MemoryStream
        $bitmap.Save($buffer, [System.Drawing.Imaging.ImageFormat]::Png)
        $bitmap.Dispose()
        $images += , @{ Size = $size; Bytes = $buffer.ToArray() }
        $buffer.Dispose()
    }
} finally {
    if ($logo) { $logo.Dispose() }
}

# An .ico is a six-byte header, then a sixteen-byte directory entry per image, then the images. Each
# entry here holds a PNG rather than a bitmap, which every Windows since Vista reads and which keeps
# the 256-pixel entry from costing 256 KB.
$output = New-Object System.IO.MemoryStream
$writer = New-Object System.IO.BinaryWriter($output)
try {
    $writer.Write([UInt16] 0)                 # reserved
    $writer.Write([UInt16] 1)                 # 1 = icon
    $writer.Write([UInt16] $images.Count)

    $offset = 6 + (16 * $images.Count)
    foreach ($image in $images) {
        # 256 is written as 0: the field is one byte and 256 does not fit.
        $dimension = if ($image.Size -ge 256) { 0 } else { $image.Size }
        $writer.Write([Byte] $dimension)      # width
        $writer.Write([Byte] $dimension)      # height
        $writer.Write([Byte] 0)               # palette size, 0 for truecolour
        $writer.Write([Byte] 0)               # reserved
        $writer.Write([UInt16] 1)             # colour planes
        $writer.Write([UInt16] 32)            # bits per pixel
        $writer.Write([UInt32] $image.Bytes.Length)
        $writer.Write([UInt32] $offset)
        $offset += $image.Bytes.Length
    }

    foreach ($image in $images) { $writer.Write($image.Bytes) }
    $writer.Flush()

    [System.IO.File]::WriteAllBytes($Destination, $output.ToArray())
} finally {
    $writer.Dispose()
    $output.Dispose()
}

$sizeList = ($images | ForEach-Object { $_.Size }) -join ', '
Write-Host ("Wrote {0} ({1:N1} KB, sizes {2})" -f $Destination, ((Get-Item $Destination).Length / 1KB), $sizeList)
