# probe-images: how Excel stores and exports pictures (default options:
# compress on save, 220 ppi default resolution).
#
# Measures (docs/MEASUREMENTS.md, "Imagens"):
# - photo.jpg (2400x1200, quality 92) shown 1", 2" and 4" wide: the ppi in
#   the xlsx (compression on save) and in the PDF, and the JPEG re-encoding
# - photo.png (same picture, PNG) at 2": the filter Excel picks for it
# - flat.png (two flat colours, 600x300) at 2": Flate or DCT?
# - alpha.png (600x300, half transparent) at 2": the soft mask

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$scratch = New-ScratchDir
try {
    $photo = New-PhotoBitmap 2400 1200
    Save-Jpeg $photo "$scratch\photo.jpg" 92
    $photo.Save("$scratch\photo.png", [Drawing.Imaging.ImageFormat]::Png)
    $photo.Dispose()

    $flat = New-Object Drawing.Bitmap 600, 300
    $g = [Drawing.Graphics]::FromImage($flat)
    $g.Clear([Drawing.Color]::FromArgb(68, 114, 196))
    $g.FillRectangle([Drawing.Brushes]::Orange, 300, 0, 300, 300)
    $g.Dispose()
    $flat.Save("$scratch\flat.png", [Drawing.Imaging.ImageFormat]::Png)
    $flat.Dispose()

    $alpha = New-Object Drawing.Bitmap 600, 300, ([Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [Drawing.Graphics]::FromImage($alpha)
    $g.Clear([Drawing.Color]::FromArgb(128, 200, 30, 30))
    $g.FillEllipse([Drawing.Brushes]::DarkGreen, 150, 50, 300, 200)
    $g.Dispose()
    $alpha.Save("$scratch\alpha.png", [Drawing.Imaging.ImageFormat]::Png)
    $alpha.Dispose()

    Use-Excel {
        param($xl)
        $wb = $xl.Workbooks.Add()
        $ws = $wb.Worksheets.Item(1)
        $top = 20
        # (file, width in points); height keeps the 2:1 aspect.
        $pictures = @(
            @('photo.jpg', 72), @('photo.jpg', 144), @('photo.jpg', 288),
            @('photo.png', 144), @('flat.png', 144), @('alpha.png', 144)
        )
        foreach ($p in $pictures) {
            $w = $p[1]
            # LinkToFile = false, SaveWithDocument = true
            $shape = $ws.Shapes.AddPicture("$scratch\$($p[0])", 0, -1, 20, $top, $w, $w / 2)
            $shape.Name = "$($p[0]) @ $w pt"
            $ws.Cells(1, 1).Value2 = 'probe-images'
            $top += $w / 2 + 12
        }
        Save-Workbook $wb $PSScriptRoot
    }
} finally {
    Remove-Item -Recurse -Force $scratch -ErrorAction SilentlyContinue
}
