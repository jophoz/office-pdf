# probe-backgrounds: slide backgrounds (P5), no text. Theme fonts Calibri.
# The master's background is a light grey and it holds a small band (a
# master shape), so the inheritance and "hide background graphics" show.
#
# Slides, in order:
# 1. Follows the master: grey.
# 2. Follows its layout ("Title Only", given its own pale green).
# 3. Its own solid colour.
# 4. Its own solid colour at 50 % transparency.
# 5. A three-stop gradient at 45°.
# 6. A picture stretched over the slide.
# 7. A picture tiled (the object model's "texture").
# 8. A 50 % pattern in two colours.
# 9. The theme's background style 9 (a bgRef into bgFillStyleLst).
# 10. Its own solid colour with the master's graphics hidden.
# 11. The tile again, saved at 192 dpi, scaled 150 %, centred, moved 10 pt
#     right and mirrored (the XML sets the tile's attributes), with a
#     rectangle at an odd position that shows the plain tile.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Get-Bgr([int]$Rgb) {
    (($Rgb -band 0xFF) -shl 16) -bor ($Rgb -band 0xFF00) -bor (($Rgb -shr 16) -band 0xFF)
}

$scratch = New-ScratchDir
try {
    $photo = New-PhotoBitmap 1600 1000
    Save-Jpeg $photo "$scratch\photo.jpg" 92
    $photo.Dispose()
    # A 64 x 48 px tile with a dark corner mark, saved at 96 dpi.
    Add-Type -AssemblyName System.Drawing
    $tile = New-Object Drawing.Bitmap 64, 48
    $tile.SetResolution(96, 96)
    $g = [Drawing.Graphics]::FromImage($tile)
    $g.Clear([Drawing.Color]::FromArgb(255, 250, 230, 200))
    $g.FillRectangle([Drawing.Brushes]::DarkRed, 0, 0, 16, 12)
    $g.FillEllipse([Drawing.Brushes]::SteelBlue, 30, 20, 24, 20)
    $g.Dispose()
    $tile.Save("$scratch\tile.png", [Drawing.Imaging.ImageFormat]::Png)
    $tile.SetResolution(192, 192)
    $tile.Save("$scratch\tile192.png", [Drawing.Imaging.ImageFormat]::Png)
    $tile.Dispose()

    Use-PowerPoint {
        param($pp)
        $pres = $pp.Presentations.Add(0)
        $master = $pres.SlideMaster
        $fonts = $master.Theme.ThemeFontScheme
        $fonts.MajorFont.Item(1).Name = 'Calibri'
        $fonts.MinorFont.Item(1).Name = 'Calibri'
        $master.Background.Fill.Solid()
        $master.Background.Fill.ForeColor.RGB = Get-Bgr 0xE8E8E8
        $band = $master.Shapes.AddShape(1, 0, 500, 960, 40)
        $band.Fill.ForeColor.RGB = Get-Bgr 0x404080
        $band.Line.Visible = 0
        $layouts = $master.CustomLayouts
        $blank = $layouts.Item(7)
        $titleOnly = $layouts.Item(6)
        $titleOnly.FollowMasterBackground = 0
        $titleOnly.Background.Fill.Solid()
        $titleOnly.Background.Fill.ForeColor.RGB = Get-Bgr 0xD8F0D8

        function New-Slide($layout) {
            $s = $pres.Slides.AddSlide($pres.Slides.Count + 1, $layout)
            # No placeholders: only the background and the master's band.
            while ($s.Shapes.Count -gt 0) { $s.Shapes.Item(1).Delete() }
            $s
        }
        function Own($slide) {
            $slide.FollowMasterBackground = 0
            $slide.Background.Fill
        }

        $null = New-Slide $blank                       # 1
        $null = New-Slide $titleOnly                   # 2
        $f = Own (New-Slide $blank)                    # 3
        $f.Solid()
        $f.ForeColor.RGB = Get-Bgr 0xFFE0A0
        $f = Own (New-Slide $blank)                    # 4
        $f.Solid()
        $f.ForeColor.RGB = Get-Bgr 0x2060C0
        $f.Transparency = 0.5
        $f = Own (New-Slide $blank)                    # 5
        $f.TwoColorGradient(1, 1)
        $f.ForeColor.RGB = Get-Bgr 0xF0F0FF
        $f.BackColor.RGB = Get-Bgr 0x203070
        $f.GradientStops.Insert((Get-Bgr 0xE07030), 0.5)
        $f.GradientAngle = 45
        $f = Own (New-Slide $blank)                    # 6
        $f.UserPicture("$scratch\photo.jpg")
        $f = Own (New-Slide $blank)                    # 7
        $f.UserTextured("$scratch\tile.png")
        $f = Own (New-Slide $blank)                    # 8
        $f.Patterned(7)                                # msoPattern50Percent
        $f.ForeColor.RGB = Get-Bgr 0x206020
        $f.BackColor.RGB = Get-Bgr 0xFFFFFF
        $s = New-Slide $blank                          # 9
        $s.FollowMasterBackground = 0
        $s.BackgroundStyle = 9                         # msoBackgroundStylePreset9
        $s = New-Slide $blank                          # 10
        $s.DisplayMasterShapes = 0
        $f = Own $s
        $f.Solid()
        $f.ForeColor.RGB = Get-Bgr 0xC0E0FF
        $s = New-Slide $blank                          # 11
        $f = Own $s
        $f.UserTextured("$scratch\tile192.png")
        $r = $s.Shapes.AddShape(1, 101.3, 77.7, 300, 200)
        $r.Fill.UserTextured("$scratch\tile.png")
        $r.Line.Visible = 0

        Save-Presentation $pres $PSScriptRoot
    }
    Edit-PackageParts (Join-Path $PSScriptRoot 'input.pptx') @{
        'ppt/slides/slide11.xml' = {
            param($x)
            Set-First $x '<a:tile [^>]*/>' `
                '<a:tile tx="127000" ty="0" sx="150000" sy="150000" flip="x" algn="ctr"/>'
        }
    }
    Use-PowerPoint {
        param($pp)
        Export-PresentationPdf $pp $PSScriptRoot
    }
} finally {
    Remove-Item -Recurse -Force $scratch
}
