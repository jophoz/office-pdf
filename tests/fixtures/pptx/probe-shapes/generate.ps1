# probe-shapes: the shape tree without text (P2). Theme fonts pinned to
# Calibri; every slide uses the Blank layout, so no placeholders print.
#
# Slides, in order:
# 1. Presets and fills: solid, theme style (accent1), adjustments, rotation,
#    flips, transparency, two- and three-stop gradients at 0, 45 and 90
#    degrees, no fill, thick and dashed outlines.
# 2. Lines: arrowheads (each type, small to large), widths, dash styles,
#    round caps, a flipped line, elbow and curved connectors.
# 3. Groups and pictures: a group scaled unevenly and rotated, a nested
#    group, a picture cropped on all sides, a rotated picture with an
#    outline, a flipped picture, a freeform with lines and curves.
# 4. A shape on the master and one on the Blank layout under the slide's
#    own shapes.
# 5. The same slide with "Hide background graphics" (no master or layout
#    shapes).

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Get-Bgr([int]$Rgb) {
    # PowerPoint's RGB property is 0xBBGGRR.
    (($Rgb -band 0xFF) -shl 16) -bor ($Rgb -band 0xFF00) -bor (($Rgb -shr 16) -band 0xFF)
}

$scratch = New-ScratchDir
try {
    Add-Type -AssemblyName System.Drawing
    # A picture with marked edges and corners, so cropping and flips show.
    $bmp = New-Object Drawing.Bitmap 400, 300
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.Clear([Drawing.Color]::FromArgb(250, 240, 210))
    $g.FillRectangle([Drawing.Brushes]::SteelBlue, 0, 0, 400, 40)
    $g.FillRectangle([Drawing.Brushes]::Firebrick, 0, 0, 40, 300)
    $g.FillEllipse([Drawing.Brushes]::SeaGreen, 120, 80, 160, 160)
    $g.FillRectangle([Drawing.Brushes]::Black, 360, 260, 40, 40)
    $g.Dispose()
    $bmp.Save("$scratch\marks.png", [Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()

    Use-PowerPoint {
        param($pp)
        $pres = $pp.Presentations.Add(-1)
        $fonts = $pres.SlideMaster.Theme.ThemeFontScheme
        $fonts.MajorFont.Item(1).Name = 'Calibri'
        $fonts.MinorFont.Item(1).Name = 'Calibri'
        $blank = $pres.SlideMaster.CustomLayouts.Item(7)
        function New-Slide {
            $pres.Slides.AddSlide($pres.Slides.Count + 1, $blank)
        }

        # 1. Presets and fills
        $sh = (New-Slide).Shapes
        $x = $sh.AddShape(1, 30, 30, 140, 90)            # rectangle, theme style
        $x = $sh.AddShape(1, 200, 30, 140, 90)
        $x.Fill.ForeColor.RGB = Get-Bgr 0x4472C4
        $x.Line.Visible = 0
        $x = $sh.AddShape(5, 370, 30, 140, 90)           # rounded rectangle
        $x.Adjustments.Item(1) = 0.4
        $x.Fill.ForeColor.RGB = Get-Bgr 0xED7D31
        $x.Line.Weight = 6
        $x.Line.ForeColor.RGB = Get-Bgr 0x203864
        $x = $sh.AddShape(9, 540, 30, 140, 90)           # oval, dashed
        $x.Fill.Visible = 0
        $x.Line.Weight = 3
        $x.Line.DashStyle = 4                             # msoLineDash
        $x.Line.ForeColor.RGB = Get-Bgr 0x70AD47
        $x = $sh.AddShape(7, 710, 30, 140, 90)           # triangle, rotated
        $x.Rotation = 30
        $x = $sh.AddShape(33, 30, 160, 160, 90)          # right arrow, flipped
        $x.Flip(0)                                        # msoFlipHorizontal
        $x.Adjustments.Item(1) = 0.3
        $x = $sh.AddShape(8, 220, 160, 120, 90)          # right triangle, both flips
        $x.Flip(0)
        $x.Flip(1)
        $x.Fill.ForeColor.RGB = Get-Bgr 0x7030A0
        $x = $sh.AddShape(92, 370, 150, 110, 110)        # star, half transparent
        $x.Fill.ForeColor.RGB = Get-Bgr 0xFF0000
        $x.Fill.Transparency = 0.5
        $x.Line.Visible = 0
        $x = $sh.AddShape(1, 430, 190, 110, 70)          # under the star's edge
        $x.Fill.ForeColor.RGB = Get-Bgr 0x0070C0
        $x.ZOrder(1)                                      # msoSendToBack
        $x = $sh.AddShape(52, 570, 160, 140, 90)         # chevron, outline only
        $x.Fill.Visible = 0
        $x.Line.Weight = 1.5
        $x.Line.ForeColor.RGB = Get-Bgr 0x000000
        $x = $sh.AddShape(13, 740, 150, 100, 120)        # can (shaded face)
        $y = 300
        $angles = 0, 45, 90
        for ($i = 0; $i -lt 3; $i++) {
            $x = $sh.AddShape(1, 30 + 170 * $i, $y, 140, 100)
            $x.Line.Visible = 0
            $x.Fill.TwoColorGradient(1, 1)                 # msoGradientHorizontal
            $x.Fill.ForeColor.RGB = Get-Bgr 0x4472C4
            $x.Fill.BackColor.RGB = Get-Bgr 0xFFFFFF
            $x.Fill.GradientAngle = [single]$angles[$i]
        }
        $x = $sh.AddShape(9, 540, $y, 140, 100)          # three stops
        $x.Line.Visible = 0
        $x.Fill.TwoColorGradient(1, 1)
        $x.Fill.ForeColor.RGB = Get-Bgr 0xFF0000
        $x.Fill.BackColor.RGB = Get-Bgr 0x0000FF
        $x.Fill.GradientStops.Insert((Get-Bgr 0xFFFF00), 0.5)
        $x.Fill.GradientAngle = 0
        $x = $sh.AddShape(18, 710, $y, 110, 110)         # donut
        $x.Fill.ForeColor.RGB = Get-Bgr 0xFFC000
        $x = $sh.AddShape(22, 30, 420, 100, 100)         # lightning bolt
        $x = $sh.AddShape(21, 160, 420, 100, 100)        # heart
        $x.Fill.ForeColor.RGB = Get-Bgr 0xC00000
        $x = $sh.AddShape(14, 290, 420, 100, 100)        # cube
        $x = $sh.AddShape(11, 420, 420, 100, 100)        # cross
        $x.Line.Weight = 4
        $x.Line.Transparency = 0.5
        $x = $sh.AddShape(6, 550, 420, 100, 100)         # octagon
        $x.Rotation = 200
        $x.Fill.ForeColor.RGB = Get-Bgr 0x00B050

        # 2. Lines
        $sh = (New-Slide).Shapes
        $types = 1, 2, 3, 4, 5, 6       # none, triangle, open, stealth, diamond, oval
        for ($i = 0; $i -lt 6; $i++) {
            $x = $sh.AddLine(40, 40 + 40 * $i, 280, 40 + 40 * $i)
            $x.Line.Weight = 2
            $x.Line.ForeColor.RGB = Get-Bgr 0x000000
            $x.Line.BeginArrowheadStyle = [int]$types[$i]
            $x.Line.EndArrowheadStyle = [int]$types[$i]
            $x.Line.BeginArrowheadLength = 1               # short
            $x.Line.BeginArrowheadWidth = 1                # narrow
            $x.Line.EndArrowheadLength = 3                 # long
            $x.Line.EndArrowheadWidth = 3                  # wide
        }
        $weights = 0.75, 1.5, 4.5, 9
        for ($i = 0; $i -lt 4; $i++) {
            $x = $sh.AddLine(340, 40 + 45 * $i, 560, 40 + 45 * $i)
            $x.Line.Weight = [single]$weights[$i]
            $x.Line.EndArrowheadStyle = 2
        }
        $dashes = 2, 3, 4, 5, 7, 8                          # square dot, round dot, dash, dash dot, long dash, long dash dot
        for ($i = 0; $i -lt 6; $i++) {
            $x = $sh.AddLine(620, 40 + 35 * $i, 900, 40 + 35 * $i)
            $x.Line.Weight = 3
            $x.Line.DashStyle = [int]$dashes[$i]
            $x.Line.ForeColor.RGB = Get-Bgr 0x2F5597
        }
        $x = $sh.AddLine(40, 300, 280, 420)
        $x.Line.Weight = 12
        $x.Line.ForeColor.RGB = Get-Bgr 0x70AD47
        $x = $sh.AddLine(40, 440, 280, 320)                 # drawn right to left: flipped
        $x.Line.Weight = 2
        $x.Line.EndArrowheadStyle = 4
        $a = $sh.AddShape(1, 340, 300, 80, 50)
        $b = $sh.AddShape(1, 520, 440, 80, 50)
        $c = $sh.AddConnector(2, 0, 0, 10, 10)              # elbow
        $c.ConnectorFormat.BeginConnect($a, 4)              # right side
        $c.ConnectorFormat.EndConnect($b, 1)                # top
        $c.Line.Weight = 2
        $c.Line.EndArrowheadStyle = 2
        $a = $sh.AddShape(9, 640, 300, 80, 50)
        $b = $sh.AddShape(9, 820, 440, 80, 50)
        $c = $sh.AddConnector(3, 0, 0, 10, 10)              # curved
        $c.ConnectorFormat.BeginConnect($a, 7)
        $c.ConnectorFormat.EndConnect($b, 3)
        $c.Line.Weight = 2
        $c.Line.ForeColor.RGB = Get-Bgr 0xC00000

        # 3. Groups and pictures
        $sh = (New-Slide).Shapes
        $p = $sh.AddShape(1, 40, 40, 100, 60)
        $q = $sh.AddShape(9, 150, 40, 60, 60)
        $q.Fill.ForeColor.RGB = Get-Bgr 0xED7D31
        $r = $sh.AddShape(7, 220, 40, 60, 60)
        $r.Fill.ForeColor.RGB = Get-Bgr 0x70AD47
        $grp = $sh.Range([string[]]@($p.Name, $q.Name, $r.Name)).Group()
        $grp.LockAspectRatio = 0
        $grp.Width = 300                                     # 240 -> 300
        $grp.Height = 120                                    # 60 -> 120
        $grp.Rotation = 15
        $p = $sh.AddShape(1, 40, 260, 80, 50)
        $p.Fill.ForeColor.RGB = Get-Bgr 0x7030A0
        $q = $sh.AddShape(9, 130, 260, 50, 50)
        $inner = $sh.Range([string[]]@($p.Name, $q.Name)).Group()
        $r = $sh.AddShape(5, 40, 330, 140, 50)
        $r.Fill.ForeColor.RGB = Get-Bgr 0xFFC000
        $outer = $sh.Range([string[]]@($inner.Name, $r.Name)).Group()
        $outer.Flip(0)
        $outer.LockAspectRatio = 0
        $outer.Width = 220

        $pic = $sh.AddPicture("$scratch\marks.png", 0, -1, 400, 40, 200, 150)
        $pic.PictureFormat.CropLeft = 40
        $pic.PictureFormat.CropTop = 20
        $pic.PictureFormat.CropRight = 30
        $pic.PictureFormat.CropBottom = 10
        $pic = $sh.AddPicture("$scratch\marks.png", 0, -1, 660, 50, 200, 150)
        $pic.Rotation = -20
        $pic.Line.Visible = -1
        $pic.Line.Weight = 4
        $pic.Line.ForeColor.RGB = Get-Bgr 0x203864
        $pic = $sh.AddPicture("$scratch\marks.png", 0, -1, 400, 270, 160, 120)
        $pic.Flip(1)                                          # msoFlipVertical

        $f = $sh.BuildFreeform(0, 620, 300)                   # msoEditingAuto
        $f.AddNodes(0, 1, 760, 280)                           # line, corner
        $f.AddNodes(1, 1, 820, 330, 860, 420, 780, 470)       # curve
        $f.AddNodes(0, 1, 640, 450)
        $f.AddNodes(0, 1, 620, 300)
        $x = $f.ConvertToShape()
        $x.Fill.ForeColor.RGB = Get-Bgr 0x9DC3E6
        $x.Line.Weight = 2

        # 4. Master and layout shapes under the slide's
        $band = $pres.SlideMaster.Shapes.AddShape(1, 0, 500, $pres.PageSetup.SlideWidth, 40)
        $band.Fill.ForeColor.RGB = Get-Bgr 0x203864
        $band.Line.Visible = 0
        $mark = $blank.Shapes.AddShape(9, 880, 20, 60, 60)
        $mark.Fill.ForeColor.RGB = Get-Bgr 0xFFC000
        $s = New-Slide
        $x = $s.Shapes.AddShape(1, 100, 100, 300, 200)
        $x.Fill.ForeColor.RGB = Get-Bgr 0x70AD47

        # 5. The same, hiding the background graphics
        $s = New-Slide
        $s.DisplayMasterShapes = 0
        $x = $s.Shapes.AddShape(1, 100, 100, 300, 200)
        $x.Fill.ForeColor.RGB = Get-Bgr 0x70AD47

        Save-Presentation $pres $PSScriptRoot
    }
} finally {
    Remove-Item -Recurse -Force $scratch -ErrorAction SilentlyContinue
}
