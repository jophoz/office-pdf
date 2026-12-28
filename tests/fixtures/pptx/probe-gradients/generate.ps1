# probe-gradients: gradients PowerPoint exports beyond the plain linear ones,
# and outlines beyond one colour. Theme fonts pinned to Calibri; Blank
# layout; 4 columns by 3 rows of 140 x 90 pt boxes, in reading order, each
# fill or outline written into the XML.
#
# 1. a:path fills, yellow to blue: circle from the centre, from the top left
#    and from the bottom right corner; rect from the centre and from the
#    bottom right; shape on a rectangle and on an ellipse; circle on an
#    ellipse; rect with a fillToRect of its own (25 % insets); circle with
#    three stops; turned 30 degrees; circle from the top left with a
#    tileRect, as PowerPoint writes it.
# 2. Opacity: one colour 100 to 0 %; two colours 100 to 0 %; three stops;
#    50 % throughout; path with opacity; text with opacity (40 pt); pattern
#    with a half transparent foreground; linear 45 degrees unscaled, scaled;
#    three opaque stops; rotWithShape 0 on a turned shape; flipped.
# 3. Outlines of 10 pt: linear along, across, on a straight line, on an
#    ellipse, path, with opacity; compound dbl, thickThin, thinThick and tri
#    on rectangles, dbl on an ellipse and on a line.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Get-Stops([object[]]$Stops) {
    $gs = foreach ($s in $Stops) {
        '<a:gs pos="{0}"><a:srgbClr val="{1}"><a:alpha val="{2}"/></a:srgbClr></a:gs>' -f ($s[0] * 1000), $s[1], ($s[2] * 1000)
    }
    '<a:gsLst>' + (-join $gs) + '</a:gsLst>'
}
function Get-Fill([object[]]$Stops, [string]$Shape, [int]$Rotate = 1, [string]$Tile = '') {
    "<a:gradFill flip=`"none`" rotWithShape=`"$Rotate`">$(Get-Stops $Stops)$Shape$Tile</a:gradFill>"
}
function Get-Path([string]$Kind, [int]$L, [int]$T, [int]$R, [int]$B) {
    "<a:path path=`"$Kind`"><a:fillToRect l=`"$($L * 1000)`" t=`"$($T * 1000)`" r=`"$($R * 1000)`" b=`"$($B * 1000)`"/></a:path>"
}
function Get-Linear([int]$Angle, [int]$Scaled = 0) { "<a:lin ang=`"$($Angle * 60000)`" scaled=`"$Scaled`"/>" }
function Get-Line([string]$Fill, [string]$Compound = 'sng') { "<a:ln w=`"127000`" cmpd=`"$Compound`">$Fill<a:miter lim=`"800000`"/></a:ln>" }

$two = @((0, 'FFFF00', 100), (100, '0000FF', 100))
$three = @((0, 'FF0000', 100), (40, 'FFFF00', 100), (100, '0000FF', 100))
$fade = @((0, 'FFFF00', 100), (100, '0000FF', 0))
$solid = '<a:solidFill><a:srgbClr val="C00000"/></a:solidFill>'
# What replaces the fill (slides 1 and 2) or gives the outline (3).
$looks = @(
    @(
        (Get-Fill $two (Get-Path 'circle' 50 50 50 50)),
        (Get-Fill $two (Get-Path 'circle' 0 0 100 100)),
        (Get-Fill $two (Get-Path 'circle' 100 100 0 0)),
        (Get-Fill $two (Get-Path 'rect' 50 50 50 50)),
        (Get-Fill $two (Get-Path 'rect' 100 100 0 0)),
        (Get-Fill $two (Get-Path 'shape' 50 50 50 50)),
        (Get-Fill $two (Get-Path 'shape' 50 50 50 50)),
        (Get-Fill $two (Get-Path 'circle' 50 50 50 50)),
        (Get-Fill $two (Get-Path 'rect' 25 25 25 25)),
        (Get-Fill $three (Get-Path 'circle' 50 50 50 50)),
        (Get-Fill $two (Get-Path 'circle' 0 0 100 100)),
        (Get-Fill $two (Get-Path 'circle' 0 0 100 100) 1 '<a:tileRect r="-100000" b="-100000"/>')
    ),
    @(
        (Get-Fill @((0, 'C00000', 100), (100, 'C00000', 0)) (Get-Linear 0)),
        (Get-Fill $fade (Get-Linear 0)),
        (Get-Fill @((0, 'FF0000', 100), (40, 'FFFF00', 20), (100, '0000FF', 80)) (Get-Linear 90)),
        (Get-Fill @((0, 'FFFF00', 50), (100, '0000FF', 50)) (Get-Linear 0)),
        (Get-Fill $fade (Get-Path 'circle' 50 50 50 50)),
        (Get-Fill $fade (Get-Linear 0)),
        '<a:pattFill prst="wdUpDiag"><a:fgClr><a:srgbClr val="C00000"><a:alpha val="50000"/></a:srgbClr></a:fgClr><a:bgClr><a:srgbClr val="FFFF00"/></a:bgClr></a:pattFill>',
        (Get-Fill $two (Get-Linear 45)),
        (Get-Fill $two (Get-Linear 45 1)),
        (Get-Fill $three (Get-Linear 0)),
        (Get-Fill $two (Get-Linear 0) 0),
        (Get-Fill $two (Get-Linear 0))
    ),
    @(
        (Get-Line (Get-Fill $two (Get-Linear 0))),
        (Get-Line (Get-Fill $two (Get-Linear 90))),
        (Get-Line (Get-Fill $two (Get-Linear 0))),
        (Get-Line (Get-Fill $two (Get-Linear 0))),
        (Get-Line (Get-Fill $two (Get-Path 'circle' 50 50 50 50))),
        (Get-Line (Get-Fill $fade (Get-Linear 0))),
        (Get-Line $solid 'dbl'),
        (Get-Line $solid 'thickThin'),
        (Get-Line $solid 'thinThick'),
        (Get-Line $solid 'tri'),
        (Get-Line $solid 'dbl'),
        (Get-Line $solid 'thickThin')
    )
)

Use-PowerPoint {
    param($pp)
    $pres = $pp.Presentations.Add(-1)
    $fonts = $pres.SlideMaster.Theme.ThemeFontScheme
    $fonts.MajorFont.Item(1).Name = 'Calibri'
    $fonts.MinorFont.Item(1).Name = 'Calibri'
    $blank = $pres.SlideMaster.CustomLayouts.Item(7)
    for ($s = 0; $s -lt 3; $s++) {
        $slide = $pres.Slides.AddSlide($s + 1, $blank)
        for ($i = 0; $i -lt 12; $i++) {
            $x, $y = (50 + 230 * ($i % 4)), (40 + 170 * [math]::Floor($i / 4))
            $key = "$($s + 1).$($i + 1)"
            if ($key -eq '2.6') {
                $shape = $slide.Shapes.AddTextbox(1, $x, $y, 140, 90)
                $shape.TextFrame.TextRange.Text = 'Efeito'
                $shape.TextFrame.TextRange.Font.Size = 40
                $shape.TextFrame.TextRange.Font.Color.RGB = 0xFF
            } elseif ($key -in '3.3', '3.12') {
                $shape = $slide.Shapes.AddLine($x, $y, $x + 140, $y + 90)
            } else {
                $kind = if ($key -in '1.7', '1.8', '3.4', '3.11') { 9 } else { 1 }
                $shape = $slide.Shapes.AddShape($kind, $x, $y, 140, 90)
                $shape.Line.Visible = 0
                if ($s -eq 2) { $shape.Fill.Visible = 0 }
            }
            if ($key -in '1.11', '2.11') { $shape.Rotation = 30 }
            if ($key -eq '2.12') { $shape.Flip(0) }          # msoFlipHorizontal
            $shape.Name = "E$i."
        }
    }
    $pptx = Join-Path $PSScriptRoot 'input.pptx'
    Remove-Item $pptx -ErrorAction SilentlyContinue
    $pres.SaveAs($pptx, 24)                                  # ppSaveAsOpenXMLPresentation
    $pres.Close()
    Release-Com $pres

    $edits = @{}
    for ($s = 0; $s -lt 3; $s++) {
        $list, $number = $looks[$s], ($s + 1)
        $edits["ppt/slides/slide$number.xml"] = {
            param($x)
            for ($i = 0; $i -lt 12; $i++) {
                $old = if ($number -eq 3) { '<a:ln\b[^>]*/>|<a:ln\b[^>]*>.*?</a:ln>|(?=</p:spPr>)' }
                    else { '<a:(solidFill|gradFill)\b.*?</a:\1>|(?=<a:ln\b)' }
                if ($number -eq 2 -and $i -eq 5) { $old = '(?<=<a:rPr[^>]*>)<a:solidFill>.*?</a:solidFill>' }
                $from = $x.IndexOf("name=`"E$i.`"")
                $to = $x.IndexOf('</p:sp>', $from)
                if ($to -lt 0 -or $x.IndexOf('</p:cxnSp>', $from) -in 0..$to) { $to = $x.IndexOf('</p:cxnSp>', $from) }
                $part = Set-First $x.Substring($from, $to - $from) $old $list[$i]
                $x = $x.Substring(0, $from) + $part + $x.Substring($to)
            }
            $x
        }.GetNewClosure()
    }
    Edit-PackageParts $pptx $edits
    Write-Host "  $pptx"
    Export-PresentationPdf $pp $PSScriptRoot
}
