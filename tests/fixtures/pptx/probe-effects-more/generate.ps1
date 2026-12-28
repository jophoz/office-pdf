# probe-effects-more: inner shadow, soft edge and reflection (a:innerShdw,
# a:softEdge, a:reflection), alone, together and with the shadow and glow of
# probe-effects. Theme fonts pinned to Calibri; Blank layout.
#
# The object model does not reach every attribute, so each shape is named
# and the XML takes its effects afterwards. 4 columns by 3 rows of 100 x 60
# pt boxes, in reading order:
#
# 1. Inner shadows, black unless noted: blur 1, 2.5, 3, 5, 8, 10, 16, 20 and
#    30 pt without offset; hard, 10 pt at 45 degrees; the same with blur
#    10 pt, and in red at 50 %.
# 2. Soft edges of 1, 2.5, 3, 4, 5, 5.5, 6, 8, 10, 16, 25 and 50 pt.
# 3. Reflections: to the full height; to 50 %; from 50 % to 10 % at half;
#    opaque to 30 %; 10 pt away; blurred by 5 and 10 pt; PowerPoint's
#    preset; sy -50 %; skewed; from the middle; from the top left.
# 4. Pairs: glow, shadow, inner shadow, soft edge and reflection together;
#    the last one turned with rotWithShape 1.
# 5. The three under a thick outline, text, a half transparent fill and a
#    text box without a fill.
# 6. Reflections 4, 8, 20 and 40 pt away, to 50 % at 10 and 30 pt; then
#    turned 30 degrees: inner shadow, soft edge, reflection, inner shadow,
#    reflection with rotWithShape 1; inner shadow flipped horizontally.
# 7. The three on a picture, on a group and on a thick line.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Get-Bgr([int]$Rgb) {
    (($Rgb -band 0xFF) -shl 16) -bor ($Rgb -band 0xFF00) -bor (($Rgb -shr 16) -band 0xFF)
}

function Get-Inner([double]$Blur, [double]$Dist, [int]$Alpha, [string]$Color = '000000', [int]$Dir = 45) {
    '<a:innerShdw blurRad="{0}" dist="{1}" dir="{2}"><a:srgbClr val="{3}"><a:alpha val="{4}"/></a:srgbClr></a:innerShdw>' -f `
        [int]($Blur * 12700), [int]($Dist * 12700), ($Dir * 60000), $Color, ($Alpha * 1000)
}

function Get-Soft([double]$Radius) {
    '<a:softEdge rad="{0}"/>' -f [int]($Radius * 12700)
}

function Get-Reflection([int]$End, [double]$Dist = 0, [double]$Blur = 0,
    [string]$Fade = 'stA="100000" endA="0"',
    [string]$More = 'sy="-100000" algn="bl" rotWithShape="0"') {
    '<a:reflection blurRad="{0}" {1} endPos="{2}" dist="{3}" dir="5400000" {4}/>' -f `
        [int]($Blur * 12700), $Fade, ($End * 1000), [int]($Dist * 12700), $More
}

$glow = '<a:glow rad="127000"><a:srgbClr val="FF0000"><a:alpha val="40000"/></a:srgbClr></a:glow>'
$shadow = '<a:outerShdw blurRad="127000" dist="127000" dir="2700000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw>'
$inner = Get-Inner 10 5 50
$right = Get-Inner 4 8 100 '000000' 0
$edge = Get-Soft 10
$half = Get-Reflection 50
$most = Get-Reflection 60
$pale = Get-Reflection 50 0 0 'stA="80000" endA="0"'
# In the order the schema asks: glow, inner, outer, reflection, soft edge.
$effects = @(
    @(
        (Get-Inner 1 0 100), (Get-Inner 2.5 0 100), (Get-Inner 3 0 100), (Get-Inner 5 0 100),
        (Get-Inner 8 0 100), (Get-Inner 10 0 100), (Get-Inner 16 0 100), (Get-Inner 20 0 100),
        (Get-Inner 30 0 100), (Get-Inner 0 10 100), (Get-Inner 10 10 100), (Get-Inner 10 10 50 'FF0000')
    ),
    @(1, 2.5, 3, 4, 5, 5.5, 6, 8, 10, 16, 25, 50 | ForEach-Object { Get-Soft $_ }),
    @(
        (Get-Reflection 100), $half, (Get-Reflection 50 0 0 'stA="50000" endA="10000"'),
        (Get-Reflection 60 0 0 'stA="100000" stPos="30000" endA="0"'),
        (Get-Reflection 100 10), (Get-Reflection 100 0 5), (Get-Reflection 50 0 10),
        (Get-Reflection 55 0 0.5 'stA="50000" endA="0"'),
        (Get-Reflection 100 0 0 'stA="100000" endA="0"' 'sy="-50000" algn="bl" rotWithShape="0"'),
        (Get-Reflection 100 0 0 'stA="100000" endA="0"' 'sy="-100000" kx="1200000" algn="bl" rotWithShape="0"'),
        (Get-Reflection 100 0 0 'stA="100000" endA="0"' 'sy="-100000" algn="b" rotWithShape="0"'),
        (Get-Reflection 100 0 0 'stA="100000" endA="0"' 'sy="-100000" algn="tl" rotWithShape="0"')
    ),
    @(
        ($glow + $inner), ($inner + $shadow), ($glow + $inner + $shadow + $edge), ($shadow + $edge),
        ($glow + $edge), ($shadow + $half), ($glow + $half), ($half + $edge),
        ($inner + $half), ($glow + $shadow + $half), ($inner + $edge),
        (Get-Reflection 50 0 0 'stA="100000" endA="0"' 'sy="-100000" algn="bl" rotWithShape="1"')
    ),
    @($inner, $inner, $inner, $inner, $edge, $edge, $edge, $edge, $pale, $pale, $pale, $pale),
    @(
        (Get-Reflection 100 4), (Get-Reflection 100 8), (Get-Reflection 100 20), (Get-Reflection 100 40),
        (Get-Reflection 50 10), (Get-Reflection 50 30), $right, $edge, $half, $right,
        (Get-Reflection 50 10 0 'stA="100000" endA="0"' 'sy="-100000" algn="bl" rotWithShape="1"'), $right
    ),
    @(
        $right, $edge, $most, ($right + $most), $right, $edge, $most, ($most + $edge),
        $right, $edge, $most,
        (Get-Reflection 60 0 2 'stA="100000" endA="0"' 'sy="-50000" algn="bl" rotWithShape="0"')
    )
)

$scratch = New-ScratchDir
try {
    Add-Type -AssemblyName System.Drawing
    $bmp = New-Object Drawing.Bitmap 100, 60
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.Clear([Drawing.Color]::FromArgb(250, 240, 210))
    $g.FillRectangle([Drawing.Brushes]::Firebrick, 0, 40, 100, 20)
    $g.Dispose()
    $bmp.Save("$scratch\marks.png", [Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()

    Use-PowerPoint {
        param($pp)
        $pres = $pp.Presentations.Add(0)
        $theme = $pres.SlideMaster.Theme.ThemeFontScheme
        $theme.MajorFont.Item(1).Name = 'Calibri'
        $theme.MinorFont.Item(1).Name = 'Calibri'
        $blank = $pres.SlideMaster.CustomLayouts.Item(7)
        for ($k = 1; $k -le 7; $k++) {
            $s = $pres.Slides.AddSlide($k, $blank)
            for ($j = 0; $j -lt 12; $j++) {
                $x0 = 50 + 230 * ($j % 4)
                $y0 = 30 + 170 * [math]::Floor($j / 4)
                if ($k -eq 7 -and $j -lt 4) {
                    $x = $s.Shapes.AddPicture("$scratch\marks.png", 0, -1, $x0, $y0, 100, 60)
                } elseif ($k -eq 7 -and $j -lt 8) {
                    $a = $s.Shapes.AddShape(1, $x0, $y0, 60, 40)
                    $b = $s.Shapes.AddShape(9, $x0 + 40, $y0 + 20, 60, 40)
                    $a.Name = "GA$j"
                    $b.Name = "GB$j"
                    $x = $s.Shapes.Range(@("GA$j", "GB$j")).Group()
                } elseif ($k -eq 7) {
                    $x = $s.Shapes.AddLine($x0, $y0, $x0 + 100, $y0 + 60)
                    $x.Line.Weight = 16
                } else {
                    $x = $s.Shapes.AddShape(1, $x0, $y0, 100, 60)
                    $x.Line.Visible = 0
                    $x.Fill.ForeColor.RGB = Get-Bgr 0x4472C4
                }
                $x.Name = "E$j"
                if ($k -eq 4 -and $j -eq 11) { $x.Rotation = 30 }
                if ($k -eq 6 -and $j -ge 6 -and $j -le 10) { $x.Rotation = 30 }
                if ($k -eq 6 -and $j -eq 11) { $x.Flip(0) }
                if ($k -ne 5) { continue }
                if ($j % 4 -eq 0) {
                    $x.Line.Visible = -1
                    $x.Line.Weight = 6
                    $x.Line.ForeColor.RGB = Get-Bgr 0xFF0000
                } elseif ($j % 4 -eq 2) {
                    $x.Fill.Transparency = 0.5
                } else {
                    $x.TextFrame.TextRange.Text = 'Efeito'
                    if ($j % 4 -eq 3) {
                        $x.Fill.Visible = 0
                        $x.TextFrame.TextRange.Font.Color.RGB = 0
                        $x.TextFrame.TextRange.Font.Size = 28
                    }
                }
            }
        }
        $pptx = Join-Path $PSScriptRoot 'input.pptx'
        Remove-Item $pptx -ErrorAction SilentlyContinue
        $pres.SaveAs($pptx, 24)                              # ppSaveAsOpenXMLPresentation
        $pres.Close()
        Release-Com $pres

        $edits = @{}
        for ($n = 0; $n -lt 7; $n++) {
            $number = $n
            $edits["ppt/slides/slide$($n + 1).xml"] = {
                param($x)
                $x = $x -creplace '<a:extLst>(?:(?!</a:extLst>).)*</a:extLst></p:spPr>', '</p:spPr>'
                $x = $x -creplace '<a:effectLst/>', ''
                for ($i = 0; $i -lt 12; $i++) {
                    $tag = if ($number -eq 6 -and $i -ge 4 -and $i -lt 8) { 'p:grpSpPr' } else { 'p:spPr' }
                    $x = Set-First $x "(name=`"E$i`".*?)</$tag>" "`$1<a:effectLst>$($effects[$number][$i])</a:effectLst></$tag>"
                }
                $x
            }.GetNewClosure()
        }
        Edit-PackageParts $pptx $edits
        Write-Host "  $pptx"
        Export-PresentationPdf $pp $PSScriptRoot
    }
} finally {
    Remove-Item -Recurse -Force $scratch
}
