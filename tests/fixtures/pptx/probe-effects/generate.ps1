# probe-effects: a:effectLst on shapes, lines, pictures and text (sombra e
# brilho). Theme fonts pinned to Calibri; Blank layout.
#
# The object model does not reach every attribute, so each shape is named
# and the XML takes its effects afterwards. 4 columns by 3 rows of 140 x 90
# pt boxes, in reading order:
#
# 1. Outer shadows of a rectangle without outline, black unless noted: hard
#    at 10 pt down right; blur 4, 10 and 30 pt without offset; blur 10 pt
#    offset, 40 %; the same in red; scaled 120 % from the centre; scaled 80 %
#    from the bottom; skewed (kx) with sy 50 %; turned 30 degrees with
#    rotWithShape 0 and with 1; flipped horizontally with rotWithShape 1.
# 2. The same soft shadow under other content: ellipse, outline only,
#    fill and thick outline, half transparent fill, line with an arrowhead,
#    dashed line, PNG picture, picture with transparency, text box without a
#    fill, filled shape with text, gradient fill, a group.
# 3. Glow: 5, 10 and 20 pt, 40 % and opaque; ellipse, outline only, line,
#    picture, text box without a fill, glow with shadow, turned shape.
# 4. Theme effects: effectRef 1, 2 and 3 with the third effect style given a
#    shadow, an empty effectLst over effectRef 3, inner shadow, soft edge
#    and reflection (see probe-effects-more), over a coloured background.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Get-Bgr([int]$Rgb) {
    (($Rgb -band 0xFF) -shl 16) -bor ($Rgb -band 0xFF00) -bor (($Rgb -shr 16) -band 0xFF)
}

function Get-Shadow([double]$Blur, [double]$Dist, [int]$Alpha, [string]$Color = '000000',
    [string]$More = 'algn="ctr" rotWithShape="0"') {
    '<a:outerShdw blurRad="{0}" dist="{1}" dir="2700000" {2}><a:srgbClr val="{3}"><a:alpha val="{4}"/></a:srgbClr></a:outerShdw>' -f `
        [int]($Blur * 12700), [int]($Dist * 12700), $More, $Color, ($Alpha * 1000)
}

function Get-Glow([double]$Radius, [int]$Alpha) {
    '<a:glow rad="{0}"><a:srgbClr val="FF0000"><a:alpha val="{1}"/></a:srgbClr></a:glow>' -f `
        [int]($Radius * 12700), ($Alpha * 1000)
}

$soft = Get-Shadow 10 10 40
$effects = @(
    @(
        (Get-Shadow 0 10 100), (Get-Shadow 4 0 100), (Get-Shadow 10 0 100), (Get-Shadow 30 0 100),
        $soft, (Get-Shadow 10 10 40 'FF0000'),
        (Get-Shadow 4 0 100 '000000' 'sx="120000" sy="120000" algn="ctr" rotWithShape="0"'),
        (Get-Shadow 0 10 100 '000000' 'sx="80000" sy="80000" algn="b" rotWithShape="0"'),
        (Get-Shadow 4 0 50 '000000' 'sy="50000" kx="1200000" algn="bl" rotWithShape="0"'),
        (Get-Shadow 4 10 100), (Get-Shadow 4 10 100 '000000' 'algn="ctr" rotWithShape="1"'),
        (Get-Shadow 4 10 100 '000000' 'algn="ctr" rotWithShape="1"')
    ),
    @(, $soft * 12),
    @(
        (Get-Glow 5 100), (Get-Glow 10 100), (Get-Glow 20 100), (Get-Glow 10 40),
        (Get-Glow 10 40), (Get-Glow 10 40), (Get-Glow 10 40), (Get-Glow 10 40),
        (Get-Glow 10 40), ((Get-Glow 10 40) + $soft), (Get-Glow 10 40)
    ),
    @(
        $null, $null, $null, '',
        '<a:innerShdw blurRad="127000" dist="63500" dir="2700000"><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:innerShdw>',
        '<a:softEdge rad="127000"/>',
        '<a:reflection blurRad="6350" stA="50000" endA="300" endPos="55000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>'
    )
)

$scratch = New-ScratchDir
try {
    Add-Type -AssemblyName System.Drawing
    foreach ($kind in 'opaque', 'alpha') {
        $bmp = New-Object Drawing.Bitmap 280, 180
        $g = [Drawing.Graphics]::FromImage($bmp)
        if ($kind -eq 'opaque') { $g.Clear([Drawing.Color]::FromArgb(250, 240, 210)) }
        $g.FillEllipse([Drawing.Brushes]::SeaGreen, 60, 20, 160, 140)
        $g.Dispose()
        $bmp.Save("$scratch\$kind.png", [Drawing.Imaging.ImageFormat]::Png)
        $bmp.Dispose()
    }

    Use-PowerPoint {
        param($pp)
        $pres = $pp.Presentations.Add(-1)
        $fonts = $pres.SlideMaster.Theme.ThemeFontScheme
        $fonts.MajorFont.Item(1).Name = 'Calibri'
        $fonts.MinorFont.Item(1).Name = 'Calibri'
        $blank = $pres.SlideMaster.CustomLayouts.Item(7)
        $script:n = 0
        $script:slide = $null
        function Get-Spot { @((50 + 230 * ($script:n % 4)), (40 + 170 * [math]::Floor($script:n / 4))) }
        function Set-Name($x) {
            $x.Name = "E$($script:n)"
            $script:n++
            $x
        }
        function New-Slide {
            $script:n = 0
            $script:slide = $pres.Slides.AddSlide($pres.Slides.Count + 1, $blank)
        }
        function New-Box([int]$Type = 1) {
            $p = Get-Spot
            $x = $script:slide.Shapes.AddShape($Type, $p[0], $p[1], 140, 90)
            $x.Fill.ForeColor.RGB = Get-Bgr 0x4472C4
            $x.Line.Visible = 0
            Set-Name $x
        }
        function New-Outline {
            $x = New-Box
            $x.Fill.Visible = 0
            $x.Line.Visible = -1
            $x.Line.Weight = 3
            $x.Line.ForeColor.RGB = Get-Bgr 0x70AD47
            $x
        }
        function New-Line {
            $p = Get-Spot
            $x = $script:slide.Shapes.AddLine($p[0], $p[1], $p[0] + 140, $p[1] + 90)
            $x.Line.Weight = 3
            $x.Line.ForeColor.RGB = Get-Bgr 0x4472C4
            Set-Name $x
        }
        function New-Picture([string]$Kind) {
            $p = Get-Spot
            Set-Name $script:slide.Shapes.AddPicture("$scratch\$Kind.png", 0, -1, $p[0], $p[1], 140, 90)
        }
        function New-Text {
            $p = Get-Spot
            $x = $script:slide.Shapes.AddTextbox(1, $p[0], $p[1], 140, 90)
            $x.TextFrame.TextRange.Text = 'Efeito'
            $x.TextFrame.TextRange.Font.Size = 40
            Set-Name $x
        }

        # 1. Outer shadows
        New-Slide
        for ($i = 0; $i -lt 12; $i++) {
            $x = New-Box
            if ($i -eq 9 -or $i -eq 10) { $x.Rotation = 30 }
            if ($i -eq 11) { $x.Flip(0) }                    # msoFlipHorizontal
        }

        # 2. Shadows of other content
        New-Slide
        $x = New-Box 9                                       # oval
        $x = New-Outline
        $x = New-Box
        $x.Line.Visible = -1
        $x.Line.Weight = 8
        $x.Line.ForeColor.RGB = Get-Bgr 0x203864
        $x = New-Box
        $x.Fill.Transparency = 0.5
        $x = New-Line
        $x.Line.EndArrowheadStyle = 2
        $x = New-Line
        $x.Line.DashStyle = 4                                # msoLineDash
        $x = New-Picture 'opaque'
        $x = New-Picture 'alpha'
        $x = New-Text
        $x = New-Box
        $x.TextFrame.TextRange.Text = 'Efeito'
        $x = New-Box
        $x.Fill.TwoColorGradient(1, 1)                       # msoGradientHorizontal
        $x.Fill.ForeColor.RGB = Get-Bgr 0x4472C4
        $x.Fill.BackColor.RGB = Get-Bgr 0xFFFFFF
        $p = Get-Spot
        $a = $script:slide.Shapes.AddShape(1, $p[0], $p[1], 90, 60)
        $b = $script:slide.Shapes.AddShape(9, $p[0] + 50, $p[1] + 30, 90, 60)
        $a.Name = 'GA'
        $b.Name = 'GB'
        $x = Set-Name $script:slide.Shapes.Range(@('GA', 'GB')).Group()

        # 3. Glow
        New-Slide
        for ($i = 0; $i -lt 4; $i++) { $x = New-Box }
        $x = New-Box 9
        $x = New-Outline
        $x = New-Line
        $x = New-Picture 'opaque'
        $x = New-Text
        $x = New-Box
        $x = New-Box
        $x.Rotation = 30

        # 4. Theme effects and the rest
        New-Slide
        $script:slide.FollowMasterBackground = 0
        $script:slide.Background.Fill.Solid()
        $script:slide.Background.Fill.ForeColor.RGB = Get-Bgr 0xFFF2CC
        for ($i = 0; $i -lt 7; $i++) { $x = New-Box }

        $pptx = Join-Path $PSScriptRoot 'input.pptx'
        Remove-Item $pptx -ErrorAction SilentlyContinue
        $pres.SaveAs($pptx, 24)                              # ppSaveAsOpenXMLPresentation
        $pres.Close()
        Release-Com $pres

        $edits = @{}
        for ($s = 0; $s -lt 4; $s++) {
            $list = $effects[$s]
            $number = $s + 1
            $edits["ppt/slides/slide$number.xml"] = {
                param($x)
                # What PowerPoint itself writes after a:ln goes first.
                $x = $x -creplace '<a:extLst>(?:(?!</a:extLst>).)*</a:extLst></p:spPr>', '</p:spPr>'
                $x = $x -creplace '<a:effectLst/>', ''
                for ($i = 0; $i -lt $list.Count; $i++) {
                    if ($null -eq $list[$i]) { continue }
                    $tag = if ($number -eq 2 -and $i -eq 11) { 'p:grpSpPr' } else { 'p:spPr' }
                    $x = Set-First $x "(name=`"E$i`".*?)</$tag>" "`$1<a:effectLst>$($list[$i])</a:effectLst></$tag>"
                }
                if ($number -eq 4) {
                    for ($i = 0; $i -lt 4; $i++) {
                        $ref = @(1, 2, 3, 3)[$i]
                        $x = Set-First $x "(name=`"E$i`".*?<a:effectRef idx=)`"\d+`"" "`$1`"$ref`""
                    }
                }
                $x
            }.GetNewClosure()
        }
        $edits['ppt/theme/theme1.xml'] = {
            param($x)
            Set-First $x '<a:effectStyleLst>.*?</a:effectStyleLst>' (
                '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle>' +
                '<a:effectStyle><a:effectLst><a:glow rad="63500"><a:schemeClr val="phClr"><a:alpha val="40000"/></a:schemeClr></a:glow></a:effectLst></a:effectStyle>' +
                '<a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst>')
        }
        Edit-PackageParts $pptx $edits
        Write-Host "  $pptx"
        Export-PresentationPdf $pp $PSScriptRoot
    }
} finally {
    Remove-Item -Recurse -Force $scratch
}
