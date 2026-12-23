# probe-patterns: the 54 preset patterns (a:pattFill), black on white, as
# rectangles at offsets that are not multiples of the pattern's cell, so the
# export shows both each preset's bitmap and where the pattern is anchored.
# Slide 2: wdDnDiag on a rotated, a flipped and a tall shape, and dnDiag
# (drawn smoothed) in two other colours.
#
# The object model knows fewer presets than the file format, so every
# rectangle gets pct50 and the XML names each preset in turn.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$presets = @(
    'pct5', 'pct10', 'pct20', 'pct25', 'pct30', 'pct40', 'pct50', 'pct60', 'pct70',
    'pct75', 'pct80', 'pct90', 'horz', 'vert', 'ltHorz', 'ltVert', 'dkHorz', 'dkVert',
    'narHorz', 'narVert', 'dashHorz', 'dashVert', 'cross', 'dnDiag', 'upDiag', 'ltDnDiag',
    'ltUpDiag', 'dkDnDiag', 'dkUpDiag', 'wdDnDiag', 'wdUpDiag', 'dashDnDiag', 'dashUpDiag',
    'diagCross', 'smCheck', 'lgCheck', 'smGrid', 'lgGrid', 'dotGrid', 'smConfetti',
    'lgConfetti', 'horzBrick', 'diagBrick', 'solidDmnd', 'openDmnd', 'dotDmnd', 'plaid',
    'sphere', 'weave', 'divot', 'shingle', 'wave', 'trellis', 'zigZag')
$slide2 = @('wdDnDiag', 'wdDnDiag', 'wdDnDiag', 'dnDiag')

function Get-Bgr([int]$Rgb) {
    (($Rgb -band 0xFF) -shl 16) -bor ($Rgb -band 0xFF00) -bor (($Rgb -shr 16) -band 0xFF)
}

Use-PowerPoint {
    param($pp)
    $pres = $pp.Presentations.Add(0)
    $blank = $pres.SlideMaster.CustomLayouts.Item(7)
    function New-Patterned($slide, $left, $top, $w, $h, $fg, $bg) {
        $r = $slide.Shapes.AddShape(1, $left, $top, $w, $h)
        $r.Fill.Patterned(7)
        $r.Fill.ForeColor.RGB = Get-Bgr $fg
        $r.Fill.BackColor.RGB = Get-Bgr $bg
        $r.Line.Visible = 0
        $r
    }
    $s = $pres.Slides.AddSlide(1, $blank)
    for ($i = 0; $i -lt $presets.Count; $i++) {
        $col = $i % 9
        $row = [math]::Floor($i / 9)
        $r = New-Patterned $s (13.5 + $col * 104.25) (17.25 + $row * 86.5) 96 78 0x000000 0xFFFFFF
        $r.Name = "P:$($presets[$i])"
    }
    $s = $pres.Slides.AddSlide(2, $blank)
    $r = New-Patterned $s 60 60 240 160 0x000000 0xFFFFFF
    $r.Rotation = 30
    $r = New-Patterned $s 380 60 240 160 0x000000 0xFFFFFF
    $r.Flip(0)                                     # msoFlipHorizontal
    $r = New-Patterned $s 700 60 200 400 0x000000 0xFFFFFF
    $r = New-Patterned $s 60 300 560 200 0xC02040 0xFFF0C0
    Save-Presentation $pres $PSScriptRoot
}

$pptx = Join-Path $PSScriptRoot 'input.pptx'
Edit-PackageParts $pptx @{
    'ppt/slides/slide1.xml' = {
        param($x)
        $x = $x.Replace('<a:pattFill prst="pct50">', '<a:pattFill prst="@">')
        foreach ($p in $presets) {
            $x = Set-First $x '<a:pattFill prst="@">' "<a:pattFill prst=`"$p`">"
        }
        $x
    }
    'ppt/slides/slide2.xml' = {
        param($x)
        $x = $x.Replace('<a:pattFill prst="pct50">', '<a:pattFill prst="@">')
        foreach ($p in $slide2) {
            $x = Set-First $x '<a:pattFill prst="@">' "<a:pattFill prst=`"$p`">"
        }
        $x
    }
}
Use-PowerPoint {
    param($pp)
    Export-PresentationPdf $pp $PSScriptRoot
}
