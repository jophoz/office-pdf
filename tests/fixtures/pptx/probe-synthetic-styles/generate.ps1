# probe-synthetic-styles: bold and italic asked of fonts that lack the face.
# Lucida Console, Century and Microsoft Sans Serif have a regular face only;
# Tahoma has regular and bold, no italic. Each box is one style of one font,
# 24 pt, no wrapping: regular, bold, italic, bold italic.
#
# Measures (docs/MEASUREMENTS.md, "Negrito e itálico sintéticos"): how the
# export draws the missing face (mutool trace: text render mode, line width,
# text matrix), and its advances (pdf-probe ops).
# - slides 1 and 2: the four fonts in the four styles
# - slide 3: Century bold at 12, 36 and 72 pt (does the stroke scale?), in
#   red (the stroke's colour), and bold italic Lucida Console at 48 pt

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$text = 'Hamburgefonstiv 0123'

Use-PowerPoint {
    param($pp)
    $pres = $pp.Presentations.Add(0)  # without a window

    function Add-Box($Slide, [double]$Left, [double]$Top, [string]$Font, [double]$Size,
        [bool]$Bold, [bool]$Italic, [int]$Rgb = 0) {
        $tb = $Slide.Shapes.AddTextbox(1, $Left, $Top, 440, $Size * 1.5)
        $tb.Name = "$Font $Size b$([int]$Bold) i$([int]$Italic)"
        $tf = $tb.TextFrame2
        $tf.WordWrap = 0
        $tr = $tf.TextRange
        $tr.Text = $text
        $tr.Font.Name = $Font
        $tr.Font.Size = $Size
        $tr.Font.Bold = [int]$Bold * -1
        $tr.Font.Italic = [int]$Italic * -1
        $tr.Font.Fill.ForeColor.RGB = $Rgb
    }

    $styles = @(@($false, $false), @($true, $false), @($false, $true), @($true, $true))
    $pairs = @(@('Lucida Console', 'Century'), @('Microsoft Sans Serif', 'Tahoma'))
    for ($s = 0; $s -lt 2; $s++) {
        $slide = $pres.Slides.Add($s + 1, 12)  # ppLayoutBlank
        for ($c = 0; $c -lt 2; $c++) {
            for ($i = 0; $i -lt 4; $i++) {
                Add-Box $slide (20 + 470 * $c) (30 + 110 * $i) $pairs[$s][$c] 24 `
                    $styles[$i][0] $styles[$i][1]
            }
        }
    }

    $slide = $pres.Slides.Add(3, 12)
    Add-Box $slide 20 20 'Century' 12 $true $false
    Add-Box $slide 20 60 'Century' 36 $true $false
    Add-Box $slide 20 130 'Century' 72 $true $false
    Add-Box $slide 20 260 'Century' 36 $true $false 255  # red (BGR)
    Add-Box $slide 20 340 'Lucida Console' 48 $true $true

    Save-Presentation $pres $PSScriptRoot
}
