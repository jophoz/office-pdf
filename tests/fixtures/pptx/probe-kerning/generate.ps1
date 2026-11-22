# probe-kerning: when PowerPoint kerns text-box text. Font2.Kerning is the
# size from which pairs are kerned (a:rPr kern, in hundredths of a point;
# 0 turns kerning off). The same string, full of kerned pairs (AV, VA, To,
# WA, AT), in Calibri unless named.
#
# Measures (docs/MEASUREMENTS.md, "Kerning"): the gap between each glyph's
# advance and the next glyph's origin in the exported PDF (mutool stext).
# - box 1: a text box as PowerPoint makes it, kerning untouched (24 pt)
# - boxes 2-7: kerning from 0 (off), 12 pt at 24 and at 10 pt, 24 pt at
#   24 pt (equal), 30 pt at 24 pt (below) and at 40 pt
# - box 8: Arial, kerning untouched (24 pt)

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$text = 'AVATAR Tomorrow, WAVE'

Use-PowerPoint {
    param($pp)
    $pres = $pp.Presentations.Add(0)  # without a window
    $slide = $pres.Slides.Add(1, 12)  # ppLayoutBlank
    $script:top = 10

    function Add-Box([string]$Name, [double]$Size, $Kerning, [string]$Font = 'Calibri') {
        $tb = $slide.Shapes.AddTextbox(1, 10, $script:top, 900, 50)
        $tb.Name = $Name
        $tf = $tb.TextFrame2
        $tf.WordWrap = 0
        $tr = $tf.TextRange
        $tr.Text = $text
        $tr.Font.Name = $Font
        $tr.Font.Size = $Size
        if ($null -ne $Kerning) { $tr.Font.Kerning = [double]$Kerning }
        $script:top += $Size * 1.2 + 14
    }

    Add-Box 'default 24' 24 $null
    Add-Box 'kern 0 at 24' 24 0
    Add-Box 'kern 12 at 24' 24 12
    Add-Box 'kern 12 at 10' 10 12
    Add-Box 'kern 24 at 24' 24 24
    Add-Box 'kern 30 at 24' 24 30
    Add-Box 'kern 30 at 40' 40 30
    Add-Box 'Arial default 24' 24 $null 'Arial'

    Save-Presentation $pres $PSScriptRoot
}
