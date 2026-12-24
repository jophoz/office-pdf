# probe-advance-grid: where PowerPoint puts each glyph of a line, against
# the font's unhinted advances. One box per font and size, wrap and
# kerning off, margins zero: Arial, Calibri and Times New Roman at 7, 9,
# 11, 13.5, 18 and 24 pt. Runs of narrow and wide letters ("iiiiiiiiii",
# "mmmmmmmmmm") let a per-glyph rounding add up.
#
# Measures (docs/MEASUREMENTS.md, "Avanços no PowerPoint"): the glyph
# origins in the exported PDF (mutool stext) against the sums of the
# advances, ideal and rounded to device grids.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$text = 'iiiiiiiiii mmmmmmmmmm The quick brown fox jumps over the lazy dog 0123456789'

Use-PowerPoint {
    param($pp)
    $pres = $pp.Presentations.Add(0)  # without a window
    $slide = $pres.Slides.Add(1, 12)  # ppLayoutBlank
    $y = 6
    foreach ($size in 7, 9, 11, 13.5, 18, 24) {
        foreach ($font in 'Arial', 'Calibri', 'Times New Roman') {
            $tb = $slide.Shapes.AddTextbox(1, 8, $y, 940, $size * 1.3)
            $tb.Name = "$font $size"
            $tf = $tb.TextFrame2
            $tf.AutoSize = 0  # msoAutoSizeNone
            $tf.WordWrap = 0
            $tf.MarginLeft = 0; $tf.MarginRight = 0; $tf.MarginTop = 0; $tf.MarginBottom = 0
            $tr = $tf.TextRange
            $tr.Text = $text
            $tr.Font.Name = $font
            $tr.Font.Size = [single]$size
            $tr.Font.Kerning = 0
            $y += $size * 1.3 + 2
        }
    }

    Save-Presentation $pres $PSScriptRoot
}
