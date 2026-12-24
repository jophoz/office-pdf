# probe-fallback-line: how a character drawn by a fallback face changes
# the line it sits on. Each box holds three paragraphs, "x", "x" plus the
# character and "x", so the steps between the baselines give the middle
# line's ascent and descent. Rows: no fallback, Cambria Math (⇒), Sans
# Serif Collection (‱), Segoe UI Symbol (★), Yu Gothic (日) and Malgun
# Gothic (한). Slide 1 has Arial, Calibri and Times New Roman at 24 pt;
# slide 2 Arial at 12, 18 and 36 pt. Slide 3 puts the character on the
# first line ("x" plus it, then "x"), and alone ("x" after it), Arial 24;
# slide 4 tells whether the line or the run moves.
#
# Measures (docs/MEASUREMENTS.md, "Fonte para o que falta"): the
# baselines in the exported PDF (pdf-probe ops).

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$codes = @(0x78, 0x21D2, 0x2031, 0x2605, 0x65E5, 0xD55C)

function Add-Box($slide, $x, $y, $w, $h, $name, $text, $font, $size) {
    $tb = $slide.Shapes.AddTextbox(1, $x, $y, $w, $h)
    $tb.Name = $name
    $tf = $tb.TextFrame2
    $tf.WordWrap = 0
    $tf.AutoSize = 0
    $tr = $tf.TextRange
    $tr.Text = $text
    $tr.Font.Name = $font
    $tr.Font.Size = [single]$size
}

Use-PowerPoint {
    param($pp)
    $pres = $pp.Presentations.Add(0)  # without a window
    $columns = @(
        @(@(('Arial', 24), ('Calibri', 24), ('Times New Roman', 24)), 80),
        @(@(('Arial', 12), ('Arial', 18), ('Arial', 36)), 86)
    )
    $n = 1
    foreach ($col in $columns) {
        $slide = $pres.Slides.Add($n, 12)  # ppLayoutBlank
        $j = 0
        foreach ($fs in $col[0]) {
            $i = 0
            foreach ($code in $codes) {
                $c = [char]::ConvertFromUtf32($code)
                Add-Box $slide (20 + 300 * $j + 150 * ($i % 2)) (5 + $col[1] * [math]::Floor($i / 2) + 270 * 0) 140 ($col[1] - 4) `
                    ('{0} {1} U+{2:X4}' -f $fs[0], $fs[1], $code) "x`rx$c`rx" $fs[0] $fs[1]
                $i++
            }
            $j++
        }
        $n++
    }

    $slide = $pres.Slides.Add(3, 12)
    $i = 0
    foreach ($code in $codes) {
        $c = [char]::ConvertFromUtf32($code)
        Add-Box $slide (20 + 150 * $i) 20 140 100 ('first U+{0:X4}' -f $code) "x$c`rx" 'Arial' 24
        Add-Box $slide (20 + 150 * $i) 200 140 100 ('alone U+{0:X4}' -f $code) "$c`rx" 'Arial' 24
        $i++
    }

    # Slide 4, Arial 24: whether the line or the run moves. "xxx xxx ‱"
    # wraps the ‱ to a second line; "x‱" with the ‱ in a run of its own
    # (red); "x" at 36 pt then "x‱" at 18 pt in one line. Each box ends
    # with a paragraph "x".
    $slide = $pres.Slides.Add(4, 12)
    $pm = [char]0x2031
    Add-Box $slide 20 20 100 200 'wrap' "xxx xxx $pm`rx" 'Arial' 24
    $pres.Slides(4).Shapes('wrap').TextFrame2.WordWrap = -1
    Add-Box $slide 200 20 140 200 'own run' "x$pm`rx" 'Arial' 24
    $pres.Slides(4).Shapes('own run').TextFrame2.TextRange.Characters(2, 1).Font.Fill.ForeColor.RGB = 255
    Add-Box $slide 380 20 140 200 'two sizes' "xx$pm`rx" 'Arial' 18
    $pres.Slides(4).Shapes('two sizes').TextFrame2.TextRange.Characters(1, 1).Font.Size = 36
    Add-Box $slide 560 20 140 200 'two sizes plain' "xxx`rx" 'Arial' 18
    $pres.Slides(4).Shapes('two sizes plain').TextFrame2.TextRange.Characters(1, 1).Font.Size = 36

    Save-Presentation $pres $PSScriptRoot
}
