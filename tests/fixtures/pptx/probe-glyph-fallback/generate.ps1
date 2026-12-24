# probe-glyph-fallback: which font PowerPoint draws a character in when
# the run's font lacks it. One box per font (Arial, Calibri, Times New
# Roman), each with the same characters, every one between "x" marks:
# general punctuation and symbols (‐ ‒ ‱ ⁎ ⇒ ∀ ≈ ⌘), geometric shapes and
# dingbats (● ◆ ■ ★ ☑ ✓ ✔ ❖ ➢), letters from other scripts (Ω ж א ب ก),
# CJK (中 日 한) and an emoji (😀).
#
# Slide 2 has one box per character, "x" and the character in Arial 24
# (a plain "x" first), for where each fallback puts the baseline.
#
# Measures (docs/MEASUREMENTS.md, "Fonte para o que falta"): the font of
# each character in the exported PDF (mutool stext) and the baselines.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$codes = @(0x2010, 0x2012, 0x2031, 0x204E, 0x21D2, 0x2200, 0x2248, 0x2318,
    0x25CF, 0x25C6, 0x25A0, 0x2605, 0x2611, 0x2713, 0x2714, 0x2756, 0x27A2,
    0x03A9, 0x0436, 0x05D0, 0x0628, 0x0E01, 0x4E2D, 0x65E5, 0xD55C, 0x1F600)
$text = 'x' + (($codes | ForEach-Object { [char]::ConvertFromUtf32($_) }) -join 'x') + 'x'

Use-PowerPoint {
    param($pp)
    $pres = $pp.Presentations.Add(0)  # without a window
    $slide = $pres.Slides.Add(1, 12)  # ppLayoutBlank
    $y = 20
    foreach ($font in 'Arial', 'Calibri', 'Times New Roman') {
        $tb = $slide.Shapes.AddTextbox(1, 20, $y, 900, 60)
        $tb.Name = $font
        $tf = $tb.TextFrame2
        $tf.WordWrap = 0
        $tr = $tf.TextRange
        $tr.Text = $text
        $tr.Font.Name = $font
        $tr.Font.NameComplexScript = $font
        $tr.Font.NameFarEast = $font
        $tr.Font.Size = 24
        $y += 80
    }

    # Slide 2: "x" and one character per box (Arial 24, plain "x" first),
    # to tell which fallback moves the line.
    $slide = $pres.Slides.Add(2, 12)
    $i = 0
    foreach ($code in @(0x78) + $codes) {
        $tb = $slide.Shapes.AddTextbox(1, 20 + 180 * ($i % 5), 10 + 90 * [math]::Floor($i / 5), 150, 60)
        $tb.Name = ('x U+{0:X4}' -f $code)
        $tf = $tb.TextFrame2
        $tf.WordWrap = 0
        $tr = $tf.TextRange
        $tr.Text = 'x' + [char]::ConvertFromUtf32($code)
        $tr.Font.Name = 'Arial'
        $tr.Font.Size = 24
        $i++
    }

    Save-Presentation $pres $PSScriptRoot
}
