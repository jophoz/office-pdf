# probe-east-asian-font: which font PowerPoint draws East Asian text in
# when the run names only a Latin font (Arial 24, the theme's ea typeface
# empty). Slide 1: one row per run language (ja-JP, ko-KR, zh-CN, zh-TW,
# en-US, pt-BR), one box per character between "x" marks: a Han
# ideograph (中), kana (あ), Hangul (한), a fullwidth letter (ａ), a CJK
# bracket (「) and a curly quote (“). Slide 2: an explicit ea typeface
# (MS Mincho, Malgun Gothic) under ja-JP and en-US.
#
# Measures (docs/MEASUREMENTS.md, "Fonte para o que falta"): the font of
# each character in the exported PDF (mutool stext) and the baselines.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$langs = @(('ja-JP', 1041), ('ko-KR', 1042), ('zh-CN', 2052), ('zh-TW', 1028), ('en-US', 1033), ('pt-BR', 1046))
$codes = @(0x4E2D, 0x3042, 0xD55C, 0xFF41, 0x300C, 0x201C)

function Add-Box($slide, $x, $y, $name, $text, $lang) {
    $tb = $slide.Shapes.AddTextbox(1, $x, $y, 140, 60)
    $tb.Name = $name
    $tf = $tb.TextFrame2
    $tf.WordWrap = 0
    $tf.AutoSize = 0
    $tr = $tf.TextRange
    $tr.Text = $text
    $tr.Font.Name = 'Arial'
    $tr.Font.Size = 24
    $tr.LanguageID = $lang
    $tr
}

Use-PowerPoint {
    param($pp)
    $pres = $pp.Presentations.Add(0)  # without a window
    $slide = $pres.Slides.Add(1, 12)  # ppLayoutBlank
    $row = 0
    foreach ($lang in $langs) {
        $col = 0
        foreach ($code in $codes) {
            $c = [char]::ConvertFromUtf32($code)
            [void](Add-Box $slide (20 + 155 * $col) (10 + 88 * $row) ('{0} U+{1:X4}' -f $lang[0], $code) "x${c}x" $lang[1])
            $col++
        }
        $row++
    }

    $slide = $pres.Slides.Add(2, 12)
    $col = 0
    foreach ($ea in 'MS Mincho', 'Malgun Gothic') {
        $row = 0
        foreach ($lang in $langs[0], $langs[4]) {
            $tr = Add-Box $slide (20 + 300 * $col) (10 + 88 * $row) ('{0} {1}' -f $ea, $lang[0]) "x$([char]0x4E2D)$([char]0x3042)x" $lang[1]
            $tr.Font.NameFarEast = $ea
            $row++
        }
        $col++
    }

    Save-Presentation $pres $PSScriptRoot
}
