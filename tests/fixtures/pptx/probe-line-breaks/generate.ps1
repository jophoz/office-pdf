# probe-line-breaks: where PowerPoint may break a line around punctuation
# and symbols (Arial 14, margins zero, autofit off). Each case is the text
# "xx " + before + c + after, where c is the character under test, in
# two boxes:
# - one as wide as "xx " + before + c (plus 1 pt): its first line ends
#   after c if PowerPoint may break after c, else after "xx";
# - one as wide as "xx " + before (plus 1 pt): its first line ends before
#   c if PowerPoint may break before c, else after "xx".
# Slide 1 puts letters around c ("aaaa", "bbbb"), slide 2 digits ("1234",
# "5678"). The widths come from PowerPoint itself (BoundWidth on one line).
# The shape names give the case.
#
# Measures (docs/MEASUREMENTS.md, "Quebra de linha no PowerPoint"): the
# break opportunities against UAX #14.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$chars = @(
    0x2F, 0x5C, 0x2D, 0x2010, 0x2013, 0x2014, 0x2B, 0x3D, 0x25, 0x28, 0x29,
    0x5B, 0x5D, 0x7B, 0x7D, 0x2E, 0x2C, 0x3A, 0x3B, 0x21, 0x3F, 0x26, 0x5F,
    0x7C, 0x40, 0x23, 0x2A, 0x22, 0x27, 0x2019, 0xAB, 0xBB, 0x24, 0x20AC,
    0xB0, 0x7E, 0x3C, 0x3E, 0xB7, 0x2026
)

Use-PowerPoint {
    param($pp)
    $pres = $pp.Presentations.Add(0)  # without a window
    $contexts = @(@('aaaa', 'bbbb'), @('1234', '5678'))
    for ($s = 0; $s -lt 2; $s++) {
        $slide = $pres.Slides.Add($s + 1, 12)  # ppLayoutBlank
        $before, $after = $contexts[$s]
        $i = 0
        foreach ($code in $chars) {
            $c = [string][char]$code
            $text = "xx $before$c$after"
            foreach ($test in 'after', 'before') {
                $col = $i % 8
                $row = [math]::Floor($i / 8)
                $tb = $slide.Shapes.AddTextbox(1, 10 + 118 * $col, 8 + 53 * $row, 200, 40)
                $tb.Name = ('{0} U+{1:X4}' -f $test, $code)
                $tf = $tb.TextFrame2
                $tf.AutoSize = 0  # msoAutoSizeNone
                $tf.WordWrap = 0
                $tf.MarginLeft = 0; $tf.MarginRight = 0; $tf.MarginTop = 0; $tf.MarginBottom = 0
                $tr = $tf.TextRange
                $tr.Text = $text
                $tr.Font.Name = 'Arial'
                $tr.Font.Size = 14
                $n = 3 + $before.Length + $(if ($test -eq 'after') { 1 } else { 0 })
                $width = $tr.Characters(1, $n).BoundWidth
                $tf.WordWrap = -1
                $tb.Width = $width + 1
                $i++
            }
        }
    }

    Save-Presentation $pres $PSScriptRoot
}
