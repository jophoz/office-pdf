# probe-glyph-fallback: which font Excel draws a character in when the
# cell's font lacks it. Normal font Calibri 11; column B in Arial, C in
# Calibri and D in Times New Roman, all at 14 pt; one row per character,
# "x" + the character + "x": general punctuation and symbols (‐ ‒ ‱ ⁎ ⇒
# ∀ ≈ ⌘), geometric shapes and dingbats (● ◆ ■ ★ ☑ ✓ ✔ ❖ ➢), letters
# from other scripts (Ω ж א ب ก), CJK (中 日 한) and an emoji (😀).
#
# Measures (docs/MEASUREMENTS.md, "Fonte para o que falta"): the font of
# each character in the printed PDF (mutool stext) and the baselines.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$codes = @(0x2010, 0x2012, 0x2031, 0x204E, 0x21D2, 0x2200, 0x2248, 0x2318,
    0x25CF, 0x25C6, 0x25A0, 0x2605, 0x2611, 0x2713, 0x2714, 0x2756, 0x27A2,
    0x03A9, 0x0436, 0x05D0, 0x0628, 0x0E01, 0x4E2D, 0x65E5, 0xD55C, 0x1F600)

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    $ws = $wb.Worksheets.Item(1)
    $ws.Columns('A').ColumnWidth = 2
    $ws.Range('B:D').ColumnWidth = 12
    $row = 2
    foreach ($code in $codes) {
        $col = 2
        foreach ($font in 'Arial', 'Calibri', 'Times New Roman') {
            $c = $ws.Cells($row, $col)
            $c.Value2 = 'x' + [char]::ConvertFromUtf32($code) + 'x'
            $c.Font.Name = $font
            $c.Font.Size = 14
            $col++
        }
        $row++
    }

    Save-Workbook $wb $PSScriptRoot
}
