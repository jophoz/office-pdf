# probe-text-inset: where Excel puts the origin of cell text against the
# cell's edges, by size and length. Calibri (Normal font, 11 pt) and Arial
# at 8 to 60 pt, "H", "HHHHHHHHHH" and "iiiiiiiiii" at each size, in column B
# (80 wide, so nothing overflows; column A 2 wide, so both fit the page):
# first all left-aligned, then the same rows right-aligned.
#
# Measures (docs/MEASUREMENTS.md, "Desenho das células"): the gap from the
# column's border (thin borders on every cell) to the first glyph's origin
# and from the last glyph's advance to the right border (mutool stext,
# pdf-probe ops for the borders).

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    $ws = $wb.Worksheets.Item(1)
    $ws.Columns('A').ColumnWidth = 2
    $ws.Columns('B').ColumnWidth = 80
    $script:row = 2
    foreach ($align in -4131, -4152) {  # xlLeft, xlRight
        foreach ($font in 'Calibri', 'Arial') {
            foreach ($size in 8, 11, 14, 20, 28, 40, 60) {
                foreach ($text in 'H', 'HHHHHHHHHH', 'iiiiiiiiii') {
                    $c = $ws.Range("B$script:row")
                    $c.Value2 = $text
                    $c.Font.Name = $font
                    $c.Font.Size = $size
                    $c.HorizontalAlignment = $align
                    $c.Borders.LineStyle = 1  # xlContinuous
                    $c.Borders.Weight = 2     # xlThin
                    $script:row++
                }
            }
        }
    }
    $ws.Rows("2:$script:row").AutoFit() | Out-Null

    Save-Workbook $wb $PSScriptRoot
}
