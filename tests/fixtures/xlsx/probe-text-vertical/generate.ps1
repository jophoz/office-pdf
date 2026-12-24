# probe-text-vertical: where Excel puts the baseline of one line of cell
# text in a row of fixed height. Every row is 90 pt; one font and size per
# row (Calibri, the Normal font at 11 pt, and Arial at 8 to 60 pt), "Hg" in
# B aligned to the bottom, in C to the middle and in D to the top. Thin
# borders on every cell.
#
# Measures (docs/MEASUREMENTS.md, "Desenho das células"): the baseline
# against the row's bottom and top borders, by font and size, with the row
# height out of the picture (mutool trace for the borders, pdf-probe ops for
# the text).

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    $ws = $wb.Worksheets.Item(1)
    $ws.Columns('A').ColumnWidth = 2
    $ws.Range('B:D').ColumnWidth = 22
    $row = 2
    foreach ($font in 'Calibri', 'Arial') {
        foreach ($size in 8, 11, 14, 20, 28, 40, 60) {
            $ws.Rows($row).RowHeight = 90
            $i = 0
            foreach ($valign in -4107, -4108, -4160) {  # xlBottom, xlCenter, xlTop
                $c = $ws.Cells($row, 2 + $i)
                $c.Value2 = 'Hg'
                $c.Font.Name = $font
                $c.Font.Size = $size
                $c.VerticalAlignment = $valign
                $c.Borders.LineStyle = 1  # xlContinuous
                $c.Borders.Weight = 2     # xlThin
                $i++
            }
            $row++
        }
    }

    Save-Workbook $wb $PSScriptRoot
}
