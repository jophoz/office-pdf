# probe-kerning: whether Excel kerns cell text. The same string, full of
# kerned pairs (AV, VA, To, WA, AT), in Calibri and Arial at three sizes.
#
# Measures (docs/MEASUREMENTS.md, "Kerning"): the gap between each glyph's
# advance and the next glyph's origin in the exported PDF (mutool stext).

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$text = 'AVATAR Tomorrow, WAVE'

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Columns('B').ColumnWidth = 80
    $row = 2
    foreach ($font in 'Calibri', 'Arial') {
        foreach ($size in 11, 24, 40) {
            $c = $ws.Range("B$row")
            $c.Value2 = $text
            $c.Font.Name = $font
            $c.Font.Size = $size
            $c.HorizontalAlignment = -4131  # xlLeft
            $row++
        }
    }
    $ws.Rows("2:$row").AutoFit() | Out-Null

    Save-Workbook $wb $PSScriptRoot
}
