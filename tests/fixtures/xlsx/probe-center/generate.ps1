# probe-center: where Excel puts a line of cell text left, centred and
# right aligned (the Normal font Calibri 11). One row per font and text
# (Calibri 11, Arial 11 and Arial 24; "i", "Centro", "Texto centralizado"
# and "Centro" with three trailing spaces),
# the text in B, C and D aligned left, centre and right in columns of
# width 10, then again in E, F and G of width 25. Thin borders on every
# cell give its edges. Sheet 2 centres "i" in columns of width 8 to 19.5;
# sheet 3 is sheet 1 printed at 50 %. Sheet 4 wraps (WrapText): per font,
# "Centro" (fits on one line), a sentence that wraps and "Linha um" /
# "Linha dois" (an explicit break), aligned as on sheet 1.
#
# Measures (docs/MEASUREMENTS.md, "Desenho das células"): the gaps between
# the text (pdf-probe ops, its width from the font) and the cell's edges
# (mutool trace).

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    $ws = $wb.Worksheets.Item(1)
    $ws.Columns('A').ColumnWidth = 2
    $ws.Range('B:D').ColumnWidth = 10
    $ws.Range('E:G').ColumnWidth = 25
    $row = 2
    foreach ($fs in ('Calibri', 11), ('Arial', 11), ('Arial', 24)) {
        foreach ($text in 'i', 'Centro', 'Texto centralizado', 'Centro   ') {
            $i = 0
            foreach ($halign in -4131, -4108, -4152, -4131, -4108, -4152) {  # xlLeft, xlCenter, xlRight
                $c = $ws.Cells($row, 2 + $i)
                $c.Value2 = $text
                $c.Font.Name = $fs[0]
                $c.Font.Size = $fs[1]
                $c.HorizontalAlignment = $halign
                $c.Borders.LineStyle = 1  # xlContinuous
                $c.Borders.Weight = 2     # xlThin
                $i++
            }
            $row++
        }
    }
    [void]$ws.Rows("2:$row").AutoFit()

    # Sheet 2: "i" centred in Calibri 11 and Arial 11 (rows 2 and 3) and
    # left aligned in Calibri (row 4), in columns of width 8 to 19.5 by 0.5.
    $ws2 = $wb.Worksheets.Add([Type]::Missing, $ws)
    $ws2.Columns('A').ColumnWidth = 2
    for ($i = 0; $i -lt 24; $i++) {
        $col = 2 + $i
        $ws2.Columns($col).ColumnWidth = 8 + 0.5 * $i
        $r = 2
        foreach ($fh in ('Calibri', -4108), ('Arial', -4108), ('Calibri', -4131)) {
            $c = $ws2.Cells($r, $col)
            $c.Value2 = 'i'
            $c.Font.Name = $fh[0]
            $c.Font.Size = 11
            $c.HorizontalAlignment = $fh[1]
            $c.Borders.LineStyle = 1
            $c.Borders.Weight = 2
            $r++
        }
    }

    # Sheet 3: sheet 1 printed at 50 %.
    $ws.Copy([Type]::Missing, $ws2)
    $ws3 = $wb.Worksheets.Item(3)
    $ws3.PageSetup.Zoom = 50

    # Sheet 4: wrapped text, laid out as sheet 1.
    $ws4 = $wb.Worksheets.Add([Type]::Missing, $ws3)
    $ws4.Columns('A').ColumnWidth = 2
    $ws4.Range('B:D').ColumnWidth = 10
    $ws4.Range('E:G').ColumnWidth = 25
    $row = 2
    foreach ($fs in ('Calibri', 11), ('Arial', 11), ('Arial', 24)) {
        foreach ($text in 'Centro', 'Texto com várias palavras que quebra em linhas', "Linha um`nLinha dois") {
            $i = 0
            foreach ($halign in -4131, -4108, -4152, -4131, -4108, -4152) {
                $c = $ws4.Cells($row, 2 + $i)
                $c.Value2 = $text
                $c.WrapText = $true
                $c.Font.Name = $fs[0]
                $c.Font.Size = $fs[1]
                $c.HorizontalAlignment = $halign
                $c.Borders.LineStyle = 1
                $c.Borders.Weight = 2
                $i++
            }
            $row++
        }
    }
    [void]$ws4.Rows("2:$row").AutoFit()

    Save-Workbook $wb $PSScriptRoot
}
