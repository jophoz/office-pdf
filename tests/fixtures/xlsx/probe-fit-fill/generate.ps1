# probe-fit-fill: shrinkToFit, fill and centerContinuous as Excel prints
# them (the Normal font Calibri 11; thin borders give the cells' edges
# where noted).
#
# Sheet "Reduzir": ShrinkToFit in columns of width 10 (B:D) and 25 (E:G),
# aligned left, centre and right; per font (Calibri 11, Arial 11,
# Calibri 20) the texts "Curto", "Texto um pouco longo", "Um texto bem
# mais longo que a coluna inteira" and the number 1234567,891 (General).
# Row 15 onward: shrink with WrapText (wrap wins), shrink with indent 2,
# and shrink in a row of 40 pt aligned top, centre and bottom. Rows 19
# and 20: indent 1 and 2 in Arial 11 and Calibri 20, not shrunk.
#
# Sheet "Preencher": HorizontalAlignment xlFill in B (width 10) and E
# (width 25): "ab", "-", "x ", "Texto mais longo que a coluna", the number
# 12 and an empty right neighbour; with and without borders.
#
# Sheet "Continuo": xlCenterAcrossSelection: a title in B with C:E empty
# and centred across; a title wider than B:E; B and D both filled (each
# centres over its own run); a run broken by a cell aligned General; a run
# with borders; and Arial 16.
#
# Measures (docs/MEASUREMENTS.md, "Ajustar, preencher e centralizar"):
# the size and place of the text (pdf-probe ops) against the cell edges.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

# Strings and numbers go through separate call sites: PowerShell's COM
# binder keeps the first value's type for a site.
function Set-Value($c, $v) {
    if ($v -is [string]) { $c.Value2 = $v } else { $c.Value2 = [double]$v }
}

function Set-Box($c) {
    $c.Borders.LineStyle = 1  # xlContinuous
    $c.Borders.Weight = 2     # xlThin
}

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)

    # Sheet 1: shrink to fit.
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = 'Reduzir'
    $ws.Columns('A').ColumnWidth = 2
    $ws.Range('B:D').ColumnWidth = 10
    $ws.Range('E:G').ColumnWidth = 25
    $row = 2
    foreach ($fs in ('Calibri', 11), ('Arial', 11), ('Calibri', 20)) {
        foreach ($text in 'Curto', 'Texto um pouco longo', 'Um texto bem mais longo que a coluna inteira', 1234567.891) {
            $i = 0
            foreach ($halign in -4131, -4108, -4152, -4131, -4108, -4152) {  # xlLeft, xlCenter, xlRight
                $c = $ws.Cells($row, 2 + $i)
                Set-Value $c $text
                $c.Font.Name = $fs[0]
                $c.Font.Size = $fs[1]
                $c.HorizontalAlignment = $halign
                $c.ShrinkToFit = $true
                Set-Box $c
                $i++
            }
            $row++
        }
    }
    $long = 'Um texto bem mais longo que a coluna inteira'
    # Row 15: wrap and shrink together.
    $row = 15
    for ($i = 0; $i -lt 3; $i++) {
        $c = $ws.Cells($row, 2 + $i)
        $c.Value2 = $long
        $c.WrapText = $true
        $c.ShrinkToFit = $true
        Set-Box $c
    }
    # Row 16: indent 2, left and right.
    $row = 16
    foreach ($p in (2, -4131), (3, -4152), (5, -4131), (6, -4152)) {
        $c = $ws.Cells($row, $p[0])
        $c.Value2 = 'Texto um pouco longo'
        $c.HorizontalAlignment = $p[1]
        $c.IndentLevel = 2
        $c.ShrinkToFit = $true
        Set-Box $c
    }
    # Row 17: a tall row, aligned top, centre and bottom.
    $row = 17
    $ws.Rows($row).RowHeight = 40
    $i = 0
    foreach ($valign in -4160, -4108, -4107) {  # xlTop, xlCenter, xlBottom
        $c = $ws.Cells($row, 2 + $i)
        $c.Value2 = $long
        $c.VerticalAlignment = $valign
        $c.ShrinkToFit = $true
        Set-Box $c
        $i++
    }

    # Row 19: indent 1 and 2 without shrinking, in Arial 11 and Calibri 20
    # (the Normal font is Calibri 11), left aligned in E and F.
    $row = 19
    foreach ($fs in ('Arial', 11), ('Calibri', 20)) {
        foreach ($p in (5, 1), (6, 2)) {
            $c = $ws.Cells($row, $p[0])
            $c.Value2 = 'Recuo'
            $c.Font.Name = $fs[0]
            $c.Font.Size = $fs[1]
            $c.HorizontalAlignment = -4131
            $c.IndentLevel = $p[1]
            Set-Box $c
        }
        $row++
    }
    [void]$ws.Rows('19:20').AutoFit()

    # Sheet 2: fill.
    $ws2 = $wb.Worksheets.Add([Type]::Missing, $ws)
    $ws2.Name = 'Preencher'
    $ws2.Columns('A').ColumnWidth = 2
    $ws2.Columns('B').ColumnWidth = 10
    $ws2.Range('C:D').ColumnWidth = 6
    $ws2.Columns('E').ColumnWidth = 25
    $row = 2
    foreach ($fs in ('Calibri', 11), ('Arial', 11)) {
        foreach ($text in 'ab', '-', 'x ', 'Texto mais longo que a coluna', 12) {
            foreach ($col in 2, 5) {
                $c = $ws2.Cells($row, $col)
                Set-Value $c $text
                $c.Font.Name = $fs[0]
                $c.Font.Size = $fs[1]
                $c.HorizontalAlignment = 5  # xlFill
                if ($row % 2 -eq 0) { Set-Box $c }
            }
            $row++
        }
    }

    # Sheet 3: centre across selection.
    $ws3 = $wb.Worksheets.Add([Type]::Missing, $ws2)
    $ws3.Name = 'Continuo'
    $ws3.Columns('A').ColumnWidth = 2
    $ws3.Range('B:G').ColumnWidth = 10
    # Row 2: a title over B:E.
    $ws3.Range('B2:E2').HorizontalAlignment = 7  # xlCenterAcrossSelection
    $ws3.Range('B2').Value2 = 'Título centralizado'
    # Row 3: a title wider than B:E.
    $ws3.Range('B3:E3').HorizontalAlignment = 7
    $ws3.Range('B3').Value2 = 'Um título muito mais largo que as quatro colunas juntas, que passa delas'
    # Row 4: B and D filled: each over its own run.
    $ws3.Range('B4:G4').HorizontalAlignment = 7
    $ws3.Range('B4').Value2 = 'Primeiro'
    $ws3.Range('D4').Value2 = 'Segundo'
    # Row 5: the run stops at a cell aligned General (E).
    $ws3.Range('B5:D5').HorizontalAlignment = 7
    $ws3.Range('F5:G5').HorizontalAlignment = 7
    $ws3.Range('B5').Value2 = 'Até D'
    # Row 6: with borders round each cell.
    $ws3.Range('B6:E6').HorizontalAlignment = 7
    $ws3.Range('B6').Value2 = 'Com bordas'
    foreach ($col in 2..5) { Set-Box $ws3.Cells(6, $col) }
    # Row 7: Arial 16 over B:G.
    $ws3.Range('B7:G7').HorizontalAlignment = 7
    $ws3.Range('B7').Value2 = 'Arial 16'
    $ws3.Range('B7').Font.Name = 'Arial'
    $ws3.Range('B7').Font.Size = 16
    # Row 8: the text in C, B empty: the run starts at the text.
    $ws3.Range('B8:E8').HorizontalAlignment = 7
    $ws3.Range('C8').Value2 = 'De C a E'
    # Row 9: a number.
    $ws3.Range('B9:D9').HorizontalAlignment = 7
    $ws3.Range('B9').Value2 = 42
    [void]$ws3.Rows('2:9').AutoFit()

    Save-Workbook $wb $PSScriptRoot
}
