# probe-headings: printed row and column headings (PrintHeadings). Normal
# font Calibri 11, A4, default margins.
#
# Sheets, in order:
# - Simples: A1:D10 filled, headings only.
# - Grade: the same with gridlines.
# - Escala: the same with gridlines at 50 %.
# - Paginas: A1:L110 filled: headings on every page, 1 to 3 digits.
# - Mil: print area A995:C1005, 3 and 4 digits.
# - CemMil: print area Y99998:AB100002, 5 and 6 digits, two-letter columns.
# - Titulos: A1:N60, rows 1:2 and column A repeated, gridlines, landscape.
# - Centro: A1:D10, centred across and down.
# - Larguras: gridlines, column B 30 wide, C hidden, row 3 40 pt high, row 5
#   hidden, borders round and a fill under A1.
# - Ajuste: A1:L40 fit to one page wide.
# - Desenho: A1:D10 with a rectangle over B2:C4 and one over A1.
# - Milhar: print area A940:B1010: 3 digits on the first page, 4 on the next.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Fill-Grid($ws, [int]$rows, [int]$cols) {
    $data = New-Object 'object[,]' $rows, $cols
    for ($r = 0; $r -lt $rows; $r++) {
        for ($c = 0; $c -lt $cols; $c++) {
            $data[$r, $c] = [string][char](65 + $c) + ($r + 1)
        }
    }
    $range = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($rows, $cols))
    $range.Value2 = $data
}

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    $names = 'Simples', 'Grade', 'Escala', 'Paginas', 'Mil', 'CemMil', 'Titulos', 'Centro', 'Larguras', 'Ajuste', 'Desenho', 'Milhar'
    while ($wb.Worksheets.Count -lt $names.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    for ($i = 0; $i -lt $names.Count; $i++) {
        $wb.Worksheets.Item($i + 1).Name = $names[$i]
        $wb.Worksheets.Item($i + 1).PageSetup.PrintHeadings = $true
    }

    Fill-Grid $wb.Worksheets.Item('Simples') 10 4

    $ws = $wb.Worksheets.Item('Grade')
    Fill-Grid $ws 10 4
    $ws.PageSetup.PrintGridlines = $true

    $ws = $wb.Worksheets.Item('Escala')
    Fill-Grid $ws 10 4
    $ws.PageSetup.PrintGridlines = $true
    $ws.PageSetup.Zoom = 50

    Fill-Grid $wb.Worksheets.Item('Paginas') 110 12

    $ws = $wb.Worksheets.Item('Mil')
    Set-ComInvariant $ws.Range('A995:C1005') 'Value2' 'x'
    Set-ComInvariant $ws.PageSetup 'PrintArea' '$A$995:$C$1005'

    $ws = $wb.Worksheets.Item('CemMil')
    Set-ComInvariant $ws.Range('Y99998:AB100002') 'Value2' 'x'
    Set-ComInvariant $ws.PageSetup 'PrintArea' '$Y$99998:$AB$100002'

    $ws = $wb.Worksheets.Item('Titulos')
    Fill-Grid $ws 60 14
    $ps = $ws.PageSetup
    $ps.PrintGridlines = $true
    Set-ComInvariant $ps 'PrintTitleRows' '$1:$2'
    Set-ComInvariant $ps 'PrintTitleColumns' '$A:$A'
    $ps.Orientation = 2  # xlLandscape

    $ws = $wb.Worksheets.Item('Centro')
    Fill-Grid $ws 10 4
    $ws.PageSetup.CenterHorizontally = $true
    $ws.PageSetup.CenterVertically = $true

    $ws = $wb.Worksheets.Item('Larguras')
    Fill-Grid $ws 10 4
    $ws.Columns.Item(2).ColumnWidth = 30
    $ws.Columns.Item(3).Hidden = $true
    $ws.Rows.Item(3).RowHeight = 40
    $ws.Rows.Item(5).Hidden = $true
    $ws.Range('A1').Interior.Color = 0x99CCFF
    foreach ($edge in 7, 8, 9, 10) {
        $b = $ws.Range('A1:D10').Borders.Item($edge)
        $b.LineStyle = 1
        $b.Weight = -4138
        $b.Color = 255
    }
    $ws.PageSetup.PrintGridlines = $true

    $ws = $wb.Worksheets.Item('Ajuste')
    Fill-Grid $ws 40 12
    $ps = $ws.PageSetup
    $ps.Zoom = $false
    $ps.FitToPagesWide = 1
    $ps.FitToPagesTall = $false

    $ws = $wb.Worksheets.Item('Desenho')
    Fill-Grid $ws 10 4
    $r = $ws.Range('B2:C4')
    [void]$ws.Shapes.AddShape(1, $r.Left, $r.Top, $r.Width, $r.Height)
    [void]$ws.Shapes.AddShape(1, 0, 0, 30, 10)

    $ws = $wb.Worksheets.Item('Milhar')
    Set-ComInvariant $ws.Range('A940:B1010') 'Value2' 'x'
    Set-ComInvariant $ws.PageSetup 'PrintArea' '$A$940:$B$1010'

    $wb.Worksheets.Item(1).Activate()
    Save-Workbook $wb $PSScriptRoot
}
