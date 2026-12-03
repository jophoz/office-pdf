# probe-print-gridlines: printed gridlines (PrintGridlines). Normal font
# Calibri 11, A4, default margins.
#
# Sheets, in order:
# - Simples: A1:D10 filled, gridlines printed.
# - Bordas: A1:D10 filled, a thick red border round B2:C4 and a fill on
#   C6:D8, gridlines printed.
# - Esparsa: values only in B2 and E20; gridlines printed.
# - Escala: A1:D10 filled at 50 % zoom, gridlines printed.
# - Mesclada: A1:D10 filled, B2:C4 merged, gridlines printed.
# - Larguras: A1:D10 filled, column B 30 wide, row 3 40 pt high, column C
#   hidden, gridlines printed.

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
    $names = 'Simples', 'Bordas', 'Esparsa', 'Escala', 'Mesclada', 'Larguras'
    while ($wb.Worksheets.Count -lt $names.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    for ($i = 0; $i -lt $names.Count; $i++) { $wb.Worksheets.Item($i + 1).Name = $names[$i] }

    $ws = $wb.Worksheets.Item('Simples')
    Fill-Grid $ws 10 4
    $ws.PageSetup.PrintGridlines = $true

    $ws = $wb.Worksheets.Item('Bordas')
    Fill-Grid $ws 10 4
    foreach ($edge in 7, 8, 9, 10) {
        $b = $ws.Range('B2:C4').Borders.Item($edge)
        $b.LineStyle = 1
        $b.Weight = -4138
        $b.Color = 255
    }
    $ws.Range('C6:D8').Interior.Color = 0x99CCFF
    $ws.PageSetup.PrintGridlines = $true

    $ws = $wb.Worksheets.Item('Esparsa')
    Set-ComInvariant $ws.Range('B2') 'Value2' 'b2'
    Set-ComInvariant $ws.Range('E20') 'Value2' 'e20'
    $ws.PageSetup.PrintGridlines = $true

    $ws = $wb.Worksheets.Item('Escala')
    Fill-Grid $ws 10 4
    $ws.PageSetup.Zoom = 50
    $ws.PageSetup.PrintGridlines = $true

    $ws = $wb.Worksheets.Item('Mesclada')
    Fill-Grid $ws 10 4
    [void]$ws.Range('B2:C4').Merge()
    $ws.PageSetup.PrintGridlines = $true

    $ws = $wb.Worksheets.Item('Larguras')
    Fill-Grid $ws 10 4
    $ws.Columns.Item(2).ColumnWidth = 30
    $ws.Rows.Item(3).RowHeight = 40
    $ws.Columns.Item(3).Hidden = $true
    $ws.PageSetup.PrintGridlines = $true

    $wb.Worksheets.Item(1).Activate()
    Save-Workbook $wb $PSScriptRoot
}
