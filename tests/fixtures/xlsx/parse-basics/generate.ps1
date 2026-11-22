# parse-basics: a workbook with what the reader (X1) covers, written by
# Excel itself, for crates/xlsx/tests/fixtures.rs.
#
# - sheet "Dados": a bold header with a solid theme fill and thin borders,
#   text, numbers in "#,##0.00", a formula, a date, a boolean, an error, a
#   rich-text cell, a merge A8:D9, column B 15 wide, column F hidden, row 5
#   30 pt, row 7 hidden; A4 landscape fitted one page wide, centred, 0.5"
#   left margin, header and footer, print area A1:E9, title row 1 and a
#   manual break before row 6
# - sheet "Oculta": hidden
# - sheet "It's": a quoted name in its print area
# - workbook name "Taxa" = Dados!$C$2

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    while ($wb.Worksheets.Count -lt 3) { $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) | Out-Null }
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = 'Dados'

    $ws.Range('A1:E1').Value2 = [object[]]@('Produto', 'Qtd', 'Preço', 'Total', 'Data')
    $head = $ws.Range('A1:E1')
    $head.Font.Bold = $true
    $head.Interior.ThemeColor = 5  # xlThemeColorAccent1
    $head.Interior.TintAndShade = 0.4
    $head.Borders.LineStyle = 1    # xlContinuous
    $head.Borders.Weight = 2       # xlThin

    $rows = @(@('Caneta', 10, 2.5), @('Caderno', 3, 18.9), @('Mochila', 1, 149.99))
    for ($i = 0; $i -lt 3; $i++) {
        $r = $i + 2
        $ws.Cells.Item($r, 1).Value2 = [string]$rows[$i][0]
        $ws.Cells.Item($r, 2).Value2 = [double]$rows[$i][1]
        $ws.Cells.Item($r, 3).Value2 = [double]$rows[$i][2]
        $ws.Cells.Item($r, 4).Formula = "=B$r*C$r"
    }
    Set-ComInvariant $ws.Range('C2:D4') 'NumberFormat' '#,##0.00'
    $ws.Range('E2').Value2 = 45678
    Set-ComInvariant $ws.Range('E2') 'NumberFormat' 'dd/mm/yyyy'
    $ws.Range('E3').Value2 = $true
    $ws.Range('E4').Formula = '=1/0'

    $ws.Range('A6').Value2 = 'Total geral'
    $ws.Range('A6').Characters(7, 5).Font.Bold = $true
    $ws.Range('A6').Characters(7, 5).Font.Color = 255  # red (BGR)

    $ws.Range('A8:D9').Merge()
    $ws.Range('A8').Value2 = 'Mesclada'
    $ws.Range('A8').HorizontalAlignment = -4108  # xlCenter

    $ws.Columns('B').ColumnWidth = 15
    $ws.Columns('F').Hidden = $true
    $ws.Rows(5).RowHeight = 30
    $ws.Rows(7).Hidden = $true

    $ws.HPageBreaks.Add($ws.Range('A6')) | Out-Null

    $xl.PrintCommunication = $false
    $ps = $ws.PageSetup
    $ps.Orientation = 2  # xlLandscape
    $ps.PaperSize = 9    # xlPaperA4
    $ps.Zoom = $false
    $ps.FitToPagesWide = 1
    $ps.FitToPagesTall = $false
    $ps.CenterHorizontally = $true
    $ps.LeftMargin = $xl.InchesToPoints(0.5)
    $ps.CenterHeader = '&A'
    $ps.CenterFooter = 'Página &P de &N'
    $ps.PrintArea = '$A$1:$E$9'
    $ps.PrintTitleRows = '$1:$1'
    $xl.PrintCommunication = $true

    $hidden = $wb.Worksheets.Item(2)
    $hidden.Name = 'Oculta'
    $hidden.Range('A1').Value2 = 'escondida'
    $hidden.Visible = 0  # xlSheetHidden

    $quoted = $wb.Worksheets.Item(3)
    $quoted.Name = "It's"
    $quoted.Range('B2').Value2 = 'aspas'
    $quoted.PageSetup.PrintArea = '$B$2:$C$3'

    $wb.Names.Add('Taxa', '=Dados!$C$2') | Out-Null
    $ws.Activate()

    Save-Workbook $wb $PSScriptRoot
}
