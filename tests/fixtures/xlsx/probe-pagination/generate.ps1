# probe-pagination: how Excel splits sheets into pages (X5). Normal font
# Calibri 11 (installed with every Office, unlike the cloud font Aptos
# Narrow that Excel LTSC replaces by Arial), A4, Excel's default margins. Every cell of a grid holds
# its own address, so the PDF's text says which cells each page got; thin
# borders show the cell edges.
#
# Sheets, in order:
# - Escala: A1:L70 at 70 %.
# - Ajuste: A1:P90 fit to 1 page wide, as many tall as needed.
# - Quebras: A1:J40, manual breaks before row 11 and column E, over then
#   down, centred horizontally and vertically.
# - Areas: print area B2:D5 and F8:H12 (two areas, one page each).
# - Titulos: A1:N100, rows 1:2 and column A repeated on every page,
#   landscape.
# - Cabecalho: A1:F120, header &L&A / &C bold 14 pt title / &R&F, footer
#   &CPágina &P de &N and &R&8 small text, custom header/footer margins.
# - Pares: A1:C150, different first page and odd/even footers, first page
#   number 5.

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
    foreach ($edge in 7, 8, 9, 10, 11, 12) {
        $b = $range.Borders.Item($edge)
        $b.LineStyle = 1
        $b.Weight = 2
    }
}

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    while ($wb.Worksheets.Count -lt 7) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    $names = 'Escala', 'Ajuste', 'Quebras', 'Areas', 'Titulos', 'Cabecalho', 'Pares'
    for ($i = 0; $i -lt 7; $i++) { $wb.Worksheets.Item($i + 1).Name = $names[$i] }

    $ws = $wb.Worksheets.Item('Escala')
    Fill-Grid $ws 70 12
    $ws.PageSetup.Zoom = 70

    $ws = $wb.Worksheets.Item('Ajuste')
    Fill-Grid $ws 90 16
    $ps = $ws.PageSetup
    $ps.Zoom = $false
    $ps.FitToPagesWide = 1
    $ps.FitToPagesTall = $false

    $ws = $wb.Worksheets.Item('Quebras')
    Fill-Grid $ws 40 10
    [void]$ws.HPageBreaks.Add($ws.Range('A11'))
    [void]$ws.VPageBreaks.Add($ws.Range('E1'))
    $ps = $ws.PageSetup
    $ps.Order = 2  # xlOverThenDown
    $ps.CenterHorizontally = $true
    $ps.CenterVertically = $true

    $ws = $wb.Worksheets.Item('Areas')
    Fill-Grid $ws 14 9
    Set-ComInvariant $ws.PageSetup 'PrintArea' '$B$2:$D$5,$F$8:$H$12'

    $ws = $wb.Worksheets.Item('Titulos')
    Fill-Grid $ws 100 14
    $ps = $ws.PageSetup
    Set-ComInvariant $ps 'PrintTitleRows' '$1:$2'
    Set-ComInvariant $ps 'PrintTitleColumns' '$A:$A'
    $ps.Orientation = 2  # xlLandscape

    $ws = $wb.Worksheets.Item('Cabecalho')
    Fill-Grid $ws 120 6
    $ps = $ws.PageSetup
    $ps.LeftHeader = '&A'
    $ps.CenterHeader = '&"Arial"&B&14Título do relatório'
    $ps.RightHeader = '&F'
    $ps.CenterFooter = 'Página &P de &N'
    $ps.RightFooter = '&8texto pequeno'
    $ps.HeaderMargin = $xl.InchesToPoints(0.5)
    $ps.FooterMargin = $xl.InchesToPoints(0.4)

    $ws = $wb.Worksheets.Item('Pares')
    Fill-Grid $ws 150 3
    $ps = $ws.PageSetup
    $ps.DifferentFirstPageHeaderFooter = $true
    $ps.OddAndEvenPagesHeaderFooter = $true
    $ps.FirstPage.CenterFooter.Text = 'primeira &P'
    $ps.CenterFooter = 'ímpar &P'
    $ps.EvenPage.CenterFooter.Text = 'par &P'
    $ps.LeftFooter = '&P/&N'
    $ps.FirstPageNumber = 5

    $wb.Worksheets.Item(1).Activate()
    Save-Workbook $wb $PSScriptRoot
}
