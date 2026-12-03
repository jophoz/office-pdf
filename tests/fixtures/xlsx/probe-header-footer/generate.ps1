# probe-header-footer: where Excel prints headers and footers (X5). Normal
# font Calibri 11, A4, default margins unless said. Each sheet is a small
# bordered grid (A1:C5) with one page, unless said.
#
# Sheets, in order:
# - Primeira: different first page: first header "primeira", odd header
#   "ímpar"; two pages (A1:C80).
# - Tamanhos: header and footer margins 0.5"; left/centre/right sections
#   at 8, 11 and 20 pt, in header and footer.
# - Linhas: two-line centre header, three-line centre footer.
# - Fontes: Arial 10, Times New Roman 12 bold, Calibri underlined and
#   struck, red text and "&&".
# - Escala: 50 % zoom; the header scales with the document (default).
# - NaoEscala: 50 % zoom, scaleWithDoc off.
# - Margens: left margin 2", right 1.5"; left and right sections aligned
#   with the margins (default).
# - Pagina: the same margins, alignWithMargins off.
# - Segunda: different first page on a sheet that does not start the
#   print job.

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
    $names = 'Primeira', 'Tamanhos', 'Linhas', 'Fontes', 'Escala', 'NaoEscala', 'Margens', 'Pagina', 'Segunda'
    while ($wb.Worksheets.Count -lt $names.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    for ($i = 0; $i -lt $names.Count; $i++) { $wb.Worksheets.Item($i + 1).Name = $names[$i] }
    $inch = { param($v) $xl.InchesToPoints($v) }

    $ws = $wb.Worksheets.Item('Primeira')
    Fill-Grid $ws 80 3
    $ps = $ws.PageSetup
    $ps.DifferentFirstPageHeaderFooter = $true
    $ps.FirstPage.CenterHeader.Text = 'primeira'
    $ps.CenterHeader = 'ímpar'

    $ws = $wb.Worksheets.Item('Tamanhos')
    Fill-Grid $ws 5 3
    $ps = $ws.PageSetup
    $ps.HeaderMargin = & $inch 0.5
    $ps.FooterMargin = & $inch 0.5
    $ps.LeftHeader = '&8oito'
    $ps.CenterHeader = '&11onze'
    $ps.RightHeader = '&20vinte'
    $ps.LeftFooter = '&8oito'
    $ps.CenterFooter = '&11onze'
    $ps.RightFooter = '&20vinte'

    $ws = $wb.Worksheets.Item('Linhas')
    Fill-Grid $ws 5 3
    $ps = $ws.PageSetup
    $ps.CenterHeader = "linha um`nlinha dois"
    $ps.CenterFooter = "um`ndois`ntrês"

    $ws = $wb.Worksheets.Item('Fontes')
    Fill-Grid $ws 5 3
    $ps = $ws.PageSetup
    $ps.LeftHeader = '&"Arial"&10Arial dez'
    $ps.CenterHeader = '&"Times New Roman"&B&12Times negrito'
    $ps.RightHeader = '&Usublinhado &Ufim &Stachado'
    $ps.CenterFooter = '&KFF0000vermelho && preto'

    $ws = $wb.Worksheets.Item('Escala')
    Fill-Grid $ws 5 3
    $ps = $ws.PageSetup
    $ps.Zoom = 50
    $ps.CenterHeader = 'escala'
    $ps.RightFooter = '&P'

    $ws = $wb.Worksheets.Item('NaoEscala')
    Fill-Grid $ws 5 3
    $ps = $ws.PageSetup
    $ps.Zoom = 50
    $ps.ScaleWithDocHeaderFooter = $false
    $ps.CenterHeader = 'sem escala'
    $ps.RightFooter = '&P'

    foreach ($name in 'Margens', 'Pagina') {
        $ws = $wb.Worksheets.Item($name)
        Fill-Grid $ws 5 3
        $ps = $ws.PageSetup
        $ps.LeftMargin = & $inch 2
        $ps.RightMargin = & $inch 1.5
        $ps.LeftHeader = 'esquerda'
        $ps.RightHeader = 'direita'
        $ps.LeftFooter = 'esquerda'
        $ps.RightFooter = 'direita'
        if ($name -eq 'Pagina') { $ps.AlignMarginsHeaderFooter = $false }
    }

    $ws = $wb.Worksheets.Item('Segunda')
    Fill-Grid $ws 80 3
    $ps = $ws.PageSetup
    $ps.DifferentFirstPageHeaderFooter = $true
    $ps.FirstPage.CenterHeader.Text = 'primeira da segunda'
    $ps.CenterHeader = 'outras'

    $wb.Worksheets.Item(1).Activate()
    Save-Workbook $wb $PSScriptRoot
}
