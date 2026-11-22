# probe-grid: column widths and row heights, on screen and printed, for the
# grid (X3). The Normal style's font sizes the columns; xlsx/probe-grid-arial
# runs this script with another one.
#
# - columns B-K: widths 1, 2, 5, default, 10, 15, 20, hidden 10, 0.5, 40
# - rows 2-12: default, 30 pt, 5 pt, autofit to 20 pt text, autofit to 8 pt
#   text, autofit to three wrapped lines, hidden, autofit to 36 pt text,
#   default, 100 pt, default
# - thin borders on every cell of B2:K12, so the PDF shows the edges
#
# Besides input.xlsx and reference.pdf, writes expected.tsv: for each column
# "col <n> <ColumnWidth> <Width in pt>", for each row
# "row <n> <RowHeight in pt>", as Excel reports them. These are screen
# values: Width is whole pixels at the display's dpi (0.6 pt at 120 dpi),
# so the printed sizes come from reference.pdf.

param(
    [string]$Font = '',
    [double]$Size = 0,
    [string]$OutDir = $PSScriptRoot
)

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    if ($Font) {
        $normal = $wb.Styles.Item('Normal').Font
        Set-ComInvariant $normal 'Name' $Font
        Set-ComInvariant $normal 'Size' $Size
    }
    $ws = $wb.Worksheets.Item(1)

    $widths = @{ 2 = 1; 3 = 2; 4 = 5; 6 = 10; 7 = 15; 8 = 20; 9 = 10; 10 = 0.5; 11 = 40 }
    foreach ($c in $widths.Keys) { Set-ComInvariant $ws.Columns.Item($c) 'ColumnWidth' ([double]$widths[$c]) }
    $ws.Columns.Item(9).Hidden = $true

    $ws.Rows.Item(3).RowHeight = 30
    $ws.Rows.Item(4).RowHeight = 5
    $ws.Rows.Item(11).RowHeight = 100
    foreach ($r in @(@(5, 20), @(6, 8), @(9, 36))) {
        $cell = $ws.Cells.Item($r[0], 6)
        $cell.Value2 = 'Ag'
        $cell.Font.Size = $r[1]
    }
    $wrap = $ws.Cells.Item(7, 7)
    $wrap.Value2 = 'uma duas três quatro cinco seis sete'
    $wrap.WrapText = $true
    foreach ($r in 5, 6, 7, 9) { $ws.Rows.Item($r).AutoFit() | Out-Null }
    $ws.Rows.Item(8).Hidden = $true

    $grid = $ws.Range('B2:K12')
    foreach ($edge in 7, 8, 9, 10, 11, 12) {  # xlEdgeLeft … xlInsideHorizontal
        $b = $grid.Borders.Item($edge)
        $b.LineStyle = 1  # xlContinuous
        $b.Weight = 2     # xlThin
    }

    $out = New-Object System.Collections.Generic.List[string]
    $inv = [Globalization.CultureInfo]::InvariantCulture
    for ($c = 1; $c -le 12; $c++) {
        $col = $ws.Columns.Item($c)
        $out.Add(('col {0} {1} {2}' -f $c, $col.ColumnWidth.ToString($inv), $col.Width.ToString($inv)))
    }
    for ($r = 1; $r -le 13; $r++) {
        $out.Add(('row {0} {1}' -f $r, $ws.Rows.Item($r).RowHeight.ToString($inv)))
    }
    [IO.File]::WriteAllLines((Join-Path $OutDir 'expected.tsv'), $out, (New-Object Text.UTF8Encoding $false))

    Save-Workbook $wb $OutDir
}
