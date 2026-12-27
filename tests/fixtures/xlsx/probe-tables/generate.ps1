# probe-tables: Excel tables (ListObjects) and their table styles. Normal
# font Calibri 11, A4, columns 11 wide.
#
# Sheets, in order:
# - Estilos: ten tables of a header and four rows (Item, Qtd, Preço,
#   Total) two by two (B:E and G:J), a style and options each:
#   Medium2 with totals; Light1 with totals; Light9 with totals and first
#   column; Light15 with totals and last column; Medium9 with totals and
#   both columns; Medium4 with column stripes and no row stripes; Dark1
#   with totals and both columns; Dark11 with row and column stripes;
#   Medium2 without header; Medium15 with totals.
# - Direto: a Medium2 table with totals and formats of its own: fills,
#   font colours, italic, bold, a font, a medium border under a row, a
#   number format, a filled header cell and one in black; a conditional
#   format (> 10 filled red) over the Total column.
# - Custom: a table style of the workbook ("Probe": header fill and
#   italic white font, whole-table borders and inner horizontal lines,
#   row stripes of 2 and 1 rows, bold total row with a double top border,
#   filled first column), on a table of eight rows with totals and first
#   column.
#
# Measures (docs/MEASUREMENTS.md, "Tabelas"): which formats a table style
# gives each cell and how they stack with the cell's own.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Rgb([int]$r, [int]$g, [int]$b) { $r + 256 * $g + 65536 * $b }

function Fill-Table($ws, [int]$row, [int]$col, [int]$rows) {
    $head = 'Item', 'Qtd', 'Preço', 'Total'
    $items = 'Maçã', 'Pera', 'Uva', 'Kiwi', 'Figo', 'Lima', 'Caju', 'Coco'
    # All at once: PowerShell keeps the first conversion it makes for a COM
    # property, and text first would turn the numbers down.
    $data = New-Object 'object[,]' ($rows + 1), 4
    for ($j = 0; $j -lt 4; $j++) { $data[0, $j] = $head[$j] }
    for ($i = 1; $i -le $rows; $i++) {
        $q = [double](2 * $i + 1)
        $p = [double](1.5 * $i)
        $data[$i, 0] = $items[($i - 1) % $items.Count]
        $data[$i, 1] = $q
        $data[$i, 2] = $p
        $data[$i, 3] = $q * $p
    }
    $range = $ws.Range($ws.Cells($row, $col), $ws.Cells($row + $rows, $col + 3))
    $range.Value2 = $data
    # xlSrcRange, xlYes (has headers)
    $ws.ListObjects.Add(1, $range, [Type]::Missing, 1)
}

function Set-Table($lo, [string]$style, [bool]$totals, [bool]$first, [bool]$last,
    [bool]$rowStripes = $true, [bool]$colStripes = $false) {
    $lo.TableStyle = $style
    $lo.ShowTotals = $totals
    $lo.ShowTableStyleFirstColumn = $first
    $lo.ShowTableStyleLastColumn = $last
    $lo.ShowTableStyleRowStripes = $rowStripes
    $lo.ShowTableStyleColumnStripes = $colStripes
}

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    $names = 'Estilos', 'Direto', 'Custom'
    while ($wb.Worksheets.Count -lt $names.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    for ($i = 0; $i -lt $names.Count; $i++) { $wb.Worksheets.Item($i + 1).Name = $names[$i] }

    $ws = $wb.Worksheets.Item('Estilos')
    $ws.Columns('A').ColumnWidth = 2
    $ws.Range('B:J').ColumnWidth = 11
    $ws.Columns('F').ColumnWidth = 3
    $specs = @(
        @('TableStyleMedium2', $true, $false, $false, $true, $false, $true),
        @('TableStyleLight1', $true, $false, $false, $true, $false, $true),
        @('TableStyleLight9', $true, $true, $false, $true, $false, $true),
        @('TableStyleLight15', $true, $false, $true, $true, $false, $true),
        @('TableStyleMedium9', $true, $true, $true, $true, $false, $true),
        @('TableStyleMedium4', $false, $false, $false, $false, $true, $true),
        @('TableStyleDark1', $true, $true, $true, $true, $false, $true),
        @('TableStyleDark11', $false, $false, $false, $true, $true, $true),
        @('TableStyleMedium2', $false, $false, $false, $true, $false, $false),
        @('TableStyleMedium15', $true, $false, $false, $true, $false, $true)
    )
    for ($k = 0; $k -lt $specs.Count; $k++) {
        $s = $specs[$k]
        $row = 2 + 8 * [Math]::Floor($k / 2)
        $col = 2 + 5 * ($k % 2)
        $lo = Fill-Table $ws $row $col 4
        Set-Table $lo $s[0] $s[1] $s[2] $s[3] $s[4] $s[5]
        if (-not $s[6]) { $lo.ShowHeaders = $false }
    }

    $ws = $wb.Worksheets.Item('Direto')
    $ws.Columns('A').ColumnWidth = 2
    $ws.Range('B:E').ColumnWidth = 11
    $lo = Fill-Table $ws 2 2 6
    Set-Table $lo 'TableStyleMedium2' $true $false $false
    $ws.Range('C3').Interior.Color = Rgb 255 255 0
    $ws.Range('D3').Font.Color = Rgb 192 0 0
    $ws.Range('B4').Font.Italic = $true
    $ws.Range('E4').Font.Bold = $true
    $edge = $ws.Range('B5:E5').Borders.Item(9)  # xlEdgeBottom
    $edge.LineStyle = 1
    $edge.Weight = -4138  # xlMedium
    $edge.Color = 0
    Set-ComInvariant $ws.Range('C6').Font 'Name' 'Arial'
    $ws.Range('C6').Font.Size = 14
    Set-ComInvariant $ws.Range('D7') 'NumberFormat' '0.00'
    $ws.Range('C2').Interior.Color = Rgb 0 176 80
    $ws.Range('D2').Font.Color = 0
    # xlCellValue, xlGreater
    $fc = $ws.Range('E3:E8').FormatConditions.Add(1, 5, '=10')
    $fc.Interior.Color = Rgb 255 199 206

    $ws = $wb.Worksheets.Item('Custom')
    $ws.Columns('A').ColumnWidth = 2
    $ws.Range('B:E').ColumnWidth = 11
    $ts = $wb.TableStyles.Add('Probe')
    $ts.ShowAsAvailableTableStyle = $true
    $whole = $ts.TableStyleElements.Item(0)
    foreach ($b in 7, 8, 9, 10) {
        $e = $whole.Borders.Item($b)
        $e.LineStyle = 1
        $e.Weight = 2
        $e.Color = Rgb 51 102 153
    }
    $e = $whole.Borders.Item(12)
    $e.LineStyle = 1
    $e.Weight = 2
    $e.Color = Rgb 191 191 191
    $head = $ts.TableStyleElements.Item(1)
    $head.Interior.Color = Rgb 51 102 153
    $head.Font.Color = Rgb 255 255 255
    $head.Font.Italic = $true
    $total = $ts.TableStyleElements.Item(2)
    $total.Font.Bold = $true
    $e = $total.Borders.Item(8)
    $e.LineStyle = -4119  # xlDouble
    $e.Color = Rgb 51 102 153
    $ts.TableStyleElements.Item(3).Interior.Color = Rgb 255 230 153
    $stripe = $ts.TableStyleElements.Item(5)
    $stripe.Interior.Color = Rgb 221 235 247
    $stripe.StripeSize = 2
    $ts.TableStyleElements.Item(6).Interior.Color = Rgb 242 242 242
    $lo = Fill-Table $ws 2 2 8
    Set-Table $lo 'Probe' $true $true $false

    $wb.Worksheets.Item(1).Activate()
    Save-Workbook $wb $PSScriptRoot
}
