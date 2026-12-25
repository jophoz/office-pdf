# probe-data-bars: conditional data bars as Excel prints them (the Normal
# font Calibri 11), one bar rule per column over rows 2 to 11:
#   B 1..10 as the ribbon's blue gradient bar makes it (border, automatic
#   minimum and maximum, the automatic axis, negatives in red: Like-Ribbon);
#   C 1..10, solid green fill, no border; D -5..4 like B; E 1..10 with min 3 and max 8 (numbers); F 1..10 bars
#   only (ShowValue off); G 1..10 right to left; H uneven values
#   (1 2 3 5 8 13 21 34 55 89) solid, in a column three times wider;
#   I -5..4 solid with the axis at the cell's middle; J 0..9 with a blank
#   and a text among them.
# Rows 13 to 15 repeat B, C and D at 30 pt.
#
# Measures (docs/MEASUREMENTS.md, "Barras de dados"): the bars' rectangles
# and colours (mutool trace) against the cell edges.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Bgr([int]$r, [int]$g, [int]$b) { $r + 256 * $g + 65536 * $b }

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    $ws = $wb.Worksheets.Item(1)
    $ws.Columns('A').ColumnWidth = 2
    $ws.Range('B:J').ColumnWidth = 10
    $ws.Columns('H').ColumnWidth = 30
    $uneven = 1, 2, 3, 5, 8, 13, 21, 34, 55, 89
    for ($r = 2; $r -le 11; $r++) {
        foreach ($c in 2, 3, 5, 6, 7) { $ws.Cells($r, $c).Value2 = [double]($r - 1) }
        $ws.Cells($r, 4).Value2 = [double]($r - 7)
        $ws.Cells($r, 9).Value2 = [double]($r - 7)
        $ws.Cells($r, 8).Value2 = [double]$uneven[$r - 2]
        $ws.Cells($r, 10).Value2 = [double]($r - 2)
    }
    $ws.Range('J5').ClearContents()
    $ws.Range('J8').Value2 = 'texto'
    $ws.Range('B1:J1').Value2 = @('padrão', 'sólida', 'negativos', 'num 3-8', 'só barra', 'dir-esq', 'irregular', 'eixo meio', 'vazios')

    function Add-Bar($range) {
        $db = $ws.Range($range).FormatConditions.AddDatabar()
        $db
    }
    # What the ribbon sets that AddDatabar does not.
    function Like-Ribbon($db) {
        $db.MinPoint.Modify(6)       # xlConditionValueAutomaticMin
        $db.MaxPoint.Modify(7)       # xlConditionValueAutomaticMax
        $db.BarBorder.Type = 1       # xlDataBarBorderSolid
        $db.BarBorder.Color.Color = Bgr 99 142 198
        $db.AxisPosition = 0         # xlDataBarAxisAutomatic
        $db.NegativeBarFormat.ColorType = 0
        $db.NegativeBarFormat.Color.Color = Bgr 255 0 0
        $db.NegativeBarFormat.BorderColorType = 0
        $db.NegativeBarFormat.BorderColor.Color = Bgr 255 0 0
    }
    $db = Add-Bar 'B2:B11'
    Like-Ribbon $db
    $db = Add-Bar 'C2:C11'
    $db.BarFillType = 0          # xlDataBarFillSolid
    $db.BarBorder.Type = 0       # xlDataBarBorderNone
    $db.BarColor.Color = Bgr 99 190 123
    $db = Add-Bar 'D2:D11'
    Like-Ribbon $db
    $db = Add-Bar 'E2:E11'
    $db.MinPoint.Modify(0, 3)    # xlConditionValueNumber
    $db.MaxPoint.Modify(0, 8)
    $db = Add-Bar 'F2:F11'
    $db.ShowValue = $false
    $db = Add-Bar 'G2:G11'
    $db.Direction = -5004        # xlRTL
    $db = Add-Bar 'H2:H11'
    $db.BarFillType = 0
    $db = Add-Bar 'I2:I11'
    $db.BarFillType = 0
    $db.AxisPosition = 1         # xlDataBarAxisMidpoint
    $db = Add-Bar 'J2:J11'

    # Rows 13 to 15: B, C and D again at 30 pt (1..3, 1..3, -1..1).
    for ($r = 13; $r -le 15; $r++) {
        $ws.Rows($r).RowHeight = 30
        $ws.Cells($r, 2).Value2 = [double]($r - 12)
        $ws.Cells($r, 3).Value2 = [double]($r - 12)
        $ws.Cells($r, 4).Value2 = [double]($r - 14)
    }
    $db = Add-Bar 'B13:B15'
    Like-Ribbon $db
    $db = Add-Bar 'C13:C15'
    $db.BarFillType = 0
    $db.BarBorder.Type = 0
    $db = Add-Bar 'D13:D15'
    Like-Ribbon $db

    Save-Workbook $wb $PSScriptRoot
}
