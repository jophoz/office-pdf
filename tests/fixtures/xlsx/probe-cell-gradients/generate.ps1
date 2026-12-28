# probe-cell-gradients: cells filled with gradients, as Excel prints them
# (the Normal font Calibri 11). Cells of 100 x 60 pt, yellow to blue, a
# blank row and column between them:
#
#   row 2: linear at 0, 45, 90 and 135 degrees
#   row 4: from the centre, from the top left, from the bottom right corner,
#          and from a rectangle in the middle (0.25 to 0.75)
#   row 6: three stops at 0 degrees (red, yellow at 40 %, blue), the same
#          mirrored colours (yellow, blue, yellow), a merge of two columns at
#          0 degrees
#   row 8: two neighbours at 0 degrees, and one with text and borders

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

# Colours are BGR.
$yellow, $blue, $red = 0x00FFFF, 0xFF0000, 0x0000FF

function Set-Gradient($Range, [double]$Degree, [object[]]$Stops, [double[]]$Rect) {
    $i = $Range.Interior
    $i.Pattern = if ($Rect) { 4001 } else { 4000 }           # xlPattern…Gradient
    $g = $i.Gradient
    if ($Rect) {
        $g.RectangleLeft, $g.RectangleTop, $g.RectangleRight, $g.RectangleBottom = $Rect
    } else {
        $g.Degree = $Degree
    }
    [void]$g.ColorStops.Clear()
    foreach ($s in $Stops) { $g.ColorStops.Add($s[0]).Color = $s[1] }
}

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    $ws = $wb.Worksheets.Item(1)
    foreach ($c in 1, 3, 5, 7) { $ws.Columns($c).ColumnWidth = 2 }
    foreach ($c in 2, 4, 6, 8) { $ws.Columns($c).ColumnWidth = 18 }
    foreach ($r in 2, 4, 6, 8) { $ws.Rows($r).RowHeight = 60 }
    $two = @((0, $yellow), (1, $blue))
    $degrees = 0, 45, 90, 135
    $rects = @((0.5, 0.5, 0.5, 0.5), (0, 0, 0, 0), (1, 1, 1, 1), (0.25, 0.25, 0.75, 0.75))
    for ($i = 0; $i -lt 4; $i++) {
        Set-Gradient $ws.Cells(2, 2 + 2 * $i) $degrees[$i] $two
        Set-Gradient $ws.Cells(4, 2 + 2 * $i) 0 $two $rects[$i]
    }
    Set-Gradient $ws.Cells(6, 2) 0 @((0, $red), (0.4, $yellow), (1, $blue))
    Set-Gradient $ws.Cells(6, 4) 0 @((0, $yellow), (0.5, $blue), (1, $yellow))
    $m = $ws.Range('F6:H6')
    $m.Merge()
    Set-Gradient $m 0 $two
    Set-Gradient $ws.Cells(8, 2) 0 $two
    Set-Gradient $ws.Cells(8, 3) 0 $two
    $c = $ws.Cells(8, 6)
    Set-Gradient $c 90 $two
    $c.Value2 = 'Texto'
    $c.Borders.LineStyle = 1
    $ws.PageSetup.Zoom = 90
    Save-Workbook $wb $PSScriptRoot
}
