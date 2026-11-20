# probe-theme-colors: theme colours with tints, as cells (SpreadsheetML
# `fgColor theme tint`) and as shapes (DrawingML `schemeClr` transforms).
#
# Measures (docs/MEASUREMENTS.md, "Cores do tema"):
# - B2:G8: fills in accent1..6 (columns) at TintAndShade -0.5, -0.25, 0,
#   0.25, 0.4, 0.6, 0.8 (rows); each cell's fill colour in the PDF against
#   the tint formula
# - B10:G10: font colours in accent1..6 at tint -0.25
# - shapes in accent1 at Brightness -0.5, -0.25, 0.4, 0.6, 0.8 (Excel writes
#   lumMod/lumOff) and at TintAndShade -0.25, 0.4 (what does it write?)

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$tints = @(-0.5, -0.25, 0, 0.25, 0.4, 0.6, 0.8)

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    for ($r = 0; $r -lt $tints.Count; $r++) {
        $ws.Cells(2 + $r, 1).Value2 = "tint $($tints[$r])"
        for ($a = 0; $a -lt 6; $a++) {
            $c = $ws.Cells(2 + $r, 2 + $a)
            $c.Interior.ThemeColor = 5 + $a   # xlThemeColorAccent1..6
            $c.Interior.TintAndShade = [double]$tints[$r]
        }
    }
    $ws.Cells(10, 1).Value2 = 'font -0.25'
    for ($a = 0; $a -lt 6; $a++) {
        $c = $ws.Cells(10, 2 + $a)
        $c.Value2 = "Acc$($a + 1)"
        $c.Font.ThemeColor = 5 + $a
        $c.Font.TintAndShade = -0.25
        $c.Font.Bold = $true
    }

    $top = 200
    $shapes = @(
        @('Brightness', -0.5), @('Brightness', -0.25), @('Brightness', 0.4),
        @('Brightness', 0.6), @('Brightness', 0.8),
        @('TintAndShade', -0.25), @('TintAndShade', 0.4)
    )
    $left = 20
    foreach ($s in $shapes) {
        $shape = $ws.Shapes.AddShape(1, $left, $top, 60, 30)  # msoShapeRectangle
        $shape.Name = "$($s[0]) $($s[1])"
        $shape.Line.Visible = 0
        $shape.Fill.Solid()
        $shape.Fill.ForeColor.ObjectThemeColor = 5  # msoThemeColorAccent1
        $shape.Fill.ForeColor.($s[0]) = [double]$s[1]
        $left += 66
    }
    Save-Workbook $wb $PSScriptRoot
}
