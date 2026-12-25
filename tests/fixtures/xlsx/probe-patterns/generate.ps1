# probe-patterns: cell pattern fills as Excel prints them (the Normal font
# Calibri 11). Column B names each of the 18 patterns; C has it in black on
# white (Interior.PatternColor black, Color white), D in C02040 on FFF0C0,
# E with no background colour (automatic) and F black on white across a
# merge of F:G. Rows of 30 pt, columns of width 12. Sheet 2 is sheet 1
# printed at 50 %; sheet 3 puts gray125 and darkDown in cells of odd sizes
# side by side (the pattern's phase across cells).
#
# Measures (docs/MEASUREMENTS.md, "Padrões nas células"): how the pattern
# is drawn (mutool trace, pdf-probe images) and its cell size and phase.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$patterns = @(
    @('darkGray', -4126), @('mediumGray', -4125), @('lightGray', -4124),
    @('gray125', 17), @('gray0625', 18),
    @('darkHorizontal', -4128), @('darkVertical', -4166),
    @('darkDown', -4121), @('darkUp', -4162),
    @('darkGrid', 9), @('darkTrellis', 10),
    @('lightHorizontal', 11), @('lightVertical', 12),
    @('lightDown', 13), @('lightUp', 14),
    @('lightGrid', 15), @('lightTrellis', 16), @('solid', 1)
)

function Set-Pattern($cell, $pattern, $fg, $bg) {
    $i = $cell.Interior
    $i.Pattern = $pattern
    $i.PatternColor = $fg
    if ($null -ne $bg) { $i.Color = $bg }
}

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    $ws = $wb.Worksheets.Item(1)
    $ws.Columns('A').ColumnWidth = 2
    $ws.Range('B:G').ColumnWidth = 12
    $row = 2
    foreach ($p in $patterns) {
        $ws.Rows($row).RowHeight = 30
        $ws.Cells($row, 2).Value2 = $p[0]
        # Colours are BGR: 0x4020C0 is C02040, 0xC0F0FF is FFF0C0.
        Set-Pattern $ws.Cells($row, 3) $p[1] 0 0xFFFFFF
        Set-Pattern $ws.Cells($row, 4) $p[1] 0x4020C0 0xC0F0FF
        Set-Pattern $ws.Cells($row, 5) $p[1] 0 $null
        $m = $ws.Range($ws.Cells($row, 6), $ws.Cells($row, 7))
        $m.Merge()
        Set-Pattern $m $p[1] 0 0xFFFFFF
        $row++
    }

    # Sheet 2: sheet 1 at 50 %.
    $ws.Copy([Type]::Missing, $ws)
    $ws2 = $wb.Worksheets.Item(2)
    $ws2.PageSetup.Zoom = 50

    # Sheet 3: odd sizes side by side.
    $ws3 = $wb.Worksheets.Add([Type]::Missing, $ws2)
    $ws3.Columns('A').ColumnWidth = 2
    $widths = 3.3, 5.7, 1.1, 9.9, 4.4
    for ($i = 0; $i -lt $widths.Count; $i++) { $ws3.Columns(2 + $i).ColumnWidth = $widths[$i] }
    $heights = 7.5, 13.2, 21.7
    $row = 2
    foreach ($pat in 17, -4121) {
        foreach ($h in $heights) {
            $ws3.Rows($row).RowHeight = $h
            for ($i = 0; $i -lt $widths.Count; $i++) {
                Set-Pattern $ws3.Cells($row, 2 + $i) $pat 0 0xFFFFFF
            }
            $row++
        }
        $row++
    }

    Save-Workbook $wb $PSScriptRoot
}
