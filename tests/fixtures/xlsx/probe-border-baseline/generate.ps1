# probe-border-baseline: how a cell's borders move the text of its row.
# Normal font Calibri 11, A4, default margins. In every tested row, B has
# the border, A and C to G have none: A bottom (the default), C centred
# down, D top, E 20 pt bottom, F wrapped, G a number. Two plain rows between.
#
# Sheets, in order:
# - Baixo: one bottom border style per tested row: thin, medium, thick,
#   double, hair, dashed, dotted, dash-dot, dash-dot-dot, medium dashed,
#   medium dash-dot, medium dash-dot-dot, slanted dash-dot. Rows of 30 pt.
# - Cima: the same as top borders of the tested rows.
# - Auto: thin, medium, thick and double bottom borders, row heights left to
#   Excel and no 20 pt text.
# - Escala: Baixo at 50 %.
# - Lugares: medium and thick bottom borders: on an empty cell; on a cell of
#   a hidden column; on a column that is not printed (outside the print
#   area); below a merged cell.
# - Lados: thick left and right borders.
# - Quebra: wrapped text at the bottom, odd groups without and even ones with a
#   medium bottom border on B: 1, 2 and 3 lines at 8, 11, 14 and 20 pt; A is
#   plain 11 pt text, E 20 pt in the last group. Rows of 90 pt.
# - Quebra70, Quebra50: the same at 70 and 50 %.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

# LineStyle and Weight of each border style.
$styles = @(
    @(1, 2), @(1, -4138), @(1, 4), @(-4119, 4), @(1, 1), @(-4115, 2), @(-4118, 2),
    @(4, 2), @(5, 2), @(-4115, -4138), @(4, -4138), @(5, -4138), @(13, -4138)
)

function Set-Edge($range, [int]$edge, $style) {
    $b = $range.Borders.Item($edge)
    $b.LineStyle = $style[0]
    $b.Weight = $style[1]
}

function Fill-Row($ws, [int]$r, [bool]$big) {
    foreach ($c in 'A', 'B', 'C', 'D', 'F') { Set-ComInvariant $ws.Range("$c$r") 'Value2' "$c$r" }
    Set-ComInvariant $ws.Range("G$r") 'Value2' ([double]$r)
    $ws.Range("C$r").VerticalAlignment = -4108
    $ws.Range("D$r").VerticalAlignment = -4160
    $ws.Range("F$r").WrapText = $true
    if ($big) {
        Set-ComInvariant $ws.Range("E$r") 'Value2' "E$r"
        Set-ComInvariant $ws.Range("E$r").Font 'Size' ([double]20)
    }
}

function Fill-Styles($ws, [int]$edge) {
    for ($i = 0; $i -lt $styles.Count; $i++) {
        $r = 2 + 3 * $i
        Fill-Row $ws $r $true
        $ws.Rows.Item($r).RowHeight = 30
        Set-ComInvariant $ws.Range("A$($r - 1)") 'Value2' "p$($r - 1)"
        Set-ComInvariant $ws.Range("A$($r + 1)") 'Value2' "p$($r + 1)"
        Set-Edge $ws.Range("B$r") $edge $styles[$i]
    }
}

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    $names = 'Baixo', 'Cima', 'Auto', 'Escala', 'Lugares', 'Lados', 'Quebra', 'Quebra70', 'Quebra50'
    while ($wb.Worksheets.Count -lt $names.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    for ($i = 0; $i -lt $names.Count; $i++) { $wb.Worksheets.Item($i + 1).Name = $names[$i] }

    Fill-Styles $wb.Worksheets.Item('Baixo') 9
    Fill-Styles $wb.Worksheets.Item('Cima') 8
    Fill-Styles $wb.Worksheets.Item('Escala') 9
    $wb.Worksheets.Item('Escala').PageSetup.Zoom = 50

    $ws = $wb.Worksheets.Item('Auto')
    for ($i = 0; $i -lt 4; $i++) {
        $r = 2 + 3 * $i
        Fill-Row $ws $r $false
        Set-ComInvariant $ws.Range("A$($r + 1)") 'Value2' "p$($r + 1)"
        Set-Edge $ws.Range("B$r") 9 $styles[$i]
    }

    $ws = $wb.Worksheets.Item('Lugares')
    foreach ($r in 2, 4, 6, 8, 10, 12, 14, 16) {
        $ws.Rows.Item($r).RowHeight = 30
        Set-ComInvariant $ws.Range("A$r") 'Value2' "A$r"
    }
    Set-Edge $ws.Range('B2') 9 $styles[1]
    Set-Edge $ws.Range('B4') 9 $styles[2]
    Set-Edge $ws.Range('D6') 9 $styles[1]
    Set-Edge $ws.Range('D8') 9 $styles[2]
    $ws.Columns.Item(4).Hidden = $true
    Set-Edge $ws.Range('H10') 9 $styles[1]
    Set-Edge $ws.Range('H12') 9 $styles[2]
    [void]$ws.Range('B13:C14').Merge()
    Set-ComInvariant $ws.Range('B13') 'Value2' 'B13'
    Set-Edge $ws.Range('B13:C14') 9 $styles[2]
    [void]$ws.Range('A15:A16').Merge()
    Set-ComInvariant $ws.Range('A15') 'Value2' 'A15'
    Set-ComInvariant $ws.Range('C16') 'Value2' 'C16'
    Set-Edge $ws.Range('A15:A16') 9 $styles[2]
    Set-ComInvariant $ws.PageSetup 'PrintArea' '$A$1:$F$17'

    $ws = $wb.Worksheets.Item('Lados')
    Fill-Row $ws 2 $true
    Set-Edge $ws.Range('B2') 7 $styles[2]
    Set-Edge $ws.Range('B2') 10 $styles[2]

    foreach ($zoom in 100, 70, 50) {
        $ws = $wb.Worksheets.Item($(if ($zoom -eq 100) { 'Quebra' } else { "Quebra$zoom" }))
        $ws.PageSetup.Zoom = $zoom
        $sizes = 8, 11, 14, 20, 11
        for ($i = 0; $i -lt 10; $i++) {
            $r = $i + 1
            $k = [int][Math]::Floor($i / 2)
            $ws.Rows.Item($r).RowHeight = 90
            Set-ComInvariant $ws.Range("A$r") 'Value2' "A$r"
            $lines = "$r", "$r`nx$r", "$r`nx$r`ny$r"
            for ($n = 0; $n -lt 3; $n++) {
                $c = $ws.Range([string][char](67 + $n) + $r)
                Set-ComInvariant $c 'NumberFormat' '@'
                Set-ComInvariant $c 'Value2' ([string][char](67 + $n) + $lines[$n])
                Set-ComInvariant $c.Font 'Size' ([double]$sizes[$k])
                $c.WrapText = $true
            }
            if ($k -eq 4) {
                Set-ComInvariant $ws.Range("F$r") 'Value2' "F$r"
                Set-ComInvariant $ws.Range("F$r").Font 'Size' ([double]20)
            }
            if ($i % 2) { Set-Edge $ws.Range("B$r") 9 $styles[1] }
        }
    }

    $wb.Worksheets.Item(1).Activate()
    Save-Workbook $wb $PSScriptRoot
}
