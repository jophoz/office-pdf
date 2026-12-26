# probe-text-rotation: rotated cell text (textRotation). Normal font
# Calibri 11, A4. Rows of fixed height, columns 14 wide; no borders unless
# said (the grid's place is measured elsewhere).
#
# Sheets, in order:
# - Angulos: "Girado 123" at 90, 60, 45, 15, -15, -45 and -90 degrees
#   (columns B:H); rows 90 pt: horizontal general, left, centre and right
#   aligned to the bottom, then general to the middle and to the top.
# - Pilha: "Pilha" stacked (textRotation 255) in B:D left, centre and
#   right; rows aligned to the bottom, middle and top.
# - Bordas: 45, 90 and -45 degrees with thin borders all round, then the
#   same with a fill (rows 60 pt).
# - Quebra: "Um texto girado que quebra" wrapped at 90, 45 and -90
#   degrees; 1234,5 and 7 (numbers, general alignment) at 45 and 90.
# - Tamanhos: "Gi 1" at 90 (B:D) and -90 degrees (E:G), one font and size
#   per row of 120 pt (Calibri 8, 11, 20 and 40, Arial 11 and 20): left
#   and bottom, centre and middle, right and top.
# - Tamanhos2: the same with Calibri 6, 14, 28 and 60, Times New Roman 11
#   and 20 (rows 150 pt).
# - Quebra2: "Um texto girado que quebra em linhas" wrapped, otherwise as
#   Tamanhos: Calibri 11 and 20, Arial 11 (rows 150 pt).
# - Obliquos: "Gi 1" at 60, 30, -30 and -60 degrees (three columns each,
#   B:M): left and bottom, centre and middle, right and top; one font and
#   size per row of 140 pt (Calibri 8, 11, 20 and 40, Arial 11).
# - Pilha2: "Gi 1" stacked as Obliquos (B:D), rows of 220 pt.
# - Quebra3: "Um texto girado que quebra em linhas" wrapped at 60, 45, 30,
#   -30 and -45 degrees as Obliquos (B:P), Calibri 11 and 20 and Arial 11,
#   rows of 140 pt.
#
# Measures (docs/MEASUREMENTS.md, "Texto girado"): where the rotated lines
# start and the angle Excel draws them at (pdf-probe ops), the borders of
# rotated cells (mutool trace).

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    $names = 'Angulos', 'Pilha', 'Bordas', 'Quebra', 'Tamanhos', 'Tamanhos2', 'Quebra2', 'Obliquos', 'Pilha2', 'Quebra3'
    while ($wb.Worksheets.Count -lt $names.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    for ($i = 0; $i -lt $names.Count; $i++) { $wb.Worksheets.Item($i + 1).Name = $names[$i] }

    $general = 1; $left = -4131; $center = -4108; $right = -4152
    $bottom = -4107; $middle = -4108; $top = -4160

    $ws = $wb.Worksheets.Item('Angulos')
    $ws.Columns('A').ColumnWidth = 2
    $ws.Range('B:H').ColumnWidth = 14
    $angles = 90, 60, 45, 15, -15, -45, -90
    $rows = @(
        @($general, $bottom), @($left, $bottom), @($center, $bottom), @($right, $bottom),
        @($general, $middle), @($general, $top)
    )
    for ($r = 0; $r -lt $rows.Count; $r++) {
        $ws.Rows($r + 2).RowHeight = 90
        for ($a = 0; $a -lt $angles.Count; $a++) {
            $c = $ws.Cells($r + 2, 2 + $a)
            $c.Value2 = 'Girado 123'
            $c.HorizontalAlignment = $rows[$r][0]
            $c.VerticalAlignment = $rows[$r][1]
            $c.Orientation = $angles[$a]
        }
    }

    $ws = $wb.Worksheets.Item('Pilha')
    $ws.Columns('A').ColumnWidth = 2
    $ws.Range('B:D').ColumnWidth = 14
    $valigns = $bottom, $middle, $top
    $haligns = $left, $center, $right
    for ($r = 0; $r -lt 3; $r++) {
        $ws.Rows($r + 2).RowHeight = 90
        for ($h = 0; $h -lt 3; $h++) {
            $c = $ws.Cells($r + 2, 2 + $h)
            $c.Value2 = 'Pilha'
            $c.HorizontalAlignment = $haligns[$h]
            $c.VerticalAlignment = $valigns[$r]
            $c.Orientation = -4166  # xlVertical
        }
    }

    $ws = $wb.Worksheets.Item('Bordas')
    $ws.Columns('A').ColumnWidth = 2
    $ws.Range('B:H').ColumnWidth = 14
    $angles = 45, 90, -45
    foreach ($row in 2, 4) {
        $ws.Rows($row).RowHeight = 60
        for ($a = 0; $a -lt $angles.Count; $a++) {
            $c = $ws.Cells($row, 2 + 2 * $a)
            $c.Value2 = 'Borda'
            $c.Orientation = $angles[$a]
            $c.Borders.LineStyle = 1
            $c.Borders.Weight = 2
            if ($row -eq 4) { $c.Interior.Color = 0xCCE5FF }
        }
    }

    $ws = $wb.Worksheets.Item('Quebra')
    $ws.Columns('A').ColumnWidth = 2
    $ws.Range('B:H').ColumnWidth = 14
    $ws.Rows(2).RowHeight = 90
    $angles = 90, 45, -90
    for ($a = 0; $a -lt $angles.Count; $a++) {
        $c = $ws.Cells(2, 2 + $a)
        $c.Value2 = 'Um texto girado que quebra'
        $c.WrapText = $true
        $c.Orientation = $angles[$a]
    }
    $ws.Rows(4).RowHeight = 60
    $c = $ws.Cells(4, 2); Set-ComInvariant $c 'Value2' ([double]1234.5); $c.Orientation = 45
    $c = $ws.Cells(4, 3); Set-ComInvariant $c 'Value2' ([double]7); $c.Orientation = 45
    $c = $ws.Cells(4, 4); Set-ComInvariant $c 'Value2' ([double]1234.5); $c.Orientation = 90

    function Fill-Sizes($ws, $fonts, [double]$height, [string]$text = 'Gi 1', [bool]$wrap = $false, $angles = @(90, -90)) {
        $ws.Columns('A').ColumnWidth = 2
        $ws.Range('B:P').ColumnWidth = 14
        $combos = @(@($left, $bottom), @($center, $middle), @($right, $top))
        for ($r = 0; $r -lt $fonts.Count; $r++) {
            $ws.Rows($r + 2).RowHeight = $height
            $i = 0
            foreach ($angle in $angles) {
                foreach ($combo in $combos) {
                    $c = $ws.Cells($r + 2, 2 + $i)
                    $c.Value2 = $text
                    $c.WrapText = $wrap
                    $c.Font.Name = $fonts[$r][0]
                    $c.Font.Size = $fonts[$r][1]
                    $c.HorizontalAlignment = $combo[0]
                    $c.VerticalAlignment = $combo[1]
                    $c.Orientation = $angle
                    $i++
                }
            }
        }
    }
    Fill-Sizes $wb.Worksheets.Item('Tamanhos') @(@('Calibri', 8), @('Calibri', 11), @('Calibri', 20), @('Calibri', 40), @('Arial', 11), @('Arial', 20)) 120
    Fill-Sizes $wb.Worksheets.Item('Tamanhos2') @(@('Calibri', 6), @('Calibri', 14), @('Calibri', 28), @('Calibri', 60), @('Times New Roman', 11), @('Times New Roman', 20)) 150
    Fill-Sizes $wb.Worksheets.Item('Quebra2') @(@('Calibri', 11), @('Calibri', 20), @('Arial', 11)) 150 'Um texto girado que quebra em linhas' $true
    Fill-Sizes $wb.Worksheets.Item('Obliquos') @(@('Calibri', 8), @('Calibri', 11), @('Calibri', 20), @('Calibri', 40), @('Arial', 11)) 140 'Gi 1' $false @(60, 30, -30, -60)
    Fill-Sizes $wb.Worksheets.Item('Pilha2') @(@('Calibri', 8), @('Calibri', 11), @('Calibri', 20), @('Calibri', 40), @('Arial', 11)) 220 'Gi 1' $false @(-4166)  # xlVertical
    Fill-Sizes $wb.Worksheets.Item('Quebra3') @(@('Calibri', 11), @('Calibri', 20), @('Arial', 11)) 140 'Um texto girado que quebra em linhas' $true @(60, 45, 30, -30, -45)

    $wb.Worksheets.Item(1).Activate()
    Save-Workbook $wb $PSScriptRoot
}
