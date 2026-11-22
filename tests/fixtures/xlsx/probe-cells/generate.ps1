# probe-cells: how Excel draws a cell (X4): text placement, fonts, fills,
# borders and merges. Normal font Aptos Narrow 11; columns B-I 14 wide.
#
# - row 2: left, centre, right, a General number, General text
# - row 3 (40 pt): top, centre, bottom, justify (wrapped), 20 pt text
# - row 4: indent 1 and 2 left, indent 1 right, an 8 pt number
# - row 5: unwrapped text overflowing right (C5 empty), right-aligned text
#   overflowing left (D5 empty), text cut by a full neighbour (F5|G5)
# - row 6 (column H 5 wide): numbers too wide for their column: General
#   12345678.9, 0.00 12345.678, a date, General 0.123456789
# - row 7: wrapped centred text, autofit
# - row 8: bold, italic, underline, double underline, strike, red, Times 14
# - row 9: fills: accent1, accent2 tint 0.4, FFFF00, gray125, lightGray
#   pattern with a red pattern colour, darkGrid
# - row 11: borders all around: thin, medium, thick, double, dashed,
#   dotted, hair, red thin
# - row 13: shared edges: B13 right thick | C13 left thin; D13 bottom
#   medium over D14 top double; F13 left dashed | E13 right none
# - B16:D17 merged, centred both ways, thin border around the merge
#
# Rows 2-8 carry thin borders on every cell so the PDF shows cell edges.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Set-Box($range, [int]$weight = 2, [int]$style = 1, $color = $null) {
    foreach ($edge in 7, 8, 9, 10) {
        $b = $range.Borders.Item($edge)
        $b.LineStyle = $style
        if ($style -eq 1 -or $style -eq -4115 -or $style -eq -4118) { $b.Weight = $weight }
        if ($null -ne $color) { $b.Color = $color }
    }
}

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    Set-ComInvariant $ws.Range('B:I') 'ColumnWidth' ([double]14)
    Set-ComInvariant $ws.Columns.Item(8) 'ColumnWidth' ([double]5)

    function Put($addr, $value) {
        $c = $ws.Range($addr)
        Set-ComInvariant $c 'Value2' $value
        $c
    }

    (Put 'B2' 'Esquerda').HorizontalAlignment = -4131
    (Put 'C2' 'Centro').HorizontalAlignment = -4108
    (Put 'D2' 'Direita').HorizontalAlignment = -4152
    Put 'E2' ([double]123.5) | Out-Null
    Put 'F2' 'Geral' | Out-Null

    $ws.Rows.Item(3).RowHeight = 40
    (Put 'B3' 'Topo').VerticalAlignment = -4160
    (Put 'C3' 'Meio').VerticalAlignment = -4108
    (Put 'D3' 'Base').VerticalAlignment = -4107
    $j = Put 'E3' 'justificado em duas linhas aqui'
    $j.VerticalAlignment = -4130
    $j.WrapText = $true
    $big = Put 'F3' 'Ag'
    Set-ComInvariant $big.Font 'Size' ([double]20)

    $i1 = Put 'B4' 'recuo 1'; $i1.HorizontalAlignment = -4131; $i1.IndentLevel = 1
    $i2 = Put 'C4' 'recuo 2'; $i2.HorizontalAlignment = -4131; $i2.IndentLevel = 2
    $i3 = Put 'D4' 'recuo dir'; $i3.HorizontalAlignment = -4152; $i3.IndentLevel = 1
    $small = Put 'E4' ([double]42)
    Set-ComInvariant $small.Font 'Size' ([double]8)

    Put 'B5' 'texto longo que transborda para a direita' | Out-Null
    (Put 'E5' 'transborda para a esquerda').HorizontalAlignment = -4152
    Put 'F5' 'cortado pela vizinha cheia' | Out-Null
    Put 'G5' 'cheia' | Out-Null

    Put 'H6' ([double]12345678.9) | Out-Null
    $n = Put 'I6' ([double]12345.678)
    Set-ComInvariant $n 'NumberFormat' '0.00'
    Set-ComInvariant $ws.Columns.Item(9) 'ColumnWidth' ([double]5)
    $d = Put 'G6' ([double]45678)
    Set-ComInvariant $d 'NumberFormat' 'dd/mm/yyyy'
    Set-ComInvariant $ws.Columns.Item(7) 'ColumnWidth' ([double]5)
    Put 'F6' ([double]0.123456789) | Out-Null
    Set-ComInvariant $ws.Columns.Item(6) 'ColumnWidth' ([double]6)

    $w = Put 'B7' 'texto quebrado e centralizado em várias linhas'
    $w.WrapText = $true
    $w.HorizontalAlignment = -4108
    $ws.Rows.Item(7).AutoFit() | Out-Null

    (Put 'B8' 'Negrito').Font.Bold = $true
    (Put 'C8' 'Itálico').Font.Italic = $true
    (Put 'D8' 'Sublinhado').Font.Underline = 2      # xlUnderlineStyleSingle
    (Put 'E8' 'Duplo').Font.Underline = -4119       # xlUnderlineStyleDouble
    (Put 'F8' 'Tachado').Font.Strikethrough = $true
    (Put 'G8' 'Verm').Font.Color = 255
    $t = Put 'I8' 'Times'
    Set-ComInvariant $t.Font 'Name' 'Times New Roman'
    Set-ComInvariant $t.Font 'Size' ([double]14)
    $ws.Rows.Item(8).AutoFit() | Out-Null

    foreach ($r in 2..8) { Set-Box $ws.Range("B${r}:I${r}") }
    foreach ($r in 2..8) {
        $inside = $ws.Range("B${r}:I${r}").Borders.Item(11)  # xlInsideVertical
        $inside.LineStyle = 1; $inside.Weight = 2
    }

    $ws.Range('B9').Interior.ThemeColor = 5
    $c9 = $ws.Range('C9').Interior; $c9.ThemeColor = 6; $c9.TintAndShade = 0.4
    $ws.Range('D9').Interior.Color = 65535  # FFFF00 (BGR)
    $ws.Range('E9').Interior.Pattern = 18   # xlPatternGray8 (gray125)
    $f9 = $ws.Range('F9').Interior; $f9.Pattern = 15; $f9.PatternColor = 255  # xlPatternGray25
    $ws.Range('G9').Interior.Pattern = 9    # xlPatternGrid → darkGrid
    $ws.Rows.Item(9).RowHeight = 30

    Set-Box $ws.Range('B11') 2
    Set-Box $ws.Range('C11') -4138          # xlMedium
    Set-Box $ws.Range('D11') 4              # xlThick
    Set-Box $ws.Range('E11') 2 -4119        # xlDouble
    Set-Box $ws.Range('F11') 2 -4115        # xlDash
    Set-Box $ws.Range('G11') 2 -4118        # xlDot
    Set-Box $ws.Range('H11') 1              # xlHairline
    Set-Box $ws.Range('I11') 2 1 255
    $ws.Rows.Item(11).RowHeight = 30

    $b = $ws.Range('B13').Borders.Item(10); $b.LineStyle = 1; $b.Weight = 4
    $b = $ws.Range('C13').Borders.Item(7); $b.LineStyle = 1; $b.Weight = 2
    $b = $ws.Range('D13').Borders.Item(9); $b.LineStyle = 1; $b.Weight = -4138
    $b = $ws.Range('D14').Borders.Item(8); $b.LineStyle = -4119
    $b = $ws.Range('F13').Borders.Item(7); $b.LineStyle = -4115; $b.Weight = 2

    $m = $ws.Range('B16:D17')
    $m.Merge()
    Set-ComInvariant $ws.Range('B16') 'Value2' 'Mesclada'
    $m.HorizontalAlignment = -4108
    $m.VerticalAlignment = -4108
    Set-Box $m

    Save-Workbook $wb $PSScriptRoot
}
