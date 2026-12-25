# probe-conditional: conditional formatting as Excel prints it (the Normal
# font Calibri 11). Sheet "Regras": the numbers 1 to 10 down B:K's rows,
# one rule per column:
#   B cellIs > 5 (red fill), C between 3 and 7 (font red, bold),
#   D equal to $M$2 (8, a cell reference; italic, strike), E less than 4
#   (double underline, a border), F top 3 (fill), G bottom 20 % (fill),
#   H above average (fill), I below or equal average (fill), J duplicates of
#   a column with repeats (fill), K a number format (0.00 "un") for > 6.
# Rows 13 to 17: text, "contém" "an" / begins with "Ba" / ends with "na" /
# not contains "a", blanks and non-blanks. Rows 19 to 23: two rules on the
# same cells (priority, stopIfTrue, a fill under a font colour).
# Sheet "Escalas": colour scales on 1..10 and on uneven values: 2 colours
# min-max, 3 colours min-50 %-max, percentile 10/90, numbers 3 and 8, and a
# column with blanks and text.
# Sheet "Padrao": dxf fills in patterns (lightDown, gray125) and colours.
#
# Measures (docs/MEASUREMENTS.md, "Formatação condicional"): which cells
# take each rule, the dxf's fill and font, and the scale's colours
# (pdf-probe ops).

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

# Excel's colours are BGR integers.
function Bgr([int]$r, [int]$g, [int]$b) { $r + 256 * $g + 65536 * $b }

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    $missing = [Type]::Missing

    # Sheet 1: rules.
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = 'Regras'
    $ws.Columns('A').ColumnWidth = 2
    $ws.Range('B:K').ColumnWidth = 9
    for ($c = 2; $c -le 11; $c++) {
        for ($r = 2; $r -le 11; $r++) { $ws.Cells($r, $c).Value2 = [double]($r - 1) }
    }
    # J: values with repeats.
    $rep = 1, 2, 2, 3, 4, 4, 4, 5, 6, 1
    for ($r = 2; $r -le 11; $r++) { $ws.Cells($r, 10).Value2 = [double]$rep[$r - 2] }
    $ws.Range('M2').Value2 = [double]8
    $ws.Range('B1:K1').Value2 = @('>5', '3..7', '=$M$2', '<4', 'top 3', 'bot 20%', 'acima', '<=média', 'dup', 'fmt')

    $fc = $ws.Range('B2:B11').FormatConditions.Add(1, 5, '=5')
    $fc.Interior.Color = Bgr 255 199 206
    $fc = $ws.Range('C2:C11').FormatConditions.Add(1, 1, '=3', '=7')
    $fc.Font.Color = Bgr 192 0 0
    $fc.Font.Bold = $true
    $fc = $ws.Range('D2:D11').FormatConditions.Add(1, 3, '=$M$2')
    $fc.Font.Italic = $true
    $fc.Font.Strikethrough = $true
    $fc = $ws.Range('E2:E11').FormatConditions.Add(1, 6, '=4')
    $fc.Font.Underline = -4119  # xlUnderlineStyleDouble
    $fc.Borders.Item(-4107).LineStyle = 1   # xlBottom
    $fc.Borders.Item(-4107).Color = Bgr 0 0 255
    $fc = $ws.Range('F2:F11').FormatConditions.AddTop10()
    $fc.TopBottom = 1  # xlTop10Top
    $fc.Rank = 3
    $fc.Interior.Color = Bgr 198 239 206
    $fc = $ws.Range('G2:G11').FormatConditions.AddTop10()
    $fc.TopBottom = 0  # xlTop10Bottom
    $fc.Percent = $true
    $fc.Rank = 20
    $fc.Interior.Color = Bgr 255 235 156
    $fc = $ws.Range('H2:H11').FormatConditions.AddAboveAverage()
    $fc.AboveBelow = 0  # xlAboveAverage
    $fc.Interior.Color = Bgr 180 198 231
    $fc = $ws.Range('I2:I11').FormatConditions.AddAboveAverage()
    $fc.AboveBelow = 3  # xlEqualBelowAverage
    $fc.Interior.Color = Bgr 255 192 0
    $fc = $ws.Range('J2:J11').FormatConditions.AddUniqueValues()
    $fc.DupeUnique = 1  # xlDuplicate
    $fc.Interior.Color = Bgr 255 199 206
    $fc = $ws.Range('K2:K11').FormatConditions.Add(1, 5, '=6')
    Set-ComInvariant $fc 'NumberFormat' '0.00 "un"'

    # Rows 13 to 17: text rules on B:F.
    $words = 'Banana', 'Maçã', 'Bacon', 'kiwi', 'ANANÁS'
    for ($c = 2; $c -le 6; $c++) {
        for ($i = 0; $i -lt 5; $i++) { $ws.Cells(13 + $i, $c).Value2 = $words[$i] }
    }
    $ws.Range('C15').ClearContents()  # a blank for the blank rules
    $fc = $ws.Range('B13:B17').FormatConditions.Add(9, $missing, $missing, $missing, 'an', 0)
    $fc.Interior.Color = Bgr 255 199 206
    $fc = $ws.Range('C13:C17').FormatConditions.Add(10)  # xlBlanksCondition
    $fc.Interior.Color = Bgr 255 235 156
    $fc = $ws.Range('D13:D17').FormatConditions.Add(9, $missing, $missing, $missing, 'Ba', 2)
    $fc.Interior.Color = Bgr 198 239 206
    $fc = $ws.Range('E13:E17').FormatConditions.Add(9, $missing, $missing, $missing, 'na', 3)
    $fc.Interior.Color = Bgr 180 198 231
    $fc = $ws.Range('F13:F17').FormatConditions.Add(9, $missing, $missing, $missing, 'a', 1)
    $fc.Interior.Color = Bgr 255 192 0
    $fc = $ws.Range('G13:G17').FormatConditions.Add(13)  # xlNoBlanksCondition
    $fc.Interior.Color = Bgr 200 200 200
    $ws.Range('G13').Value2 = 'x'
    $ws.Range('G15').Value2 = [double]3

    # Rows 19 to 23: overlapping rules on B:D (1..5).
    for ($c = 2; $c -le 4; $c++) {
        for ($r = 19; $r -le 23; $r++) { $ws.Cells($r, $c).Value2 = [double]($r - 18) }
    }
    # B: > 2 red fill (first), then > 3 green fill and blue font: the first
    # rule's fill wins, the font comes from the second.
    $fc = $ws.Range('B19:B23').FormatConditions.Add(1, 5, '=3')
    $fc.Interior.Color = Bgr 198 239 206
    $fc.Font.Color = Bgr 0 0 255
    $fc = $ws.Range('B19:B23').FormatConditions.Add(1, 5, '=2')
    $fc.Interior.Color = Bgr 255 199 206
    $fc.SetFirstPriority()
    # C: > 2 with stop if true, then < 5 bold: 3 and 4 not bold.
    $fc = $ws.Range('C19:C23').FormatConditions.Add(1, 6, '=5')
    $fc.Font.Bold = $true
    $fc = $ws.Range('C19:C23').FormatConditions.Add(1, 5, '=2')
    $fc.Interior.Color = Bgr 255 235 156
    $fc.SetFirstPriority()
    $fc.StopIfTrue = $true
    # D: a cell fill under the rule: the rule's fill covers it.
    $ws.Range('D19:D23').Interior.Color = Bgr 220 220 255
    $fc = $ws.Range('D19:D23').FormatConditions.Add(1, 7, '=4')
    $fc.Interior.Color = Bgr 255 199 206

    # Sheet 2: colour scales.
    $ws2 = $wb.Worksheets.Add($missing, $ws)
    $ws2.Name = 'Escalas'
    $ws2.Columns('A').ColumnWidth = 2
    $ws2.Range('B:H').ColumnWidth = 9
    $uneven = 1, 2, 3, 5, 8, 13, 21, 34, 55, 89
    for ($r = 2; $r -le 11; $r++) {
        for ($c = 2; $c -le 7; $c++) { $ws2.Cells($r, $c).Value2 = [double]($r - 1) }
        $ws2.Cells($r, 4).Value2 = [double]$uneven[$r - 2]
    }
    $ws2.Range('G4').ClearContents()
    $ws2.Range('G6').Value2 = 'texto'
    $ws2.Range('B1:G1').Value2 = @('2 cores', '3 cores', 'irregular', 'pct 10-90', 'num 3-8', 'vazios')
    # B: two colours, min white to max green.
    $cs = $ws2.Range('B2:B11').FormatConditions.AddColorScale(2)
    $cs.ColorScaleCriteria.Item(1).FormatColor.Color = Bgr 255 255 255
    $cs.ColorScaleCriteria.Item(2).FormatColor.Color = Bgr 99 190 123
    # C, D, G: three colours red, yellow, green (min, 50th percentile, max).
    foreach ($col in 'C', 'D', 'G') {
        $cs = $ws2.Range("${col}2:${col}11").FormatConditions.AddColorScale(3)
        $cs.ColorScaleCriteria.Item(1).FormatColor.Color = Bgr 248 105 107
        $cs.ColorScaleCriteria.Item(2).FormatColor.Color = Bgr 255 235 132
        $cs.ColorScaleCriteria.Item(3).FormatColor.Color = Bgr 99 190 123
    }
    # E: percentiles 10 and 90.
    $cs = $ws2.Range('E2:E11').FormatConditions.AddColorScale(2)
    $cs.ColorScaleCriteria.Item(1).Type = 5  # xlConditionValuePercentile
    $cs.ColorScaleCriteria.Item(1).Value = 10
    $cs.ColorScaleCriteria.Item(1).FormatColor.Color = Bgr 90 138 198
    $cs.ColorScaleCriteria.Item(2).Type = 5
    $cs.ColorScaleCriteria.Item(2).Value = 90
    $cs.ColorScaleCriteria.Item(2).FormatColor.Color = Bgr 252 252 255
    # F: numbers 3 and 8.
    $cs = $ws2.Range('F2:F11').FormatConditions.AddColorScale(2)
    $cs.ColorScaleCriteria.Item(1).Type = 0  # xlConditionValueNumber
    $cs.ColorScaleCriteria.Item(1).Value = 3
    $cs.ColorScaleCriteria.Item(1).FormatColor.Color = Bgr 0 0 0
    $cs.ColorScaleCriteria.Item(2).Type = 0
    $cs.ColorScaleCriteria.Item(2).Value = 8
    $cs.ColorScaleCriteria.Item(2).FormatColor.Color = Bgr 255 255 255

    # Sheet 3: dxf fill patterns.
    $ws3 = $wb.Worksheets.Add($missing, $ws2)
    $ws3.Name = 'Padrao'
    $ws3.Columns('A').ColumnWidth = 2
    $ws3.Range('B:D').ColumnWidth = 12
    $ws3.Range('B2:D2').Value2 = [double]1
    $fc = $ws3.Range('B2').FormatConditions.Add(1, 3, '=1')
    $fc.Interior.Pattern = 13  # xlPatternLightDown
    $fc.Interior.PatternColor = Bgr 192 32 64
    $fc.Interior.Color = Bgr 255 240 192
    $fc = $ws3.Range('C2').FormatConditions.Add(1, 3, '=1')
    $fc.Interior.Pattern = 17  # xlPatternGray16
    $fc.Interior.PatternColor = Bgr 0 0 0
    $fc = $ws3.Range('D2').FormatConditions.Add(1, 3, '=1')
    $fc.Interior.Color = Bgr 0 112 192
    $fc.Font.Color = Bgr 255 255 255

    Save-Workbook $wb $PSScriptRoot
}
