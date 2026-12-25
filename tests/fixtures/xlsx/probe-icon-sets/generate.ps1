# probe-icon-sets: conditional icon sets as Excel prints them (the Normal
# font Calibri 11). Sheet "Regras", one rule per column over rows 2 to 11
# (1..10 unless said):
#   B three arrows (the default thresholds, 33 and 67 percent); C three
#   traffic lights; D three circled symbols; E five quarters; F three
#   arrows, the icon only; G three arrows reversed; H three arrows at the
#   numbers 4 (>=) and 8 (>); I three arrows, centred values; J three
#   flags with a blank and a text among 0..9; K three arrows, values
#   aligned left.
# Rows 13 to 15 (30 pt): three arrows, bottom, middle and top aligned.
# Rows 17 to 19: three arrows in Calibri 20. Rows 21 to 28: one value
# each in Calibri 8, 14, 28 and 48, Arial 11, Times New Roman 20, Cambria
# 11 and Calibri 11 bold, under one three-arrow rule.
# Sheet "Todos": the twenty icon sets, one per column, over 1..5.
#
# Measures (docs/MEASUREMENTS.md, "Conjuntos de ícones"): the icons'
# drawing and place against the cell edges and the text.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    while ($wb.Worksheets.Count -lt 2) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = 'Regras'
    $ws.Columns('A').ColumnWidth = 2
    $ws.Range('B:K').ColumnWidth = 9
    for ($r = 2; $r -le 11; $r++) {
        for ($c = 2; $c -le 11; $c++) { $ws.Cells($r, $c).Value2 = [double]($r - 1) }
        $ws.Cells($r, 10).Value2 = [double]($r - 2)
    }
    $ws.Range('J5').ClearContents()
    $ws.Range('J8').Value2 = 'texto'
    $ws.Range('B1:K1').Value2 = @('setas', 'semáforo', 'símbolos', 'quartos', 'só ícone', 'invertido', 'números', 'centro', 'vazios', 'esquerda')
    $ws.Range('I2:I11').HorizontalAlignment = -4108   # xlCenter
    $ws.Range('K2:K11').HorizontalAlignment = -4131   # xlLeft

    function Add-Icons($range, [int]$set) {
        $ic = $ws.Range($range).FormatConditions.AddIconSetCondition()
        $ic.IconSet = $wb.IconSets.Item($set)
        $ic
    }
    [void](Add-Icons 'B2:B11' 1)      # xl3Arrows
    [void](Add-Icons 'C2:C11' 4)      # xl3TrafficLights1
    [void](Add-Icons 'D2:D11' 7)      # xl3Symbols
    [void](Add-Icons 'E2:E11' 17)     # xl5Quarters
    $ic = Add-Icons 'F2:F11' 1
    $ic.ShowIconOnly = $true
    $ic = Add-Icons 'G2:G11' 1
    $ic.ReverseOrder = $true
    $ic = Add-Icons 'H2:H11' 1
    $ic.IconCriteria.Item(2).Type = 0       # xlConditionValueNumber
    $ic.IconCriteria.Item(2).Value = 4
    $ic.IconCriteria.Item(2).Operator = 7   # xlGreaterEqual
    $ic.IconCriteria.Item(3).Type = 0
    $ic.IconCriteria.Item(3).Value = 8
    $ic.IconCriteria.Item(3).Operator = 5   # xlGreater
    [void](Add-Icons 'I2:I11' 1)
    [void](Add-Icons 'J2:J11' 3)      # xl3Flags
    [void](Add-Icons 'K2:K11' 1)

    # Rows 13 to 15 at 30 pt, bottom, middle and top; 17 to 19 in Calibri 20.
    $valign = -4107, -4108, -4160
    for ($r = 13; $r -le 15; $r++) {
        $ws.Rows($r).RowHeight = 30
        $ws.Cells($r, 2).Value2 = [double]($r - 12)
        $ws.Cells($r, 2).VerticalAlignment = $valign[$r - 13]
    }
    for ($r = 17; $r -le 19; $r++) {
        $ws.Cells($r, 2).Value2 = [double]($r - 16)
        $ws.Cells($r, 2).Font.Size = 20
    }
    $fonts = @(('Calibri', 8), ('Calibri', 14), ('Calibri', 28), ('Calibri', 48),
        ('Arial', 11), ('Times New Roman', 20), ('Cambria', 11), ('Calibri', 11))
    for ($k = 0; $k -lt $fonts.Count; $k++) {
        $cell = $ws.Cells(21 + $k, 2)
        $cell.Value2 = [double]($k + 1)
        $cell.Font.Name = $fonts[$k][0]
        $cell.Font.Size = [double]$fonts[$k][1]
    }
    $ws.Cells(28, 2).Font.Bold = $true
    [void](Add-Icons 'B13:B15' 1)
    [void](Add-Icons 'B17:B19' 1)
    [void](Add-Icons 'B21:B28' 1)

    $all = $wb.Worksheets.Item(2)
    $all.Name = 'Todos'
    $all.Columns('A').ColumnWidth = 2
    $all.Range('B:U').ColumnWidth = 6
    for ($s = 1; $s -le 20; $s++) {
        $all.Cells(1, $s + 1).Value2 = [double]$s
        for ($r = 2; $r -le 6; $r++) { $all.Cells($r, $s + 1).Value2 = [double]($r - 1) }
        $rng = $all.Range($all.Cells(2, $s + 1), $all.Cells(6, $s + 1))
        $ic = $rng.FormatConditions.AddIconSetCondition()
        $ic.IconSet = $wb.IconSets.Item($s)
    }
    $all.PageSetup.Orientation = 2   # xlLandscape

    Save-Workbook $wb $PSScriptRoot
}
