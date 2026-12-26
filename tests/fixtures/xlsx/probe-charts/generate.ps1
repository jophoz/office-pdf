# probe-charts: charts as Excel prints them (the Normal font and the
# theme's fonts Calibri),
# with the data PowerPoint gives a new chart (three series over four
# categories) in A1:D5 of each sheet and the chart below it (left 20 pt,
# top 100 pt), in Excel's default style.
#
# Sheets, in order:
# 1. Clustered columns, 450 x 270 pt.
# 2. Clustered columns, 300 x 180 pt (what scales with the chart).
# 3. Clustered bars.
# 4. Lines with markers.
# 5. Pie.
# 6. Stacked columns with a title and the legend on the right.
# 7. Areas.
# 8. Scatter.
# 9. Doughnut.
# 10. Pie, 300 x 180 pt.
# 11. Pie, 260 x 400 pt (narrower than tall).
#
# Measures (docs/MEASUREMENTS.md, "Gráficos no Excel"): whether Excel lays
# a chart out as PowerPoint does.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    # The theme's fonts too: this machine's Excel lacks Aptos Narrow and
    # draws chart text in Calibri.
    $fonts = $wb.Theme.ThemeFontScheme
    $fonts.MinorFont.Item(1).Name = 'Calibri'   # msoThemeLatin
    $fonts.MajorFont.Item(1).Name = 'Calibri Light'
    $charts = @(
        @{ Name = 'Colunas'; Type = 51 },                  # xlColumnClustered
        @{ Name = 'Pequeno'; Type = 51; W = 300; H = 180 },
        @{ Name = 'Barras'; Type = 57 },                   # xlBarClustered
        @{ Name = 'Linhas'; Type = 65 },                   # xlLineMarkers
        @{ Name = 'Pizza'; Type = 5 },                     # xlPie
        @{ Name = 'Empilhadas'; Type = 52; Title = 'Vendas por trimestre'; Right = $true },
        @{ Name = 'Áreas'; Type = 1 },                     # xlArea
        @{ Name = 'Dispersão'; Type = -4169 },             # xlXYScatter
        @{ Name = 'Rosca'; Type = -4120 },                 # xlDoughnut
        @{ Name = 'Pizza pequena'; Type = 5; W = 300; H = 180 },
        @{ Name = 'Pizza alta'; Type = 5; W = 260; H = 400 }
    )
    while ($wb.Worksheets.Count -lt $charts.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    $values = @((4.3, 2.4, 2), (2.5, 4.4, 2), (3.5, 1.8, 3), (4.5, 2.8, 5))
    for ($k = 0; $k -lt $charts.Count; $k++) {
        $c = $charts[$k]
        $ws = $wb.Worksheets.Item($k + 1)
        $ws.Name = $c.Name
        $ws.Range('B1:D1').Value2 = @('Série 1', 'Série 2', 'Série 3')
        for ($r = 0; $r -lt 4; $r++) {
            $ws.Cells($r + 2, 1).Value2 = "Categoria $($r + 1)"
            for ($s = 0; $s -lt 3; $s++) { $ws.Cells($r + 2, $s + 2).Value2 = [double]$values[$r][$s] }
        }
        $w = if ($c.ContainsKey('W')) { $c.W } else { 450 }
        $h = if ($c.ContainsKey('H')) { $c.H } else { 270 }
        $shape = $ws.Shapes.AddChart2(-1, $c.Type, 20, 100, $w, $h)
        $chart = $shape.Chart
        $chart.SetSourceData($ws.Range('A1:D5'))
        if ($c.ContainsKey('Title')) {
            $chart.HasTitle = $true
            $chart.ChartTitle.Text = $c.Title
        }
        if ($c.ContainsKey('Right')) { $chart.Legend.Position = -4152 }   # xlLegendPositionRight
    }
    $wb.Worksheets.Item(1).Activate()
    Save-Workbook $wb $PSScriptRoot
}
