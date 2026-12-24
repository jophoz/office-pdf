# probe-charts: charts (P7) as PowerPoint lays them out, with the data
# PowerPoint gives a new chart (three series over four categories). Theme
# fonts Calibri.
#
# Slides, in order:
# 1. Clustered columns, 600 x 360 pt.
# 2. Clustered columns, 360 x 220 pt (what scales with the chart).
# 3. Clustered bars.
# 4. Lines with markers.
# 5. Pie.
# 6. Stacked columns with a title and the legend on the right.
# 7. Areas.
# 8. Scatter.
# 9. Doughnut.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

Use-PowerPoint {
    param($pp)
    # With a window: charts fail through COM without one.
    $pres = $pp.Presentations.Add(-1)
    $fonts = $pres.SlideMaster.Theme.ThemeFontScheme
    $fonts.MajorFont.Item(1).Name = 'Calibri'
    $fonts.MinorFont.Item(1).Name = 'Calibri'
    $blank = $pres.SlideMaster.CustomLayouts.Item(7)

    function New-Chart([int]$Type, [float]$W = 600, [float]$H = 360) {
        $s = $pres.Slides.AddSlide($pres.Slides.Count + 1, $blank)
        $shape = $s.Shapes.AddChart2(-1, $Type, 40, 40, $W, $H)
        $shape.Chart.ChartData.Workbook.Close()
        $shape.Chart
    }

    $null = New-Chart 51                 # xlColumnClustered
    $null = New-Chart 51 360 220
    $null = New-Chart 57                 # xlBarClustered
    $null = New-Chart 65                 # xlLineMarkers
    $null = New-Chart 5                  # xlPie
    $c = New-Chart 52                    # xlColumnStacked
    $c.HasTitle = $true
    $c.ChartTitle.Text = 'Vendas por trimestre'
    $c.Legend.Position = -4152           # xlLegendPositionRight
    $null = New-Chart 1                  # xlArea
    $null = New-Chart -4169              # xlXYScatter
    $null = New-Chart -4120              # xlDoughnut

    Save-Presentation $pres $PSScriptRoot
}
