# probe-chart-text: how Excel's chart layout moves with the text size
# (the Normal font Calibri 11). Each sheet has the data of probe-charts in
# A1:D5 and a clustered column chart of 450 x 270 pt at left 20, top 100,
# its text (axes, legend) at one size and its title at another.
#
# Sheets, in order (labels pt / title pt):
# 1. 9 / 14 (Excel's defaults)
# 2. 7 / 14
# 3. 12 / 14
# 4. 16 / 14
# 5. 9 / 10
# 6. 9 / 20
# 7. 9 / no title
# 8. 12 / 14 with the legend on the right
# 9-12. Pies, 7, 9, 12 and 16 / 14: the legend's band with no axis below
#    the plot
# 13-16. Lines with markers, 7, 9, 12 and 16 / 14: the legend's line keys
# 17-19. 7, 9 and 16 / 14 with the legend on the right (12 is sheet 8)
# 20-21. Pies, 9 and 12 / 14, with categories of different widths: each
#    legend entry's gap
# 22-24. Pies, 16 / 14 at 350 and 550 pt wide and 12 / 14 at 300: a legend
#    near the chart's width
# 25-27. Pies, 9 / 14, with the categories 'Categoria' four times,
#    'Série 1' to 'Série 4', and 'Categoria 1' among other widths
# 28-33. Pies, 12 / 14 at 330, 360, 390 and 420 pt wide and 9 / 14 at 220
#    and 260: where the legend starts to tighten
# 34-40. Pies, 9 / 14, tight: the mixed categories at 170 and 200 pt wide,
#    'Série 1' to 'Série 4' at 140 and 160, and three categories at 180,
#    210 and 450
#
# Measures (docs/MEASUREMENTS.md, "Gráficos no Excel"): which distances
# scale with the text and which stay.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    $fonts = $wb.Theme.ThemeFontScheme
    $fonts.MinorFont.Item(1).Name = 'Calibri'   # msoThemeLatin
    $fonts.MajorFont.Item(1).Name = 'Calibri Light'
    $mixed = @('A', 'Categoria longa', 'WW', 'i')
    $cases = @(
        @{ Name = 'L9 T14'; Label = 9; Title = 14 },
        @{ Name = 'L7 T14'; Label = 7; Title = 14 },
        @{ Name = 'L12 T14'; Label = 12; Title = 14 },
        @{ Name = 'L16 T14'; Label = 16; Title = 14 },
        @{ Name = 'L9 T10'; Label = 9; Title = 10 },
        @{ Name = 'L9 T20'; Label = 9; Title = 20 },
        @{ Name = 'L9 sem'; Label = 9; Title = 0 },
        @{ Name = 'L12 direita'; Label = 12; Title = 14; Right = $true },
        @{ Name = 'Pizza L7'; Label = 7; Title = 14; Type = 5 },
        @{ Name = 'Pizza L9'; Label = 9; Title = 14; Type = 5 },
        @{ Name = 'Pizza L12'; Label = 12; Title = 14; Type = 5 },
        @{ Name = 'Pizza L16'; Label = 16; Title = 14; Type = 5 },
        @{ Name = 'Linhas L7'; Label = 7; Title = 14; Type = 65 },
        @{ Name = 'Linhas L9'; Label = 9; Title = 14; Type = 65 },
        @{ Name = 'Linhas L12'; Label = 12; Title = 14; Type = 65 },
        @{ Name = 'Linhas L16'; Label = 16; Title = 14; Type = 65 },
        @{ Name = 'L7 direita'; Label = 7; Title = 14; Right = $true },
        @{ Name = 'L9 direita'; Label = 9; Title = 14; Right = $true },
        @{ Name = 'L16 direita'; Label = 16; Title = 14; Right = $true },
        @{ Name = 'Rótulos L9'; Label = 9; Title = 14; Type = 5; Cats = $mixed },
        @{ Name = 'Rótulos L12'; Label = 12; Title = 14; Type = 5; Cats = $mixed },
        @{ Name = 'Pizza L16 350'; Label = 16; Title = 14; Type = 5; W = 350 },
        @{ Name = 'Pizza L16 550'; Label = 16; Title = 14; Type = 5; W = 550 },
        @{ Name = 'Pizza L12 300'; Label = 12; Title = 14; Type = 5; W = 300 },
        @{ Name = 'Sem número'; Label = 9; Title = 14; Type = 5; Cats = @('Categoria', 'Categoria', 'Categoria', 'Categoria') },
        @{ Name = 'Séries'; Label = 9; Title = 14; Type = 5; Cats = @('Série 1', 'Série 2', 'Série 3', 'Série 4') },
        @{ Name = 'Mistos'; Label = 9; Title = 14; Type = 5; Cats = @('Categoria 1', 'A', 'Categoria longa', 'i') },
        @{ Name = 'Pizza L12 330'; Label = 12; Title = 14; Type = 5; W = 330 },
        @{ Name = 'Pizza L12 360'; Label = 12; Title = 14; Type = 5; W = 360 },
        @{ Name = 'Pizza L12 390'; Label = 12; Title = 14; Type = 5; W = 390 },
        @{ Name = 'Pizza L12 420'; Label = 12; Title = 14; Type = 5; W = 420 },
        @{ Name = 'Pizza L9 220'; Label = 9; Title = 14; Type = 5; W = 220 },
        @{ Name = 'Pizza L9 260'; Label = 9; Title = 14; Type = 5; W = 260 },
        @{ Name = 'Mistos 170'; Label = 9; Title = 14; Type = 5; W = 170; Cats = @('Categoria 1', 'A', 'Categoria longa', 'i') },
        @{ Name = 'Mistos 200'; Label = 9; Title = 14; Type = 5; W = 200; Cats = @('Categoria 1', 'A', 'Categoria longa', 'i') },
        @{ Name = 'Séries 140'; Label = 9; Title = 14; Type = 5; W = 140; Cats = @('Série 1', 'Série 2', 'Série 3', 'Série 4') },
        @{ Name = 'Séries 160'; Label = 9; Title = 14; Type = 5; W = 160; Cats = @('Série 1', 'Série 2', 'Série 3', 'Série 4') },
        @{ Name = 'Três 180'; Label = 9; Title = 14; Type = 5; W = 180; Cats = @('Categoria 1', 'Categoria 2', 'Categoria 3') },
        @{ Name = 'Três 210'; Label = 9; Title = 14; Type = 5; W = 210; Cats = @('Categoria 1', 'Categoria 2', 'Categoria 3') },
        @{ Name = 'Três 450'; Label = 9; Title = 14; Type = 5; Cats = @('Categoria 1', 'Categoria 2', 'Categoria 3') }
    )
    while ($wb.Worksheets.Count -lt $cases.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    $values = @((4.3, 2.4, 2), (2.5, 4.4, 2), (3.5, 1.8, 3), (4.5, 2.8, 5))
    for ($k = 0; $k -lt $cases.Count; $k++) {
        $c = $cases[$k]
        $ws = $wb.Worksheets.Item($k + 1)
        $ws.Name = $c.Name
        $ws.Range('B1:D1').Value2 = @('Série 1', 'Série 2', 'Série 3')
        for ($r = 0; $r -lt 4; $r++) {
            if ($c.ContainsKey('Cats') -and $r -ge $c.Cats.Count) { break }
            $ws.Cells($r + 2, 1).Value2 = if ($c.ContainsKey('Cats')) { $c.Cats[$r] } else { "Categoria $($r + 1)" }
            for ($s = 0; $s -lt 3; $s++) { $ws.Cells($r + 2, $s + 2).Value2 = [double]$values[$r][$s] }
        }
        $type = if ($c.ContainsKey('Type')) { $c.Type } else { 51 }       # xlColumnClustered
        $width = if ($c.ContainsKey('W')) { $c.W } else { 450 }
        $chart = $ws.Shapes.AddChart2(-1, $type, 20, 100, $width, 270).Chart
        $rows = if ($c.ContainsKey('Cats')) { $c.Cats.Count } else { 4 }
        $chart.SetSourceData($ws.Range("A1:D$($rows + 1)"))
        $chart.ChartArea.Format.TextFrame2.TextRange.Font.Size = [double]$c.Label
        if ($c.Title -gt 0) {
            $chart.HasTitle = $true
            $chart.ChartTitle.Text = 'Título do Gráfico'
            $chart.ChartTitle.Format.TextFrame2.TextRange.Font.Size = [double]$c.Title
        } else {
            $chart.HasTitle = $false
        }
        if ($c.ContainsKey('Right')) { $chart.Legend.Position = -4152 }   # xlLegendPositionRight
    }
    $wb.Worksheets.Item(1).Activate()
    Save-Workbook $wb $PSScriptRoot
}
