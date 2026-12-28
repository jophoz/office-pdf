# probe-chart-details: what a chart shows beyond its series (P7). Theme
# fonts Calibri, one chart of 420 x 260 pt to a 460 x 300 pt slide, with the
# data PowerPoint gives a new chart. A chart of each type is made once and
# its slide duplicated (each new chart starts an Excel); what the object
# model refuses without the workbook goes into the XML.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$columns, $bars, $stacked, $lines, $area, $pie, $ring, $dots, $curves, $radar, $bubbles =
    51, 57, 52, 65, 1, 5, -4120, -4169, 72, -4151, 15

function Set-Labels($Chart, [int]$Position, [int[]]$Which = @()) {
    for ($i = 1; $i -le $Chart.SeriesCollection().Count; $i++) {
        if ($Which.Count -and $Which -notcontains $i) { continue }
        $s = $Chart.SeriesCollection($i)
        $s.HasDataLabels = $true
        if ($Position) { $s.DataLabels().Position = $Position }
    }
}
function Set-AxisTitles($Chart) {
    foreach ($a in 1, 2) {
        $axis = $Chart.Axes($a)
        $axis.HasTitle = $true
        $axis.AxisTitle.Text = @('', 'Eixo das categorias', 'Eixo dos valores')[$a]
    }
}
function Get-Layout([string]$Target, [double[]]$Box) {
    $x, $y, $w, $h = $Box | ForEach-Object { $_.ToString([cultureinfo]::InvariantCulture) }
    $inner = if ($Target) { "<c:layoutTarget val=`"$Target`"/>" } else { '' }
    $size = if ($Box.Count -gt 2) { "<c:w val=`"$w`"/><c:h val=`"$h`"/>" } else { '' }
    "<c:layout><c:manualLayout>$inner<c:xMode val=`"edge`"/><c:yMode val=`"edge`"/><c:x val=`"$x`"/><c:y val=`"$y`"/>$size</c:manualLayout></c:layout>"
}
function Set-PlotLayout([string]$X, [string]$Layout) {
    Set-First $X '<c:plotArea>\s*(<c:layout\s*/>|<c:layout>.*?</c:layout>)?' "<c:plotArea>$Layout"
}
function Set-Categories([string]$X, [string[]]$Names) {
    for ($i = 0; $i -lt $Names.Count; $i++) {
        $X = $X -creplace "(<c:cat>(?:(?!</c:cat>).)*?<c:pt idx=`"$i`"><c:v>)[^<]*", "`${1}$($Names[$i])"
    }
    $X
}

# Per slide: the chart type, what the object model changes and what the XML
# does.
$cases = @(
    @($columns, { param($c) Set-Labels $c 2 }),                  #  1 outside end
    @($columns, { param($c) Set-Labels $c -4108 }),              #  2 centre
    @($columns, { param($c) Set-Labels $c 3 }),                  #  3 inside end
    @($columns, { param($c) Set-Labels $c 4 }),                  #  4 inside base
    @($bars, { param($c) Set-Labels $c 2 }),                     #  5
    @($stacked, { param($c) Set-Labels $c -4108 }),              #  6
    @($lines, { param($c) Set-Labels $c 0 @(1) }),               #  7 above
    @($lines, { param($c) Set-Labels $c -4152 @(1); Set-Labels $c 1 @(2); Set-Labels $c -4131 @(3) }), # 8 right, below, left
    @($area, { param($c) Set-Labels $c 0 }),                     #  9
    @($pie, { param($c) Set-Labels $c 5 }),                      # 10 best fit
    @($pie, { param($c) Set-Labels $c 2; $l = $c.SeriesCollection(1).DataLabels(); $l.ShowPercentage = $true; $l.ShowValue = $false; $l.ShowCategoryName = $true }), # 11
    @($pie, { param($c) Set-Labels $c 3; $l = $c.SeriesCollection(1).DataLabels(); $l.ShowPercentage = $true }), # 12
    @($ring, { param($c) Set-Labels $c 0; $l = $c.SeriesCollection(1).DataLabels(); $l.ShowPercentage = $true; $l.ShowValue = $false }), # 13
    @($dots, { param($c) Set-Labels $c 0 }),                     # 14
    @($columns, { param($c) Set-AxisTitles $c }),                # 15
    @($bars, { param($c) Set-AxisTitles $c }),                   # 16
    @($lines, { param($c) foreach ($i in 1..3) { $c.SeriesCollection($i).Smooth = $true } }), # 17
    @($curves, {}),                                              # 18
    @($columns, {}, { param($x) Set-PlotLayout $x (Get-Layout 'inner' @(0.2, 0.2, 0.6, 0.5)) }), # 19
    @($columns, {}, { param($x) Set-PlotLayout $x (Get-Layout 'outer' @(0.1, 0.2, 0.7, 0.6)) }), # 20
    @($columns, { param($c) $c.HasTitle = $true; $c.ChartTitle.Text = 'Titulo movido' }, { # 21
            param($x)
            $x = Set-First $x '(<c:title>.*?</c:tx>)(<c:layout\s*/>)?' "`$1$(Get-Layout '' @(0.05, 0.1))"
            Set-First $x '(<c:legendPos val="\w+"\s*/>)(<c:layout\s*/>)?' "`$1$(Get-Layout '' @(0.6, 0.05, 0.35, 0.2))"
        }),
    @($columns, { param($c) $c.HasTitle = $true; $c.ChartTitle.Text = 'Legenda em cima'; $c.Legend.Position = -4160 }), # 22
    @($columns, { param($c) $s = $c.SeriesCollection(3); $s.ChartType = 65; $s.AxisGroup = 2 }), # 23 secondary axis
    @($columns, { param($c) $c.Axes(2).ScaleType = -4133 }, { # 24 logarithmic
            param($x)
            $x -creplace '<c:v>4\.3</c:v>', '<c:v>430</c:v>' -creplace '<c:v>4\.4</c:v>', '<c:v>44</c:v>'
        }),
    @($columns, { param($c) $null = $c.SeriesCollection(1).Trendlines().Add(-4132) }), # 25
    @($columns, { param($c) $null = $c.SeriesCollection(1).ErrorBar(1, 1, 1, 0.5); $null = $c.SeriesCollection(2).ErrorBar(1, 1, 2, 10) }), # 26
    @($columns, {}, { param($x) Set-Categories $x @('Regiao Norte e Nordeste', 'Regiao Sul', 'Regiao Centro-Oeste do pais', 'Sudeste') }), # 27
    @($columns, { param($c) $c.Axes(1).TickLabels.Orientation = 45 }), # 28
    @($columns, { param($c) $a = $c.Axes(2); $a.HasMinorGridlines = $true; $a.MinorTickMark = 3; $a.MajorTickMark = 4; $a.Format.Line.Visible = -1 }), # 29
    @($columns, { param($c) $c.Axes(2).ReversePlotOrder = $true }), # 30
    @($lines, { param($c) $c.ChartGroups(1).HasHiLoLines = $true }), # 31
    @($lines, { param($c) $c.ChartGroups(1).HasDropLines = $true }, { # 32 with a blank cell
            param($x)
            Set-First $x '(<c:val>.*?)<c:pt idx="1"><c:v>[^<]*</c:v></c:pt>' '$1'
        }),
    @($columns, { # 33
            param($c)
            Set-Labels $c 2 @(1)
            $l = $c.SeriesCollection(1).DataLabels()
            $l.NumberFormat = '0.00'
            $l.Format.Fill.ForeColor.RGB = 0x99FFFF
            $l.Format.Line.ForeColor.RGB = 0x0000FF
        }),
    @($radar, {}),                                               # 34
    @($bubbles, {}),                                             # 35
    @($columns, { param($c) $c.HasDataTable = $true }),          # 36
    @($columns, {}, { param($x) Set-Categories $x @('Um nome de categoria que nao cabe', 'Outro nome de categoria longo', 'Mais um nome bastante comprido', 'O ultimo nome da lista comprida') -creplace '<a:bodyPr rot="-60000000"', '<a:bodyPr rot="-60000000"' }), # 37
    @($columns, { param($c) $c.Axes(2).MinimumScale = 1; $c.Axes(2).MaximumScale = 5; $c.Axes(2).MajorUnit = 0.5; $c.Axes(2).DisplayUnit = -4105 }) # 38
)

Use-PowerPoint {
    param($pp)
    # With a window: charts fail through COM without one.
    $pres = $pp.Presentations.Add(-1)
    $pres.PageSetup.SlideWidth = 460
    $pres.PageSetup.SlideHeight = 300
    $fonts = $pres.SlideMaster.Theme.ThemeFontScheme
    $fonts.MajorFont.Item(1).Name = 'Calibri'
    $fonts.MinorFont.Item(1).Name = 'Calibri'
    $blank = $pres.SlideMaster.CustomLayouts.Item(7)

    $made = @{}
    foreach ($case in $cases) {
        $type = $case[0]
        $n = $pres.Slides.Count + 1
        if (-not $made[$type]) {
            $s = $pres.Slides.AddSlide($n, $blank)
            $s.Shapes.AddChart2(-1, $type, 20, 20, 420, 260).Chart.ChartData.Workbook.Close()
            # An untouched copy for the next cases, removed at the end.
            $made[$type] = $s
        }
        $copy = $made[$type].Duplicate().Item(1)
        $copy.MoveTo($pres.Slides.Count)
    }
    foreach ($s in $made.Values) { $s.Delete() }
    for ($i = 0; $i -lt $cases.Count; $i++) {
        try { & $cases[$i][1] $pres.Slides.Item($i + 1).Shapes.Item(1).Chart }
        catch { Write-Host "  slide $($i + 1): $($_.Exception.Message)" }
    }
    $pptx = Join-Path $PSScriptRoot 'input.pptx'
    Remove-Item $pptx -ErrorAction SilentlyContinue
    $pres.SaveAs($pptx, 24)                                  # ppSaveAsOpenXMLPresentation
    $pres.Close()
    Release-Com $pres

    # The chart part of each slide, by its relationships.
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($pptx)
    $edits = @{}
    for ($i = 0; $i -lt $cases.Count; $i++) {
        if ($cases[$i].Count -lt 3) { continue }
        $reader = New-Object IO.StreamReader($zip.GetEntry("ppt/slides/_rels/slide$($i + 1).xml.rels").Open())
        $rels = $reader.ReadToEnd()
        $reader.Dispose()
        $edits['ppt/charts/' + [regex]::Match($rels, 'charts/(chart\w+\.xml)').Groups[1].Value] = $cases[$i][2]
    }
    $zip.Dispose()
    Edit-PackageParts $pptx $edits
    Write-Host "  $pptx"
    Export-PresentationPdf $pp $PSScriptRoot
}
