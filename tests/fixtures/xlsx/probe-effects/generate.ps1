# probe-effects: shadows and glows of shapes on a sheet (sombra e brilho),
# as pptx/probe-effects has them on slides. Calibri 11 as the Normal font.
#
# Sheet "Efeitos", 3 columns by 4 rows of 100 x 60 pt boxes, in reading
# order: shadow without blur, 10 pt down right; blur 4 pt without offset;
# blur 10 pt offset, 40 %; blur 30 pt; the soft shadow under an ellipse,
# under an outline and under a line; under a text box without a fill; glow
# of 5 and 10 pt; a group with the soft shadow; the theme's third effect
# (effectRef 3). A picture of its own anchor with the soft shadow last.
# Sheet "Escala": the first three at 60 %.
# Sheet "Outros", at 80 %: inner shadow, soft edge and reflection on a box
# with an outline and text; the last two on a group; a gradient fill, plain
# and reflected; a picture with the soft edge and with the reflection.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Get-Bgr([int]$Rgb) {
    (($Rgb -band 0xFF) -shl 16) -bor ($Rgb -band 0xFF00) -bor (($Rgb -shr 16) -band 0xFF)
}

function Get-Shadow([double]$Blur, [double]$Dist, [int]$Alpha) {
    '<a:outerShdw blurRad="{0}" dist="{1}" dir="2700000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="{2}"/></a:srgbClr></a:outerShdw>' -f `
        [int]($Blur * 12700), [int]($Dist * 12700), ($Alpha * 1000)
}

function Get-Glow([double]$Radius, [int]$Alpha) {
    '<a:glow rad="{0}"><a:srgbClr val="FF0000"><a:alpha val="{1}"/></a:srgbClr></a:glow>' -f `
        [int]($Radius * 12700), ($Alpha * 1000)
}

$soft = Get-Shadow 10 10 40
$effects = @(
    (Get-Shadow 0 10 100), (Get-Shadow 4 0 100), $soft, (Get-Shadow 30 0 100),
    $soft, $soft, $soft, $soft, (Get-Glow 5 100), (Get-Glow 10 40), $soft, $null, $soft)

$inner = '<a:innerShdw blurRad="127000" dist="63500" dir="2700000"><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:innerShdw>'
$edge = '<a:softEdge rad="127000"/>'
$mirror = '<a:reflection stA="80000" endA="0" endPos="50000" dist="25400" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>'
$others = @($inner, $edge, $mirror, $edge, $mirror, '', $mirror, $edge, $mirror)

$scratch = New-ScratchDir
try {
    Add-Type -AssemblyName System.Drawing
    $bmp = New-Object Drawing.Bitmap 200, 120
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.Clear([Drawing.Color]::FromArgb(250, 240, 210))
    $g.FillEllipse([Drawing.Brushes]::SeaGreen, 40, 10, 120, 100)
    $g.Dispose()
    $bmp.Save("$scratch\marks.png", [Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()

    Use-Excel {
        param($xl)
        $wb = $xl.Workbooks.Add()
        $wb.Styles.Item('Normal').Font.Name = 'Calibri'
        $wb.Styles.Item('Normal').Font.Size = 11
        while ($wb.Worksheets.Count -lt 3) { [void]$wb.Worksheets.Add() }
        $script:n = 0
        $script:ws = $null
        function Get-Spot { @((30 + 145 * ($script:n % 3)), (25 + 105 * [math]::Floor($script:n / 3))) }
        function Set-Name($x) {
            $x.Name = "E$($script:n)"
            $script:n++
            $x
        }
        function New-Box([int]$Type = 1) {
            $p = Get-Spot
            $x = $script:ws.Shapes.AddShape($Type, $p[0], $p[1], 100, 60)
            $x.Fill.ForeColor.RGB = Get-Bgr 0x4472C4
            $x.Line.Visible = 0
            Set-Name $x
        }

        $script:ws = $wb.Worksheets.Item(1)
        $script:ws.Name = 'Efeitos'
        for ($i = 0; $i -lt 4; $i++) { $x = New-Box }
        $x = New-Box 9                                       # oval
        $x = New-Box
        $x.Fill.Visible = 0
        $x.Line.Visible = -1
        $x.Line.Weight = 3
        $x.Line.ForeColor.RGB = Get-Bgr 0x70AD47
        $p = Get-Spot
        $x = $script:ws.Shapes.AddLine($p[0], $p[1], $p[0] + 100, $p[1] + 60)
        $x.Line.Weight = 3
        $x.Line.ForeColor.RGB = Get-Bgr 0x4472C4
        $x = Set-Name $x
        $p = Get-Spot
        $x = $script:ws.Shapes.AddTextbox(1, $p[0], $p[1], 100, 60)
        $x.TextFrame2.TextRange.Text = 'Efeito'
        $x.TextFrame2.TextRange.Font.Size = 28
        $x.Fill.Visible = 0
        $x.Line.Visible = 0
        $x = Set-Name $x
        $x = New-Box
        $x = New-Box
        $p = Get-Spot
        $a = $script:ws.Shapes.AddShape(1, $p[0], $p[1], 65, 40)
        $b = $script:ws.Shapes.AddShape(9, $p[0] + 35, $p[1] + 20, 65, 40)
        $a.Name = 'GA'
        $b.Name = 'GB'
        $x = Set-Name $script:ws.Shapes.Range(@('GA', 'GB')).Group()
        $x = New-Box
        $p = Get-Spot
        $x = Set-Name $script:ws.Shapes.AddPicture("$scratch\marks.png", 0, -1, $p[0], $p[1], 100, 60)

        $script:n = 0
        $script:ws = $wb.Worksheets.Item(2)
        $script:ws.Name = 'Escala'
        $script:ws.PageSetup.Zoom = 60
        for ($i = 0; $i -lt 3; $i++) { $x = New-Box }

        $script:n = 0
        $script:ws = $wb.Worksheets.Item(3)
        $script:ws.Name = 'Outros'
        $script:ws.PageSetup.Zoom = 80
        for ($i = 0; $i -lt 3; $i++) {
            $x = New-Box
            $x.Line.Visible = -1
            $x.Line.Weight = 3
            $x.Line.ForeColor.RGB = Get-Bgr 0x70AD47
            $x.TextFrame2.TextRange.Text = 'Efeito'
        }
        for ($i = 0; $i -lt 2; $i++) {
            $p = Get-Spot
            $a = $script:ws.Shapes.AddShape(1, $p[0], $p[1], 65, 40)
            $b = $script:ws.Shapes.AddShape(9, $p[0] + 35, $p[1] + 20, 65, 40)
            $a.Name = "GA$i"
            $b.Name = "GB$i"
            $x = Set-Name $script:ws.Shapes.Range(@("GA$i", "GB$i")).Group()
        }
        for ($i = 0; $i -lt 2; $i++) {
            $x = New-Box
            $x.Fill.TwoColorGradient(1, 1)
            $x.Fill.ForeColor.RGB = Get-Bgr 0xFFC000
            $x.Fill.BackColor.RGB = Get-Bgr 0x4472C4
        }
        for ($i = 0; $i -lt 2; $i++) {
            $p = Get-Spot
            $x = Set-Name $script:ws.Shapes.AddPicture("$scratch\marks.png", 0, -1, $p[0], $p[1], 100, 60)
        }

        $xlsx = Join-Path $PSScriptRoot 'input.xlsx'
        Remove-Item $xlsx -ErrorAction SilentlyContinue
        $wb.SaveAs($xlsx, 51)                                # xlOpenXMLWorkbook
        $wb.Close($false)
        Release-Com $wb

        $edits = @{}
        foreach ($s in @(@(1, $effects, 10, 10), @(2, $effects[0..2], -1, -1), @(3, $others, 3, 4))) {
            $list = $s[1]
            $groups = $s[2..3]
            $edits["xl/drawings/drawing$($s[0]).xml"] = {
                param($x)
                $x = $x -creplace '<a:extLst>(?:(?!</a:extLst>).)*</a:extLst></xdr:spPr>', '</xdr:spPr>'
                $x = $x -creplace '<a:effectLst/>', ''
                for ($i = 0; $i -lt $list.Count; $i++) {
                    if ($null -eq $list[$i]) {
                        $x = Set-First $x "(name=`"E$i`".*?<a:effectRef idx=)`"\d+`"" '$1"3"'
                        continue
                    }
                    $tag = if ($groups -contains $i) { 'xdr:grpSpPr' } else { 'xdr:spPr' }
                    $x = Set-First $x "(name=`"E$i`".*?)</$tag>" "`$1<a:effectLst>$($list[$i])</a:effectLst></$tag>"
                }
                $x
            }.GetNewClosure()
        }
        Edit-PackageParts $xlsx $edits
        Write-Host "  $xlsx"
        $pdf = Join-Path $PSScriptRoot 'reference.pdf'
        Remove-Item $pdf -ErrorAction SilentlyContinue
        $wb = $xl.Workbooks.Open($xlsx, 0, $true)
        $wb.ExportAsFixedFormat(0, $pdf)                     # xlTypePDF
        $wb.Close($false)
        Release-Com $wb
        Write-Host "  $pdf"
    }
} finally {
    Remove-Item -Recurse -Force $scratch
}
