# probe-header-pictures: pictures in headers and footers (&G). Normal font
# Calibri 11, A4, default margins. Each sheet is a small bordered grid
# (A1:C5) with one page.
#
# Pictures: photo.jpg (800 x 400), flat.png (two flat colours, 400 x 200),
# alpha.png (400 x 200, half transparent) and probe.emf (New-ProbeMetafiles,
# 4 x 3 inches). Sizes set through the object model, in points.
#
# Sheets, in order:
# - Simples: centre header the photo at 144 x 72; left footer flat.png at
#   72 x 36; right header "antes &G depois" with alpha.png at 72 x 36.
# - Linhas: centre header "acima", the photo at 72 x 36 and "abaixo" on
#   three lines; centre footer "um", flat.png at 72 x 36 on two lines.
# - Alta: centre header the photo at 200 x 100, taller than the top
#   margin; right footer flat.png at 72 x 36.
# - Escala: 50 % zoom, centre header the photo at 144 x 72 (the header
#   scales with the document, the default).
# - NaoEscala: the same with scaleWithDoc off.
# - Metafile: centre footer probe.emf at 144 x 108.
# - Primeira: different first page (A1:C80, two pages): first page's
#   left header flat.png at 72 x 36, the other pages' text "outras".
#
# Measures (docs/MEASUREMENTS.md, "Imagens no cabeçalho"): where Excel puts
# a header picture against the section's text and the margins, and how it
# scales.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Fill-Grid($ws) {
    $data = New-Object 'object[,]' 5, 3
    for ($r = 0; $r -lt 5; $r++) {
        for ($c = 0; $c -lt 3; $c++) { $data[$r, $c] = [string][char](65 + $c) + ($r + 1) }
    }
    $range = $ws.Range('A1:C5')
    $range.Value2 = $data
    foreach ($edge in 7, 8, 9, 10, 11, 12) {
        $b = $range.Borders.Item($edge)
        $b.LineStyle = 1
        $b.Weight = 2
    }
}

function Set-HeaderPicture($picture, [string]$path, [double]$w, [double]$h) {
    $picture.Filename = $path
    $picture.LockAspectRatio = 0
    $picture.Width = $w
    $picture.Height = $h
}

$scratch = New-ScratchDir
try {
    $photo = New-PhotoBitmap 800 400
    Save-Jpeg $photo "$scratch\photo.jpg" 92
    $photo.Dispose()
    $flat = New-Object Drawing.Bitmap 400, 200
    $g = [Drawing.Graphics]::FromImage($flat)
    $g.Clear([Drawing.Color]::FromArgb(68, 114, 196))
    $g.FillRectangle([Drawing.Brushes]::Orange, 200, 0, 200, 200)
    $g.Dispose()
    $flat.Save("$scratch\flat.png", [Drawing.Imaging.ImageFormat]::Png)
    $flat.Dispose()
    $alpha = New-Object Drawing.Bitmap 400, 200, ([Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [Drawing.Graphics]::FromImage($alpha)
    $g.Clear([Drawing.Color]::FromArgb(128, 200, 30, 30))
    $g.FillEllipse([Drawing.Brushes]::DarkGreen, 100, 30, 200, 140)
    $g.Dispose()
    $alpha.Save("$scratch\alpha.png", [Drawing.Imaging.ImageFormat]::Png)
    $alpha.Dispose()
    New-ProbeMetafiles $scratch

    Use-Excel {
        param($xl)
        $wb = $xl.Workbooks.Add()
        $normal = $wb.Styles.Item('Normal').Font
        Set-ComInvariant $normal 'Name' 'Calibri'
        Set-ComInvariant $normal 'Size' ([double]11)
        $names = 'Simples', 'Linhas', 'Alta', 'Escala', 'NaoEscala', 'Metafile', 'Primeira'
        while ($wb.Worksheets.Count -lt $names.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
        for ($i = 0; $i -lt $names.Count; $i++) { $wb.Worksheets.Item($i + 1).Name = $names[$i] }
        foreach ($name in $names) {
            $ws = $wb.Worksheets.Item($name)
            Fill-Grid $ws
            $ws.PageSetup.PaperSize = 9
        }

        $ps = $wb.Worksheets.Item('Simples').PageSetup
        Set-HeaderPicture $ps.CenterHeaderPicture "$scratch\photo.jpg" 144 72
        $ps.CenterHeader = '&G'
        Set-HeaderPicture $ps.LeftFooterPicture "$scratch\flat.png" 72 36
        $ps.LeftFooter = '&G'
        Set-HeaderPicture $ps.RightHeaderPicture "$scratch\alpha.png" 72 36
        $ps.RightHeader = 'antes &G depois'

        $ps = $wb.Worksheets.Item('Linhas').PageSetup
        Set-HeaderPicture $ps.CenterHeaderPicture "$scratch\photo.jpg" 72 36
        $ps.CenterHeader = "acima`n&G`nabaixo"
        Set-HeaderPicture $ps.CenterFooterPicture "$scratch\flat.png" 72 36
        $ps.CenterFooter = "um`n&G"

        $ps = $wb.Worksheets.Item('Alta').PageSetup
        Set-HeaderPicture $ps.CenterHeaderPicture "$scratch\photo.jpg" 200 100
        $ps.CenterHeader = '&G'
        Set-HeaderPicture $ps.RightFooterPicture "$scratch\flat.png" 72 36
        $ps.RightFooter = '&G'

        foreach ($name in 'Escala', 'NaoEscala') {
            $ps = $wb.Worksheets.Item($name).PageSetup
            $ps.Zoom = 50
            if ($name -eq 'NaoEscala') { $ps.ScaleWithDocHeaderFooter = $false }
            Set-HeaderPicture $ps.CenterHeaderPicture "$scratch\photo.jpg" 144 72
            $ps.CenterHeader = '&G'
        }

        $ps = $wb.Worksheets.Item('Metafile').PageSetup
        Set-HeaderPicture $ps.CenterFooterPicture "$scratch\probe.emf" 144 108
        $ps.CenterFooter = '&G'

        $ws = $wb.Worksheets.Item('Primeira')
        $ws.Range('A6:C80').Value2 = 'x'
        $ps = $ws.PageSetup
        $ps.DifferentFirstPageHeaderFooter = $true
        $first = $ps.FirstPage.LeftHeader
        Set-HeaderPicture $first.Picture "$scratch\flat.png" 72 36
        $first.Text = '&G'
        $ps.CenterHeader = 'outras'

        $wb.Worksheets.Item(1).Activate()
        Save-Workbook $wb $PSScriptRoot
    }
} finally {
    Remove-Item -Recurse -Force $scratch -ErrorAction SilentlyContinue
}
