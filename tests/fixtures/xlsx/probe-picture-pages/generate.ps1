# probe-picture-pages: pictures against pagination (X5 pictures). Normal
# font Calibri 11, A4, default margins. The picture is a 600x300 PNG of two
# flat colours with a diagonal, so a cut or a stretch shows.
#
# Sheets, in order:
# - Quebra: A1:C40 filled; a 200x100 pt picture from B30 that crosses the
#   page break after row 47 (manual break before row 34).
# - Recorte: the picture cropped 25 % on the left and 10 % on top, 200 pt
#   wide, at C3.
# - Escala: the picture 200 pt wide at B3 on a sheet printed at 60 %.
# - SoImagem: no cell values, only the picture at D10.
# - Ocultas: one picture hidden, one not printed (PrintObject off), one
#   visible at B2 (only that one prints); A1 holds text.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Fill-Grid($ws, [int]$rows, [int]$cols) {
    $data = New-Object 'object[,]' $rows, $cols
    for ($r = 0; $r -lt $rows; $r++) {
        for ($c = 0; $c -lt $cols; $c++) {
            $data[$r, $c] = [string][char](65 + $c) + ($r + 1)
        }
    }
    $range = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($rows, $cols))
    $range.Value2 = $data
}

function Add-Picture($ws, [string]$file, [string]$cell, [double]$width) {
    $c = $ws.Range($cell)
    # LinkToFile = false, SaveWithDocument = true, keep the 2:1 aspect.
    $ws.Shapes.AddPicture($file, 0, -1, $c.Left, $c.Top, $width, $width / 2)
}

$scratch = New-ScratchDir
try {
    Add-Type -AssemblyName System.Drawing
    $bmp = New-Object Drawing.Bitmap 600, 300
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.Clear([Drawing.Color]::FromArgb(68, 114, 196))
    $g.FillRectangle([Drawing.Brushes]::Orange, 300, 0, 300, 300)
    $pen = New-Object Drawing.Pen ([Drawing.Color]::Black), 12
    $g.DrawLine($pen, 0, 0, 600, 300)
    $g.Dispose()
    $png = "$scratch\pic.png"
    $bmp.Save($png, [Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()

    Use-Excel {
        param($xl)
        $wb = $xl.Workbooks.Add()
        $normal = $wb.Styles.Item('Normal').Font
        Set-ComInvariant $normal 'Name' 'Calibri'
        Set-ComInvariant $normal 'Size' ([double]11)
        $names = 'Quebra', 'Recorte', 'Escala', 'SoImagem', 'Ocultas'
        while ($wb.Worksheets.Count -lt $names.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
        for ($i = 0; $i -lt $names.Count; $i++) { $wb.Worksheets.Item($i + 1).Name = $names[$i] }

        $ws = $wb.Worksheets.Item('Quebra')
        Fill-Grid $ws 40 3
        [void]$ws.HPageBreaks.Add($ws.Range('A34'))
        [void](Add-Picture $ws $png 'B30' 200)

        $ws = $wb.Worksheets.Item('Recorte')
        $s = Add-Picture $ws $png 'C3' 200
        $s.PictureFormat.CropLeft = 75   # points of the picture as inserted
        $s.PictureFormat.CropTop = 10
        Set-ComInvariant $ws.Range('A1') 'Value2' 'recorte'

        $ws = $wb.Worksheets.Item('Escala')
        Fill-Grid $ws 10 2
        [void](Add-Picture $ws $png 'B3' 200)
        $ws.PageSetup.Zoom = 60

        $ws = $wb.Worksheets.Item('SoImagem')
        [void](Add-Picture $ws $png 'D10' 200)

        $ws = $wb.Worksheets.Item('Ocultas')
        Set-ComInvariant $ws.Range('A1') 'Value2' 'ocultas'
        $h = Add-Picture $ws $png 'D2' 100
        $h.Visible = 0
        $n = Add-Picture $ws $png 'D10' 100
        $n.ControlFormat.PrintObject = $false
        [void](Add-Picture $ws $png 'B2' 100)

        $wb.Worksheets.Item(1).Activate()
        Save-Workbook $wb $PSScriptRoot
    }
} finally {
    Remove-Item -Recurse -Force $scratch -ErrorAction SilentlyContinue
}
