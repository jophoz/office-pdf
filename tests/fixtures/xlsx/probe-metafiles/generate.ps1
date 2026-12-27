# probe-metafiles: vector pictures in a sheet. Normal font Calibri 11, A4.
# probe.emf and probe.wmf (drawn through GDI: rectangle, ellipse, polygon,
# polyline, a Bezier path, bold Arial text, 4 x 3 inches) and probe.svg
# (400 x 300) from New-ProbeMetafiles.
#
# Pictures: EMF, WMF and SVG from the top, each 180 x 135 pt on the right
# and, EMF and SVG, at its own size (AddPicture -1, -1) on the left. The
# WMF is left out at its own size: Excel reads its placeable header's
# units as pixels (4000 x 3000 at 1000 per inch comes out 3000 x 2250 pt)
# and it would spread over many pages.
#
# Measures (docs/MEASUREMENTS.md, "Metafiles"): the size Excel gives a
# metafile, where its drawing falls in the box, and that it exports them
# as vectors.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$scratch = New-ScratchDir
try {
    New-ProbeMetafiles $scratch
    Use-Excel {
        param($xl)
        $wb = $xl.Workbooks.Add()
        $normal = $wb.Styles.Item('Normal').Font
        $normal.Name = 'Calibri'
        $normal.Size = 11
        $ws = $wb.Worksheets.Item(1)
        $ws.PageSetup.PaperSize = 9
        $ws.Cells(1, 1).Value2 = 'probe-metafiles'
        $top = 30
        foreach ($f in 'probe.emf', 'probe.wmf', 'probe.svg') {
            # LinkToFile = false, SaveWithDocument = true
            $height = 135
            if ($f -ne 'probe.wmf') {
                $own = $ws.Shapes.AddPicture("$scratch\$f", 0, -1, 20, $top, -1, -1)
                $own.Name = "$f own size"
                $height = [Math]::Max($own.Height, $height)
            }
            $box = $ws.Shapes.AddPicture("$scratch\$f", 0, -1, 340, $top, 180, 135)
            $box.Name = "$f 180 x 135"
            $top += $height + 20
        }
        Save-Workbook $wb $PSScriptRoot
    }
} finally {
    Remove-Item -Recurse -Force $scratch -ErrorAction SilentlyContinue
}
