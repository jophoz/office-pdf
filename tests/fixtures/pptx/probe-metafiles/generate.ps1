# probe-metafiles: vector pictures on slides. Theme fonts Calibri, 16:9.
# probe.emf and probe.wmf (drawn through GDI: rectangle, ellipse, polygon,
# polyline, a Bezier path, bold Arial text, 4 x 3 inches) and probe.svg
# (400 x 300) from New-ProbeMetafiles.
#
# Slides, in order:
# 1. EMF, WMF and SVG side by side, 280 x 210 pt each.
# 2-4. EMF, WMF and SVG each at its own size (AddPicture -1, -1) at 40, 40.
#
# Measures (docs/MEASUREMENTS.md, "Metafiles"): the size PowerPoint gives
# a metafile, where its drawing falls in the box, and that it exports them
# as vectors.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$scratch = New-ScratchDir
try {
    New-ProbeMetafiles $scratch
    Use-PowerPoint {
        param($pp)
        $pres = $pp.Presentations.Add(0)
        $master = $pres.SlideMaster
        $fonts = $master.Theme.ThemeFontScheme
        $fonts.MajorFont.Item(1).Name = 'Calibri'
        $fonts.MinorFont.Item(1).Name = 'Calibri'
        $blank = $master.CustomLayouts.Item(7)
        $files = 'probe.emf', 'probe.wmf', 'probe.svg'
        $s = $pres.Slides.AddSlide(1, $blank)
        $left = 20
        foreach ($f in $files) {
            # LinkToFile = false, SaveWithDocument = true
            [void]$s.Shapes.AddPicture("$scratch\$f", 0, -1, $left, 150, 280, 210)
            $left += 320
        }
        foreach ($f in $files) {
            $s = $pres.Slides.AddSlide($pres.Slides.Count + 1, $blank)
            [void]$s.Shapes.AddPicture("$scratch\$f", 0, -1, 40, 40, -1, -1)
        }
        Save-Presentation $pres $PSScriptRoot
    }
} finally {
    Remove-Item -Recurse -Force $scratch -ErrorAction SilentlyContinue
}
