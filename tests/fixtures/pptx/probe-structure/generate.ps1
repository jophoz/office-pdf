# probe-structure: what of the presentation's structure the PDF export
# follows (P1). Theme fonts pinned to Calibri.
#
# - Slide size 4:3 (720 x 540 pt).
# - Three slides; the second is hidden (SlideShowTransition.Hidden).
# - The third uses the master's "Title Only" layout.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

Use-PowerPoint {
    param($pp)
    $pres = $pp.Presentations.Add(-1)
    $fonts = $pres.SlideMaster.Theme.ThemeFontScheme
    $fonts.MajorFont.Item(1).Name = 'Calibri'
    $fonts.MinorFont.Item(1).Name = 'Calibri'
    $pres.PageSetup.SlideWidth = 720
    $pres.PageSetup.SlideHeight = 540
    $layouts = $pres.SlideMaster.CustomLayouts
    $texts = 'um', 'dois (oculto)', 'três'
    $kinds = 1, 1, 6   # Title, Title, Title Only
    for ($i = 0; $i -lt 3; $i++) {
        $s = $pres.Slides.AddSlide($i + 1, $layouts.Item($kinds[$i]))
        $s.Shapes.Item(1).TextFrame.TextRange.Text = $texts[$i]
    }
    $pres.Slides.Item(2).SlideShowTransition.Hidden = -1
    Save-Presentation $pres $PSScriptRoot
}
