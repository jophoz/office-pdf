# probe-line-spacing: where PowerPoint puts the baselines of a text box's
# lines under each line spacing rule (Arial 20, so the metrics are known:
# hhea 1854/434/67 of 2048). Margins are zero and autofit off, so a box's top
# is its text's top.
#
# Measures (docs/MEASUREMENTS.md, "Entrelinha no PowerPoint"):
# - boxes 1-4: lnSpc 100%, 150%, 80% and exactly 30 pt and 18 pt, three
#   paragraphs each
# - box 6: spcBef 12 pt and spcAft 6 pt at 100%
# - box 7: a 20 pt and a 40 pt run on one line, then a 20 pt line
# - a 2400x1200 JPEG shown 2" wide: PowerPoint's picture compression and
#   JPEG quality

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$scratch = New-ScratchDir
try {
    $photo = New-PhotoBitmap 2400 1200
    Save-Jpeg $photo "$scratch\photo.jpg" 92
    $photo.Dispose()

    Use-PowerPoint {
        param($pp)
        $pres = $pp.Presentations.Add(0)  # without a window
        $slide = $pres.Slides.Add(1, 12)  # ppLayoutBlank

        function Add-Box([double]$Left, [string]$Name) {
            $tb = $slide.Shapes.AddTextbox(1, $Left, 20, 140, 300)
            $tb.Name = $Name
            $tf = $tb.TextFrame2
            $tf.AutoSize = 0  # msoAutoSizeNone
            $tf.WordWrap = -1
            $tf.MarginLeft = 0; $tf.MarginRight = 0; $tf.MarginTop = 0; $tf.MarginBottom = 0
            $tf.VerticalAnchor = 1  # msoAnchorTop
            $tr = $tf.TextRange
            $tr.Text = "Linha A`rLinha B`rLinha C"
            $tr.Font.Name = 'Arial'
            $tr.Font.Size = 20
            $tr.ParagraphFormat.SpaceBefore = 0
            $tr.ParagraphFormat.SpaceAfter = 0
            $tr
        }

        $x = 10
        foreach ($m in 1.0, 1.5, 0.8) {
            $tr = Add-Box $x "multiple $m"
            $tr.ParagraphFormat.LineRuleWithin = -1  # multiple of single
            $tr.ParagraphFormat.SpaceWithin = [double]$m
            $x += 150
        }
        foreach ($pt in 30, 18) {
            $tr = Add-Box $x "exact $pt"
            $tr.ParagraphFormat.LineRuleWithin = 0  # points
            $tr.ParagraphFormat.SpaceWithin = [double]$pt
            $x += 150
        }
        $tr = Add-Box $x 'spacing before 12 after 6'
        $tr.ParagraphFormat.LineRuleWithin = -1
        $tr.ParagraphFormat.SpaceWithin = 1.0
        $tr.ParagraphFormat.LineRuleBefore = 0
        $tr.ParagraphFormat.SpaceBefore = 12
        $tr.ParagraphFormat.LineRuleAfter = 0
        $tr.ParagraphFormat.SpaceAfter = 6

        # Two sizes on one line: "pequeno GRANDE" then a plain line.
        $tr = Add-Box 10 'mixed sizes'
        $tr.Parent.Parent.Top = 330
        $tr.Text = "pequeno GRANDE`rLinha D"
        $tr.Font.Size = 20
        $tr.Characters(9, 6).Font.Size = 40

        # LinkToFile = false, SaveWithDocument = true
        $pic = $slide.Shapes.AddPicture("$scratch\photo.jpg", 0, -1, 400, 330, 144, 72)
        $pic.Name = 'photo.jpg @ 144 pt'

        # Slide 2: more multiples in two fonts with different ascent ratios
        # (Times New Roman hhea 1825/443/87), to tell the models apart.
        $slide = $pres.Slides.Add(2, 12)
        $x = 10
        foreach ($font in 'Arial', 'Times New Roman') {
            foreach ($m in 0.9, 1.0, 1.1, 1.2, 2.0) {
                $tr = Add-Box $x "$font multiple $m"
                $tr.Parent.Parent.Width = 70
                $tr.Font.Name = $font
                $tr.ParagraphFormat.LineRuleWithin = -1
                $tr.ParagraphFormat.SpaceWithin = [double]$m
                $x += 90
            }
        }

        Save-Presentation $pres $PSScriptRoot
    }
} finally {
    Remove-Item -Recurse -Force $scratch -ErrorAction SilentlyContinue
}
