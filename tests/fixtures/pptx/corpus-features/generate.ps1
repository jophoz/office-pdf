# corpus-features: one slide per feature of the PPTX MVP (P1-P7 in
# docs/REUSE_ANALYSIS.md 5.2), to measure a converter against PowerPoint.
# Theme fonts are pinned to Calibri (headings and body): this machine's
# Office cannot reach the Aptos cloud fonts.
#
# Slides, in order:
# 1. Title layout: title and subtitle placeholders (P1, P3).
# 2. Title and Content: bullets on three levels (P3, P4).
# 3. Shapes: rectangle, ellipse, rounded rectangle, right arrow, star,
#    a rotated rectangle, a line with arrowheads, a dashed outline,
#    a gradient fill and a group of two shapes (P2).
# 4. Pictures: a photo, the same cropped, and one rotated (P2).
# 5. Backgrounds: a gradient slide background (P5).
# 6. Picture background (P5).
# 7. Table: 4x3 with the default table style (P6).
# 8. Chart: clustered columns with the default data (P7).
# 9. SmartArt: the first layout with its default nodes (P7).
# 10. Text: anchored middle and bottom, numbered list, shrink on overflow,
#     right-aligned and justified paragraphs, mixed run formats (P4).

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$scratch = New-ScratchDir
try {
    $photo = New-PhotoBitmap 1600 1000
    Save-Jpeg $photo "$scratch\photo.jpg" 92
    $photo.Dispose()

    Use-PowerPoint {
        param($pp)
        # With a window: charts and SmartArt fail through COM without one.
        $pres = $pp.Presentations.Add(-1)
        $fonts = $pres.SlideMaster.Theme.ThemeFontScheme
        $fonts.MajorFont.Item(1).Name = 'Calibri'  # msoThemeLatin
        $fonts.MinorFont.Item(1).Name = 'Calibri'
        $layouts = $pres.SlideMaster.CustomLayouts
        function New-Slide([int]$LayoutIndex) {
            $pres.Slides.AddSlide($pres.Slides.Count + 1, $layouts.Item($LayoutIndex))
        }
        $blank = 7  # Blank, in the default master

        # 1. Title
        $s = New-Slide 1
        $s.Shapes.Item(1).TextFrame.TextRange.Text = 'Relatório trimestral'
        $s.Shapes.Item(2).TextFrame.TextRange.Text = 'Resultados e próximos passos'

        # 2. Bullets
        $s = New-Slide 2
        $s.Shapes.Item(1).TextFrame.TextRange.Text = 'Tópicos'
        $tr = $s.Shapes.Item(2).TextFrame.TextRange
        $tr.Text = "Receita cresceu 12 %`rCustos estáveis`rMarketing`rDigital`rEventos`rSó no Sul`rContratações no segundo semestre"
        $tr.Paragraphs(4).IndentLevel = 2
        $tr.Paragraphs(5).IndentLevel = 2
        $tr.Paragraphs(6).IndentLevel = 3

        # 3. Shapes
        $s = New-Slide $blank
        $sh = $s.Shapes
        $r = $sh.AddShape(1, 40, 40, 160, 90)       # rectangle
        $r.Fill.ForeColor.RGB = 0xC47244             # BGR: 4472C4
        $e = $sh.AddShape(9, 240, 40, 160, 90)      # oval
        $e.Fill.ForeColor.RGB = 0x317DED
        $e.Line.Weight = 4
        $e.Line.ForeColor.RGB = 0x000000
        $q = $sh.AddShape(5, 440, 40, 160, 90)      # rounded rectangle
        $q.Fill.Visible = 0
        $q.Line.DashStyle = 4                        # msoLineDash
        $q.Line.Weight = 3
        $a = $sh.AddShape(33, 640, 40, 200, 90)     # right arrow
        $a.TextFrame.TextRange.Text = 'Seta'
        $st = $sh.AddShape(92, 40, 200, 140, 140)   # 5-point star
        $st.Fill.ForeColor.RGB = 0x00C0FF
        $rot = $sh.AddShape(1, 240, 220, 160, 80)
        $rot.Rotation = 30
        $rot.TextFrame.TextRange.Text = '30°'
        $ln = $sh.AddLine(440, 200, 620, 340)
        $ln.Line.Weight = 3
        $ln.Line.BeginArrowheadStyle = 3             # msoArrowheadTriangle... open
        $ln.Line.EndArrowheadStyle = 2               # triangle
        $g = $sh.AddShape(1, 660, 200, 200, 140)
        $g.Fill.TwoColorGradient(1, 1)               # horizontal
        $g.Fill.ForeColor.RGB = 0xFFFFFF
        $g.Fill.BackColor.RGB = 0x47AD70
        $g1 = $sh.AddShape(9, 120, 400, 120, 80)
        $g2 = $sh.AddShape(1, 200, 430, 120, 80)
        $g2.Fill.ForeColor.RGB = 0x3030C0
        $names = [string[]]@($g1.Name, $g2.Name)
        [void]$sh.Range($names).Group()

        # 4. Pictures
        $s = New-Slide $blank
        $p = $s.Shapes.AddPicture("$scratch\photo.jpg", 0, -1, 40, 60, 320, 200)
        $c = $s.Shapes.AddPicture("$scratch\photo.jpg", 0, -1, 400, 60, 320, 200)
        $c.PictureFormat.CropLeft = 80
        $c.PictureFormat.CropTop = 40
        $t = $s.Shapes.AddPicture("$scratch\photo.jpg", 0, -1, 200, 300, 240, 150)
        $t.Rotation = -15

        # 5. Gradient background
        $s = New-Slide $blank
        $s.FollowMasterBackground = 0
        $s.Background.Fill.TwoColorGradient(2, 1)    # vertical
        $s.Background.Fill.ForeColor.RGB = 0xF0E0D0
        $s.Background.Fill.BackColor.RGB = 0x603010
        $tb = $s.Shapes.AddTextbox(1, 60, 60, 600, 60)
        $tb.TextFrame.TextRange.Text = 'Fundo em gradiente'
        $tb.TextFrame.TextRange.Font.Size = 32

        # 6. Picture background
        $s = New-Slide $blank
        $s.FollowMasterBackground = 0
        $s.Background.Fill.UserPicture("$scratch\photo.jpg")
        $tb = $s.Shapes.AddTextbox(1, 60, 60, 600, 60)
        $tb.TextFrame.TextRange.Text = 'Fundo com imagem'
        $tb.TextFrame.TextRange.Font.Size = 32
        $tb.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF

        # 7. Table
        $s = New-Slide $blank
        $tbl = $s.Shapes.AddTable(4, 3, 60, 60, 600, 200).Table
        $cells = @(
            @('Região', 'T1', 'T2'),
            @('Norte', '120', '135'),
            @('Sul', '98', '110'),
            @('Total', '218', '245')
        )
        for ($i = 0; $i -lt 4; $i++) {
            for ($j = 0; $j -lt 3; $j++) {
                $tbl.Cell($i + 1, $j + 1).Shape.TextFrame.TextRange.Text = $cells[$i][$j]
            }
        }

        # 8. Chart
        $s = New-Slide $blank
        $ch = $s.Shapes.AddChart2(-1, 51, 60, 40, 700, 440)  # xlColumnClustered
        $ch.Chart.ChartData.Workbook.Close()

        # 9. SmartArt
        $s = New-Slide $blank
        [void]$s.Shapes.AddSmartArt($pp.SmartArtLayouts.Item(1), 60, 40, 700, 440)

        # 10. Text
        $s = New-Slide $blank
        $sh = $s.Shapes
        $m = $sh.AddShape(1, 40, 40, 260, 160)
        $m.TextFrame2.VerticalAnchor = 3              # middle
        $m.TextFrame2.TextRange.Text = 'Ancorado no meio'
        $b = $sh.AddShape(1, 340, 40, 260, 160)
        $b.TextFrame2.VerticalAnchor = 4              # bottom
        $b.TextFrame2.TextRange.Text = 'Ancorado embaixo'
        $nb = $sh.AddTextbox(1, 640, 40, 260, 160)
        $nb.TextFrame.TextRange.Text = "Primeiro`rSegundo`rTerceiro"
        $nb.TextFrame.TextRange.ParagraphFormat.Bullet.Type = 2   # numbered
        $sk = $sh.AddTextbox(1, 40, 240, 260, 100)
        $sk.TextFrame2.AutoSize = 2                   # shrink on overflow
        $sk.TextFrame2.WordWrap = -1
        $sk.TextFrame2.TextRange.Text = ('Texto longo que não cabe na caixa e encolhe. ' * 6)
        $sk.Height = 100
        $al = $sh.AddTextbox(1, 340, 240, 260, 200)
        $al.TextFrame.TextRange.Text = "Alinhado à direita`rJustificado: um parágrafo comprido o bastante para quebrar em mais de uma linha dentro da caixa."
        $al.TextFrame.TextRange.Paragraphs(1).ParagraphFormat.Alignment = 3  # right
        $al.TextFrame.TextRange.Paragraphs(2).ParagraphFormat.Alignment = 4  # justify
        $mx = $sh.AddTextbox(1, 640, 240, 260, 200)
        $tr = $mx.TextFrame.TextRange
        $tr.Text = 'Negrito itálico sublinhado colorido grande'
        $tr.Words(1).Font.Bold = -1
        $tr.Words(2).Font.Italic = -1
        $tr.Words(3).Font.Underline = -1
        $tr.Words(4).Font.Color.RGB = 0x0000C0
        $tr.Words(5).Font.Size = 32

        Save-Presentation $pres $PSScriptRoot
    }
} finally {
    Remove-Item -Recurse -Force $scratch -ErrorAction SilentlyContinue
}
