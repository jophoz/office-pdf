# probe-shapes: shapes as Excel prints them (the Normal font and the
# theme's fonts Calibri), each sheet with its shapes below row 2.
#
# Sheets, in order:
# 1. Formas: a rectangle, an oval, a rounded rectangle, a right arrow and a
#    star in the default shape style, the rectangle and the arrow with text.
# 2. Caixas: text boxes in the default text box style: two lines at the
#    top left, a long paragraph that wraps, centred text in the middle,
#    18 pt bold text, and a red rectangle with right-aligned blue text at
#    the bottom.
# 3. Linhas: a line, an arrow (triangle head), a dashed 3 pt line and a
#    straight connector with an oval head.
# 4. Grupo: a group of a rectangle, an oval and a text box; a rectangle
#    turned 30 degrees with text; a right arrow flipped horizontally.
#
# Measures (docs/MEASUREMENTS.md, "Formas no Excel"): whether Excel draws
# shapes and their text as PowerPoint does.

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
    while ($wb.Worksheets.Count -lt 4) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }

    $ws = $wb.Worksheets.Item(1)
    $ws.Name = 'Formas'
    $ws.Range('A1').Value2 = 'Formas'
    $rect = $ws.Shapes.AddShape(1, 20, 40, 140, 70)          # msoShapeRectangle
    $rect.TextFrame2.TextRange.Text = 'Retângulo'
    [void]$ws.Shapes.AddShape(9, 190, 40, 120, 70)           # msoShapeOval
    [void]$ws.Shapes.AddShape(5, 340, 40, 140, 70)           # msoShapeRoundedRectangle
    $arrow = $ws.Shapes.AddShape(33, 20, 150, 180, 80)       # msoShapeRightArrow
    $arrow.TextFrame2.TextRange.Text = 'Seta à direita'
    [void]$ws.Shapes.AddShape(92, 240, 140, 110, 100)        # msoShape5pointStar

    $ws = $wb.Worksheets.Item(2)
    $ws.Name = 'Caixas'
    $ws.Range('A1').Value2 = 'Caixas de texto'
    $tb = $ws.Shapes.AddTextbox(1, 20, 40, 160, 50)          # msoTextOrientationHorizontal
    $tb.TextFrame2.TextRange.Text = "Primeira linha`rSegunda linha"
    $tb = $ws.Shapes.AddTextbox(1, 210, 40, 200, 120)
    $tb.TextFrame2.TextRange.Text = 'Um parágrafo longo que não cabe numa linha só e por isso quebra na largura da caixa, como em qualquer caixa de texto.'
    $tb.TextFrame2.AutoSize = 0                               # msoAutoSizeNone
    $tb.Height = 120
    $tb = $ws.Shapes.AddTextbox(1, 20, 120, 160, 80)
    $tb.TextFrame2.TextRange.Text = 'Centrado no meio'
    $tb.TextFrame2.AutoSize = 0
    $tb.Height = 80
    $tb.TextFrame2.TextRange.ParagraphFormat.Alignment = 2   # msoAlignCenter
    $tb.TextFrame2.VerticalAnchor = 3                        # msoAnchorMiddle
    $tb = $ws.Shapes.AddTextbox(1, 20, 230, 220, 40)
    $tb.TextFrame2.TextRange.Text = 'Título grande'
    $tb.TextFrame2.TextRange.Font.Size = 18
    $tb.TextFrame2.TextRange.Font.Bold = -1
    $box = $ws.Shapes.AddShape(1, 270, 200, 180, 70)
    $box.Fill.ForeColor.RGB = 0x3030E0                       # BGR: red
    $box.TextFrame2.TextRange.Text = 'À direita, embaixo'
    $box.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = 0xC05000
    $box.TextFrame2.TextRange.ParagraphFormat.Alignment = 3  # msoAlignRight
    $box.TextFrame2.VerticalAnchor = 4                       # msoAnchorBottom

    $ws = $wb.Worksheets.Item(3)
    $ws.Name = 'Linhas'
    $ws.Range('A1').Value2 = 'Linhas'
    [void]$ws.Shapes.AddLine(20, 40, 200, 40)
    $l = $ws.Shapes.AddLine(20, 80, 200, 140)
    $l.Line.EndArrowheadStyle = 2                            # msoArrowheadTriangle
    $l = $ws.Shapes.AddLine(240, 40, 420, 120)
    $l.Line.Weight = 3
    $l.Line.DashStyle = 4                                    # msoLineDash
    $c = $ws.Shapes.AddConnector(1, 240, 160, 420, 200)      # msoConnectorStraight
    $c.Line.EndArrowheadStyle = 6                            # msoArrowheadOval

    $ws = $wb.Worksheets.Item(4)
    $ws.Name = 'Grupo'
    $ws.Range('A1').Value2 = 'Grupo'
    $a = $ws.Shapes.AddShape(1, 20, 40, 120, 60)
    $a.Name = 'GA'
    $b = $ws.Shapes.AddShape(9, 160, 40, 80, 60)
    $b.Name = 'GB'
    $t = $ws.Shapes.AddTextbox(1, 20, 110, 220, 30)
    $t.Name = 'GT'
    $t.TextFrame2.TextRange.Text = 'Texto no grupo'
    [void]$ws.Shapes.Range([object[]]@('GA', 'GB', 'GT')).Group()
    $r = $ws.Shapes.AddShape(1, 300, 60, 140, 60)
    $r.Rotation = 30
    $r.TextFrame2.TextRange.Text = 'Girado'
    $f = $ws.Shapes.AddShape(33, 280, 180, 160, 60)
    $f.Flip(0)                                               # msoFlipHorizontal

    $wb.Worksheets.Item(1).Activate()
    Save-Workbook $wb $PSScriptRoot
}
