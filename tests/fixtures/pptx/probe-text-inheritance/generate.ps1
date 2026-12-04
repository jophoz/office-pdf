# probe-text-inheritance: where a run's font, size and colour come from
# (P3), and where placeholders land. Theme fonts: Cambria for headings and
# Calibri for body text, so the theme level shows in the font.
#
# Every level of the chain sets a different size or colour:
# - presentation defaultTextStyle (ppDefaultStyle): level 1 13 pt italic
#   C00000, level 2 15 pt;
# - master txStyles: title 40 pt 004080; body level 1 26 pt 008000,
#   level 2 22 pt, level 3 19 pt; otherStyle level 1 11 pt bold 7030A0
#   (written into the XML: the object model has no handle on it);
# - master body placeholder lstStyle: level 2 23 pt;
# - layout "Title and Content": title lstStyle 36 pt, body lstStyle level 3
#   FF6600; its body placeholder moved right and filled FFF2CC;
# - slide 1 body lstStyle: level 1 italic; one paragraph with 30 pt bold
#   runs.
#
# Slides, in order:
# 1. Title and Content: title, body on levels 1-3, a local run, footer and
#    slide number.
# 2. Blank: a text box (levels 1 and 2), a rectangle with text (fontRef
#    minor, lt1) and one whose fontRef was rewritten to major.
# 3. Title Slide: centred title and subtitle (layout lstStyle 60 and 24 pt).
# 4. Two Content: text in both bodies (idx 1 and 2) and the left one moved
#    on the slide.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Get-Bgr([int]$Rgb) {
    # PowerPoint's RGB property is 0xBBGGRR.
    (($Rgb -band 0xFF) -shl 16) -bor ($Rgb -band 0xFF00) -bor (($Rgb -shr 16) -band 0xFF)
}

$dir = $PSScriptRoot
$pptx = Join-Path $dir 'input.pptx'
Remove-Item $pptx -ErrorAction SilentlyContinue

Use-PowerPoint {
    param($pp)
    $pres = $pp.Presentations.Add(0)
    $master = $pres.SlideMaster
    $fonts = $master.Theme.ThemeFontScheme
    $fonts.MajorFont.Item(1).Name = 'Cambria'  # msoThemeLatin
    $fonts.MinorFont.Item(1).Name = 'Calibri'

    $default = $master.TextStyles.Item(1).Levels  # ppDefaultStyle
    $default.Item(1).Font.Size = 13
    $default.Item(1).Font.Color.RGB = Get-Bgr 0xC00000
    $default.Item(1).Font.Italic = -1
    $default.Item(2).Font.Size = 15
    $title = $master.TextStyles.Item(2).Levels    # ppTitleStyle
    $title.Item(1).Font.Size = 40
    $title.Item(1).Font.Color.RGB = Get-Bgr 0x004080
    $body = $master.TextStyles.Item(3).Levels     # ppBodyStyle
    $body.Item(1).Font.Size = 26
    $body.Item(1).Font.Color.RGB = Get-Bgr 0x008000
    $body.Item(2).Font.Size = 22
    $body.Item(3).Font.Size = 19

    $layouts = $master.CustomLayouts
    $content = $layouts.Item(2)                   # Title and Content
    $ph = $content.Shapes.Placeholders.Item(2)
    $ph.Left = 480
    $ph.Width = 420
    $ph.Fill.Visible = -1
    $ph.Fill.Solid()
    $ph.Fill.ForeColor.RGB = Get-Bgr 0xFFF2CC

    # 1. Title and Content
    $s = $pres.Slides.AddSlide(1, $content)
    $s.Shapes.Item(1).TextFrame.TextRange.Text = 'Título herdado'
    $tr = $s.Shapes.Item(2).TextFrame.TextRange
    $tr.Text = "Nível um`rNível dois`rNível três`rLocal"
    $tr.Paragraphs(2).IndentLevel = 2
    $tr.Paragraphs(3).IndentLevel = 3
    $tr.Paragraphs(4).Font.Size = 30
    $tr.Paragraphs(4).Font.Bold = -1
    $s.HeadersFooters.Footer.Visible = -1
    $s.HeadersFooters.Footer.Text = 'Rodapé'
    $s.HeadersFooters.SlideNumber.Visible = -1

    # 2. Blank: shapes that are not placeholders
    $s = $pres.Slides.AddSlide(2, $layouts.Item(7))
    $t = $s.Shapes.AddTextbox(1, 60, 60, 400, 80)
    $t.TextFrame.TextRange.Text = "Caixa um`rCaixa dois"
    $t.TextFrame.TextRange.Paragraphs(2).IndentLevel = 2
    $r = $s.Shapes.AddShape(1, 60, 220, 300, 90)
    $r.TextFrame.TextRange.Text = 'Forma'
    $r = $s.Shapes.AddShape(1, 420, 220, 300, 90)
    $r.Name = 'FormaMaior'
    $r.TextFrame.TextRange.Text = 'Forma maior'

    # 3. Title Slide
    $s = $pres.Slides.AddSlide(3, $layouts.Item(1))
    $s.Shapes.Item(1).TextFrame.TextRange.Text = 'Capa'
    $s.Shapes.Item(2).TextFrame.TextRange.Text = 'Subtítulo'

    # 4. Two Content
    $s = $pres.Slides.AddSlide(4, $layouts.Item(4))
    $s.Shapes.Item(1).TextFrame.TextRange.Text = 'Duas colunas'
    $s.Shapes.Item(2).TextFrame.TextRange.Text = 'Esquerda'
    $s.Shapes.Item(2).Left = 120
    $s.Shapes.Item(3).TextFrame.TextRange.Text = 'Direita'

    $pres.SaveAs($pptx, 24)  # ppSaveAsOpenXMLPresentation
    $pres.Close()
    Release-Com $pres
}

Edit-PackageParts $pptx @{
    'ppt/slideMasters/slideMaster1.xml' = {
        param($x)
        $x = Set-First $x '(<p:otherStyle>.*?)<a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/>' `
            '$1<a:defRPr sz="1100" b="1" kern="1200"><a:solidFill><a:srgbClr val="7030A0"/>'
        Set-First $x '(<p:ph type="body" idx="1"/>.*?)<a:lstStyle/>' `
            '$1<a:lstStyle><a:lvl2pPr><a:defRPr sz="2300"/></a:lvl2pPr></a:lstStyle>'
    }
    'ppt/slideLayouts/slideLayout2.xml' = {
        param($x)
        $x = Set-First $x '(<p:ph type="title"/>.*?)<a:lstStyle/>' `
            '$1<a:lstStyle><a:lvl1pPr><a:defRPr sz="3600"/></a:lvl1pPr></a:lstStyle>'
        Set-First $x '(<p:ph idx="1"/>.*?)<a:lstStyle/>' `
            '$1<a:lstStyle><a:lvl3pPr><a:defRPr><a:solidFill><a:srgbClr val="FF6600"/></a:solidFill></a:defRPr></a:lvl3pPr></a:lstStyle>'
    }
    'ppt/slides/slide1.xml' = {
        param($x)
        Set-First $x '(<p:ph idx="1"/>.*?)<a:lstStyle/>' `
            '$1<a:lstStyle><a:lvl1pPr><a:defRPr i="1"/></a:lvl1pPr></a:lstStyle>'
    }
    'ppt/slides/slide2.xml' = {
        param($x)
        Set-First $x '(name="FormaMaior".*?)<a:fontRef idx="minor">' '$1<a:fontRef idx="major">'
    }
}
Write-Host "  $pptx"

Use-PowerPoint {
    param($pp)
    Export-PresentationPdf $pp $dir
}
