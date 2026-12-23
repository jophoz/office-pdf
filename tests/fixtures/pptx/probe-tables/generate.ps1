# probe-tables: tables (P6) and their styles (tableStyles.xml). Theme fonts
# Calibri. The presentation's defaultTextStyle level 1 is 16 pt and the
# master's otherStyle level 1 11 pt (written into the XML), so the size of
# text without one shows which a table cell inherits.
#
# Slides, in order:
# 1. The table as inserted (Medium Style 2 - Accent 1: header row and banded
#    rows), 5 x 4, at a position off the point grid.
# 2. The same style with every option but banded rows: header, total row,
#    first and last column, banded columns.
# 3. Four tables in other built-in styles: No Style, Table Grid; Themed
#    Style 1 - Accent 1 (tblBg with a fillRef, lnRef borders); Dark Style 1
#    (corner cells; with first column); Light Style 2 - Accent 2.
# 4. Cell formatting over Medium Style 2: a horizontal and a vertical merge,
#    a cell fill, borders of a cell (red 3 pt top over the header's 3 pt
#    white, dashed blue 1.5 pt left, a diagonal; a green right border of
#    C4.1, a purple bottom one of C4.4, a red bottom one of C5.1 and an
#    orange right one of C2.4, written into the XML), wider margins, middle and bottom anchors, centred and
#    right-aligned text, a bold and an italic run, a 24 pt run and text that
#    wraps and makes its row taller.
# 5. Rows the XML makes 1 pt tall (h="12700"), which the export grows to
#    their text: on the left with No Style, No Grid and a table background
#    (tblPr solidFill, written into the XML); on the right Medium Style 2
#    with two paragraphs in a cell. Below, a table whose tblPr has no
#    tableStyleId (removed from the XML).

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Get-Bgr([int]$Rgb) {
    (($Rgb -band 0xFF) -shl 16) -bor ($Rgb -band 0xFF00) -bor (($Rgb -shr 16) -band 0xFF)
}

$medium2 = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}'
$noGrid = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
$grid = '{5940675A-B579-460E-94D1-54222C63F5DA}'
$themed1 = '{3C2FFA5D-87B4-456A-9821-1D502468CF0F}'
$dark1 = '{E8034E78-7F5D-4C2E-B375-FC64B27BC917}'
$light2 = '{72833802-FEF1-4C79-8D5D-14CF1EAF98D9}'

Use-PowerPoint {
    param($pp)
    $pres = $pp.Presentations.Add(0)
    $master = $pres.SlideMaster
    $fonts = $master.Theme.ThemeFontScheme
    $fonts.MajorFont.Item(1).Name = 'Calibri'
    $fonts.MinorFont.Item(1).Name = 'Calibri'
    $blank = $master.CustomLayouts.Item(7)

    function New-Table($slide, $rows, $cols, $left, $top, $w, $h, $style) {
        $t = $slide.Shapes.AddTable($rows, $cols, $left, $top, $w, $h).Table
        $t.ApplyStyle($style, $false)
        $t
    }
    function Set-Text($t, $r, $c, $text) {
        $t.Cell($r, $c).Shape.TextFrame.TextRange.Text = $text
    }
    function Fill-Table($t, $prefix) {
        for ($r = 1; $r -le $t.Rows.Count; $r++) {
            for ($c = 1; $c -le $t.Columns.Count; $c++) {
                Set-Text $t $r $c "$prefix$r.$c"
            }
        }
    }

    # 1
    $s = $pres.Slides.AddSlide(1, $blank)
    $t = New-Table $s 5 4 40.5 30.25 600 200 $medium2
    Fill-Table $t 'A'
    Set-Text $t 1 1 'Item'
    Set-Text $t 1 2 'Valor'

    # 2
    $s = $pres.Slides.AddSlide(2, $blank)
    $t = New-Table $s 5 4 60 40 640 200 $medium2
    Fill-Table $t 'B'
    $t.FirstRow = -1
    $t.LastRow = -1
    $t.FirstCol = -1
    $t.LastCol = -1
    $t.HorizBanding = 0
    $t.VertBanding = -1

    # 3
    $s = $pres.Slides.AddSlide(3, $blank)
    $t = New-Table $s 4 3 30 30 420 160 $grid
    Fill-Table $t 'G'
    $t = New-Table $s 4 3 500 30 420 160 $themed1
    Fill-Table $t 'T'
    $t = New-Table $s 4 3 30 290 420 160 $dark1
    Fill-Table $t 'D'
    $t.FirstCol = -1
    $t = New-Table $s 4 3 500 290 420 160 $light2
    Fill-Table $t 'L'

    # 4
    $s = $pres.Slides.AddSlide(4, $blank)
    $t = New-Table $s 5 4 50.75 40 760 300 $medium2
    Fill-Table $t 'C'
    $t.Cell(1, 1).Merge($t.Cell(1, 2))
    Set-Text $t 1 1 'Duas colunas'
    $t.Cell(2, 1).Merge($t.Cell(3, 1))
    Set-Text $t 2 1 'Duas linhas'
    $t.Cell(2, 2).Shape.Fill.Solid()
    $t.Cell(2, 2).Shape.Fill.ForeColor.RGB = Get-Bgr 0xFFD966
    $tf = $t.Cell(2, 4).Shape.TextFrame
    $tf.MarginLeft = 20
    $tf.MarginTop = 12
    $tf = $t.Cell(3, 2).Shape.TextFrame
    $tf.VerticalAnchor = 3                        # msoAnchorMiddle
    $tf.TextRange.ParagraphFormat.Alignment = 2   # ppAlignCenter
    $tf = $t.Cell(3, 3).Shape.TextFrame
    $tf.VerticalAnchor = 4                        # msoAnchorBottom
    $tf.TextRange.ParagraphFormat.Alignment = 3   # ppAlignRight
    Set-Text $t 3 4 'Texto mais longo que quebra em varias linhas na celula'
    $tr = $t.Cell(4, 2).Shape.TextFrame.TextRange
    $tr.Text = 'negrito e italico'
    $tr.Characters(1, 7).Font.Bold = -1
    $tr.Characters(11, 7).Font.Italic = -1
    $tr = $t.Cell(4, 3).Shape.TextFrame.TextRange
    $tr.Font.Size = 24
    $t.Cell(5, 4).Shape.Fill.Solid()
    $t.Cell(5, 4).Shape.Fill.ForeColor.RGB = Get-Bgr 0xC6E0B4

    # 5
    $s = $pres.Slides.AddSlide(5, $blank)
    $t = New-Table $s 4 2 40 40 400 120 $noGrid
    Fill-Table $t 'F'
    Set-Text $t 3 2 'Uma linha bem mais longa que quebra'
    $t = New-Table $s 3 3 480 40 440 120 $medium2
    Fill-Table $t 'H'
    Set-Text $t 2 2 "Primeiro paragrafo`rSegundo"
    $t = New-Table $s 3 3 40 300 440 120 $medium2
    Fill-Table $t 'N'

    Save-Presentation $pres $PSScriptRoot
}

$pptx = Join-Path $PSScriptRoot 'input.pptx'
Edit-PackageParts $pptx @{
    'ppt/presentation.xml' = {
        param($x)
        Set-First $x '(<p:defaultTextStyle>.*?<a:lvl1pPr[^>]*><a:defRPr sz=")1800"' '${1}1600"'
    }
    'ppt/slideMasters/slideMaster1.xml' = {
        param($x)
        Set-First $x '(<p:otherStyle>.*?<a:lvl1pPr[^>]*><a:defRPr sz=")1800"' '${1}1100"'
    }
    # The object model's Borders writes every border of a cell as its top
    # one: C2.3's go into the XML.
    'ppt/slides/slide4.xml' = {
        param($x)
        $x = Set-First $x '(<a:t>C2\.3</a:t></a:r></a:p></a:txBody>)<a:tcPr/>' ('${1}<a:tcPr>' +
            '<a:lnL w="19050"><a:solidFill><a:srgbClr val="2050C0"/></a:solidFill>' +
            '<a:prstDash val="dash"/></a:lnL>' +
            '<a:lnT w="38100"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:lnT>' +
            '<a:lnTlToBr w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>' +
            '</a:lnTlToBr></a:tcPr>')
        # The left cell's right border, the upper cell's bottom one and two
        # outer edges.
        $x = Set-First $x '(<a:t>C4\.1</a:t></a:r></a:p></a:txBody>)<a:tcPr/>' ('${1}<a:tcPr>' +
            '<a:lnR w="28575"><a:solidFill><a:srgbClr val="00B050"/></a:solidFill></a:lnR></a:tcPr>')
        $x = Set-First $x '(<a:t>C4\.4</a:t></a:r></a:p></a:txBody>)<a:tcPr/>' ('${1}<a:tcPr>' +
            '<a:lnB w="25400"><a:solidFill><a:srgbClr val="7030A0"/></a:solidFill></a:lnB></a:tcPr>')
        $x = Set-First $x '(<a:t>C5\.1</a:t></a:r></a:p></a:txBody>)<a:tcPr/>' ('${1}<a:tcPr>' +
            '<a:lnB w="25400"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:lnB></a:tcPr>')
        Set-First $x '(<a:t>C2\.4</a:t></a:r></a:p></a:txBody>)<a:tcPr ([^/]*)/>' ('${1}<a:tcPr ${2}>' +
            '<a:lnR w="25400"><a:solidFill><a:srgbClr val="FFC000"/></a:solidFill></a:lnR></a:tcPr>')
    }
    'ppt/slides/slide5.xml' = {
        param($x)
        # The first two tables' rows; the third table loses its style id.
        $x = Set-First $x '(<a:tr h=")\d+(">.*?<a:tr h=")\d+(">.*?<a:tr h=")\d+(">.*?<a:tr h=")\d+(">)' `
            '${1}12700${2}12700${3}12700${4}12700${5}'
        $x = Set-First $x '(<a:tblPr[^>]*>.*?<a:tblPr[^>]*>.*?<a:tr h=")\d+(">.*?<a:tr h=")\d+(">.*?<a:tr h=")\d+(">)' `
            '${1}12700${2}12700${3}12700${4}'
        $x = Set-First $x '(<a:tblPr[^>]*>.*?<a:tblPr[^>]*>.*?<a:tblPr[^>]*>)<a:tableStyleId>[^<]*</a:tableStyleId>' '${1}'
        Set-First $x '(<a:tblPr[^>]*>)(<a:tableStyleId>\{2D5ABB26)' `
            '${1}<a:solidFill><a:srgbClr val="FFE699"/></a:solidFill>${2}'
    }
}
Use-PowerPoint {
    param($pp)
    Export-PresentationPdf $pp $PSScriptRoot
}
