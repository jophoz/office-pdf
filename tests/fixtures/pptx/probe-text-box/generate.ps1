# probe-text-box: text laid out in boxes (P4). Theme fonts Calibri; text
# 18 pt unless said; every box is a rectangle without fill but a thin
# outline, so its edges show in the PDF.
#
# Slides, in order:
# 1. Anchoring and insets: top, middle and bottom anchors; custom insets;
#    text overflowing a middle-anchored box; no wrap (left and centred);
#    the same text in a shape turned 30°, flipped vertically and flipped
#    horizontally.
# 2. Bullets and numbering: characters (default, 150 %, red, a dash in the
#    text font), numbers (1. from 3, a), I., (1)), numbering that restarts
#    under a sub-level, a hanging indent that wraps, marL + indent < 0, a
#    bullet wider than the hanging space.
# 3. Spacing and runs: spcBef/spcAft in points and lines, 150 % line
#    spacing with mixed sizes, an empty paragraph of 36 pt, a line break,
#    tabs, superscript and subscript, underline (single, double), strike
#    (single, double), all caps, small caps, 3 pt character spacing. The
#    runs are split and given their rPr in the XML.
# 4. Autofit: normAutofit with fontScale/lnSpcReduction written in the XML
#    (90/10, 62.5/20, 40/20), spAutoFit, and text that overflows a box
#    without autofit.
# 5. Line spacing of 90 to 50 % (lnSpc) in Calibri and Arial at 20 pt,
#    top inset 0: where the first baseline goes in a reduced line.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Get-Bgr([int]$Rgb) {
    (($Rgb -band 0xFF) -shl 16) -bor ($Rgb -band 0xFF00) -bor (($Rgb -shr 16) -band 0xFF)
}

$dir = $PSScriptRoot
$pptx = Join-Path $dir 'input.pptx'
Remove-Item $pptx -ErrorAction SilentlyContinue
$long = 'Um texto comprido o bastante para quebrar em várias linhas na caixa.'

Use-PowerPoint {
    param($pp)
    $pres = $pp.Presentations.Add(0)
    $fonts = $pres.SlideMaster.Theme.ThemeFontScheme
    $fonts.MajorFont.Item(1).Name = 'Calibri'
    $fonts.MinorFont.Item(1).Name = 'Calibri'
    $blank = $pres.SlideMaster.CustomLayouts.Item(7)

    # A text box drawn with a hairline outline, anchored at the top,
    # without autofit, wrapping.
    function New-Box($slide, [string]$name, [single]$x, [single]$y, [single]$w, [single]$h, [string]$text) {
        $b = $slide.Shapes.AddTextbox(1, $x, $y, $w, $h)
        $b.Name = $name
        $tf = $b.TextFrame2
        $tf.AutoSize = 0
        $tf.WordWrap = -1
        $tf.VerticalAnchor = 1
        $b.Width = $w
        $b.Height = $h
        $b.Line.Visible = -1
        $b.Line.Weight = 0.5
        $b.Line.ForeColor.RGB = Get-Bgr 0xA0A0A0
        $tf.TextRange.Text = $text
        $tf.TextRange.Font.Size = 18
        $b
    }

    # 1. Anchoring and insets
    $s = $pres.Slides.AddSlide(1, $blank)
    $null = New-Box $s 'Topo' 40 40 200 120 "Topo`rsegunda"
    $b = New-Box $s 'Meio' 260 40 200 120 "Meio`rsegunda"
    $b.TextFrame2.VerticalAnchor = 3
    $b = New-Box $s 'Base' 480 40 200 120 "Base`rsegunda"
    $b.TextFrame2.VerticalAnchor = 4
    $b = New-Box $s 'Margens' 700 40 200 120 "Margens próprias"
    $b.TextFrame2.MarginLeft = 20
    $b.TextFrame2.MarginTop = 10
    $b.TextFrame2.MarginRight = 5
    $b.TextFrame2.MarginBottom = 0
    $b = New-Box $s 'Transborda' 40 200 200 60 $long
    $b.TextFrame2.VerticalAnchor = 3
    $b = New-Box $s 'SemQuebra' 260 200 120 60 'Sem quebra de linha aqui'
    $b.TextFrame2.WordWrap = 0
    $b = New-Box $s 'SemQuebraCentro' 480 200 120 60 'Sem quebra centralizado'
    $b.TextFrame2.WordWrap = 0
    $b.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    $b = New-Box $s 'Girada' 60 340 200 90 "Girada 30°`rsegunda"
    $b.Rotation = 30
    $b = New-Box $s 'EspelhoV' 360 340 200 90 "Espelho vertical`rsegunda"
    $b.Flip(1)  # msoFlipVertical
    $b = New-Box $s 'EspelhoH' 660 340 200 90 "Espelho horizontal`rsegunda"
    $b.Flip(0)  # msoFlipHorizontal

    # 2. Bullets and numbering
    $s = $pres.Slides.AddSlide(2, $blank)
    $b = New-Box $s 'Marcadores' 40 40 280 220 "Padrão`rMaior`rVermelho`rTravessão"
    $b = New-Box $s 'Numeros' 340 40 280 220 "Três`rQuatro`rLetra a`rRomano I`rParênteses"
    $b = New-Box $s 'Niveis' 640 40 280 220 "Um`rSub um`rSub dois`rDois"
    $b = New-Box $s 'Pendurado' 40 290 280 200 $long
    $b = New-Box $s 'Negativo' 340 290 280 200 "Margem menor que o recuo`rsegunda"
    $b = New-Box $s 'Largo' 640 290 280 200 "Marcador largo`rsegunda"

    # 3. Spacing and runs
    $s = $pres.Slides.AddSlide(3, $blank)
    $b = New-Box $s 'Espacos' 40 40 280 300 "Primeiro`rAntes 12 depois 6`rAntes meia linha`rÚltimo"
    $b = New-Box $s 'Misto' 340 40 280 300 "pequeno GRANDE pequeno`rlinha 150 %`r`rdepois do vazio"
    $b = New-Box $s 'Quebra' 640 40 280 140 "antes da quebra`vdepois da quebra`ta`tb"
    $b = New-Box $s 'Trechos' 40 360 880 140 "x3 sobrescrito H2O subscrito sublinhado duplo riscado tachado Versal Versalete espaçado"

    # 4. Autofit
    $s = $pres.Slides.AddSlide(4, $blank)
    $b = New-Box $s 'Ajuste90' 40 40 260 150 "$long $long"
    $b = New-Box $s 'Ajuste62' 340 40 260 150 "$long $long"
    $b = New-Box $s 'Ajuste40' 640 40 260 150 "$long $long"
    $b = New-Box $s 'Cresce' 40 260 260 40 $long
    $b.TextFrame2.AutoSize = 1
    $b = New-Box $s 'Estoura' 340 260 260 60 "$long $long"

    # 5. Reduced line spacing, top inset 0: Calibri and Arial at 20 pt
    $s = $pres.Slides.AddSlide(5, $blank)
    $x = 40
    foreach ($face in 'Calibri', 'Arial') {
        foreach ($pct in 90, 80, 70, 60, 50) {
            $b = New-Box $s "Linha$face$pct" $x 40 85 200 "a$pct`rb$pct`rc$pct"
            $b.TextFrame2.MarginTop = 0
            $b.TextFrame2.TextRange.Font.Name = $face
            $b.TextFrame2.TextRange.Font.Size = 20
            $x += 88
        }
    }

    $pres.SaveAs($pptx, 24)
    $pres.Close()
    Release-Com $pres
}

# The paragraph and run properties, written where the boxes are.
function Set-Paragraphs([string]$Xml, [string]$Name, [string[]]$PPr) {
    # The shape's paragraphs, in order, get these pPr (empty: unchanged).
    $re = New-Object Text.RegularExpressions.Regex("name=""$Name"".*?</p:txBody>", 'Singleline')
    $m = $re.Match($Xml)
    if (-not $m.Success) { throw "no shape $Name" }
    $body = $m.Value
    $out = New-Object Text.StringBuilder
    $last = 0
    $i = 0
    foreach ($p in [regex]::Matches($body, '<a:p>(<a:pPr[^>]*/>|<a:pPr[^>]*>.*?</a:pPr>)?')) {
        $null = $out.Append($body.Substring($last, $p.Index - $last))
        if ($i -lt $PPr.Count -and $PPr[$i]) {
            $null = $out.Append("<a:p>$($PPr[$i])")
        } else {
            $null = $out.Append($p.Value)
        }
        $last = $p.Index + $p.Length
        $i++
    }
    $null = $out.Append($body.Substring($last))
    $Xml.Substring(0, $m.Index) + $out.ToString() + $Xml.Substring($m.Index + $m.Length)
}

function Set-Body([string]$Xml, [string]$Name, [string]$BodyPr) {
    Set-First $Xml "(name=""$Name"".*?)<a:bodyPr[^>]*?(/>|>.*?</a:bodyPr>)" "`$1$BodyPr"
}

function Set-Run([string]$Xml, [string]$Name, [string]$Text, [string]$RPr) {
    # Split the run holding $Text so that $Text has its own rPr.
    Set-First $Xml "(name=""$Name"".*?)<a:r>(<a:rPr[^>]*?)/?>(?:</a:rPr>)?<a:t>([^<]*?)$([regex]::Escape($Text))([^<]*)</a:t></a:r>" `
        "`$1<a:r>`$2/><a:t>`$3</a:t></a:r><a:r>$RPr<a:t>$Text</a:t></a:r><a:r>`$2/><a:t>`$4</a:t></a:r>"
}

Edit-PackageParts $pptx @{
    'ppt/slides/slide2.xml' = {
        param($x)
        $x = Set-Paragraphs $x 'Marcadores' @(
            '<a:pPr marL="285750" indent="-285750"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>',
            '<a:pPr marL="285750" indent="-285750"><a:buSzPct val="150000"/><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>',
            '<a:pPr marL="285750" indent="-285750"><a:buClr><a:srgbClr val="FF0000"/></a:buClr><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>',
            '<a:pPr marL="285750" indent="-285750"><a:buFontTx/><a:buChar char="–"/></a:pPr>')
        $x = Set-Paragraphs $x 'Numeros' @(
            '<a:pPr marL="457200" indent="-457200"><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod" startAt="3"/></a:pPr>',
            '<a:pPr marL="457200" indent="-457200"><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod" startAt="3"/></a:pPr>',
            '<a:pPr marL="457200" indent="-457200"><a:buFont typeface="+mj-lt"/><a:buAutoNum type="alphaLcParenR"/></a:pPr>',
            '<a:pPr marL="457200" indent="-457200"><a:buFont typeface="+mj-lt"/><a:buAutoNum type="romanUcPeriod"/></a:pPr>',
            '<a:pPr marL="457200" indent="-457200"><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicParenBoth"/></a:pPr>')
        $x = Set-Paragraphs $x 'Niveis' @(
            '<a:pPr marL="342900" indent="-342900"><a:buAutoNum type="arabicPeriod"/></a:pPr>',
            '<a:pPr marL="800100" lvl="1" indent="-342900"><a:buAutoNum type="alphaLcPeriod"/></a:pPr>',
            '<a:pPr marL="800100" lvl="1" indent="-342900"><a:buAutoNum type="alphaLcPeriod"/></a:pPr>',
            '<a:pPr marL="342900" indent="-342900"><a:buAutoNum type="arabicPeriod"/></a:pPr>')
        $x = Set-Paragraphs $x 'Pendurado' @(
            '<a:pPr marL="342900" indent="-228600"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>')
        $x = Set-Paragraphs $x 'Negativo' @(
            '<a:pPr marL="114300" indent="-342900"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>',
            '<a:pPr marL="114300" indent="-342900"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>')
        Set-Paragraphs $x 'Largo' @(
            '<a:pPr marL="114300" indent="-114300"><a:buSzPct val="200000"/><a:buFont typeface="Arial"/><a:buChar char="W"/></a:pPr>',
            '<a:pPr marL="457200" indent="0"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>')
    }
    'ppt/slides/slide3.xml' = {
        param($x)
        $x = Set-Paragraphs $x 'Espacos' @('',
            '<a:pPr><a:spcBef><a:spcPts val="1200"/></a:spcBef><a:spcAft><a:spcPts val="600"/></a:spcAft></a:pPr>',
            '<a:pPr><a:spcBef><a:spcPct val="50000"/></a:spcBef></a:pPr>')
        $x = Set-Paragraphs $x 'Misto' @('',
            '<a:pPr><a:lnSpc><a:spcPct val="150000"/></a:lnSpc></a:pPr>')
        $x = Set-Run $x 'Misto' 'GRANDE' '<a:rPr lang="pt-BR" sz="3600" dirty="0"/>'
        $x = Set-First $x '(name="Misto".*?<a:p>)<a:endParaRPr ' '$1<a:endParaRPr sz="3600" '
        $sup = '<a:rPr lang="pt-BR" sz="1800" baseline="30000" dirty="0"/>'
        $sub = '<a:rPr lang="pt-BR" sz="1800" baseline="-25000" dirty="0"/>'
        $x = Set-Run $x 'Trechos' '3' $sup
        $x = Set-Run $x 'Trechos' 'sobrescrito' $sup
        $x = Set-Run $x 'Trechos' '2' $sub
        $x = Set-Run $x 'Trechos' 'subscrito' $sub
        $x = Set-Run $x 'Trechos' 'sublinhado' '<a:rPr lang="pt-BR" sz="1800" u="sng" dirty="0"/>'
        $x = Set-Run $x 'Trechos' 'duplo' '<a:rPr lang="pt-BR" sz="1800" u="dbl" dirty="0"/>'
        $x = Set-Run $x 'Trechos' 'riscado' '<a:rPr lang="pt-BR" sz="1800" strike="sngStrike" dirty="0"/>'
        $x = Set-Run $x 'Trechos' 'tachado' '<a:rPr lang="pt-BR" sz="1800" strike="dblStrike" dirty="0"/>'
        $x = Set-Run $x 'Trechos' 'Versal' '<a:rPr lang="pt-BR" sz="1800" cap="all" dirty="0"/>'
        $x = Set-Run $x 'Trechos' 'Versalete' '<a:rPr lang="pt-BR" sz="1800" cap="small" dirty="0"/>'
        Set-Run $x 'Trechos' 'espaçado' '<a:rPr lang="pt-BR" sz="1800" spc="300" dirty="0"/>'
    }
    'ppt/slides/slide4.xml' = {
        param($x)
        $x = Set-Body $x 'Ajuste90' '<a:bodyPr wrap="square" rtlCol="0"><a:normAutofit fontScale="90000" lnSpcReduction="10000"/></a:bodyPr>'
        $x = Set-Body $x 'Ajuste62' '<a:bodyPr wrap="square" rtlCol="0"><a:normAutofit fontScale="62500" lnSpcReduction="20000"/></a:bodyPr>'
        Set-Body $x 'Ajuste40' '<a:bodyPr wrap="square" rtlCol="0"><a:normAutofit fontScale="40000" lnSpcReduction="20000"/></a:bodyPr>'
    }
    'ppt/slides/slide5.xml' = {
        param($x)
        foreach ($face in 'Calibri', 'Arial') {
            foreach ($pct in 90, 80, 70, 60, 50) {
                $p = "<a:pPr><a:lnSpc><a:spcPct val=""$($pct * 1000)""/></a:lnSpc></a:pPr>"
                $x = Set-Paragraphs $x "Linha$face$pct" @($p, $p, $p)
            }
        }
        $x
    }
}
Write-Host "  $pptx"

Use-PowerPoint {
    param($pp)
    Export-PresentationPdf $pp $dir
}
