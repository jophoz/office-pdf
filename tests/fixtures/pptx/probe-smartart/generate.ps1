# probe-smartart: SmartArt (P7) as its drawing (ppt/diagrams/drawingN.xml,
# the shapes PowerPoint lays out and saves with the diagram). Theme fonts
# Calibri. Levels 1 and 2 of the presentation's defaultTextStyle are red and
# italic, of the master's otherStyle green and underlined (written into the
# XML), so what a node's text leaves out shows which one it inherits.
#
# Slides, in order:
# 1. Basic Block List with five named nodes.
# 2. Basic Process (blocks and arrows) and Basic Cycle (circles and curved
#    arrows), side by side.
# 3. Organization Chart (connectors) and Vertical Bullet List (a text box
#    beside each shape: dsp:txXfrm differs from the shape).
# 4. Basic Block List moved and resized after it was laid out, with one
#    node filled orange and one with bold text.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Get-Bgr([int]$Rgb) {
    (($Rgb -band 0xFF) -shl 16) -bor ($Rgb -band 0xFF00) -bor (($Rgb -shr 16) -band 0xFF)
}

Use-PowerPoint {
    param($pp)
    # With a window: SmartArt fails through COM without one.
    $pres = $pp.Presentations.Add(-1)
    $master = $pres.SlideMaster
    $fonts = $master.Theme.ThemeFontScheme
    $fonts.MajorFont.Item(1).Name = 'Calibri'
    $fonts.MinorFont.Item(1).Name = 'Calibri'
    $blank = $master.CustomLayouts.Item(7)

    function Get-Layout([string]$Name) {
        $layouts = $pp.SmartArtLayouts
        for ($i = 1; $i -le $layouts.Count; $i++) {
            $l = $layouts.Item($i)
            if ($l.Id -eq "urn:microsoft.com/office/officeart/2005/8/layout/$Name") { return $l }
        }
        throw "no SmartArt layout $Name"
    }
    function New-Art($slide, $layout, $left, $top, $w, $h, [string[]]$texts) {
        $shape = $slide.Shapes.AddSmartArt((Get-Layout $layout), $left, $top, $w, $h)
        $nodes = $shape.SmartArt.AllNodes
        while ($nodes.Count -lt $texts.Count) { $null = $shape.SmartArt.AllNodes.Add() }
        while ($nodes.Count -gt $texts.Count) { $nodes.Item($nodes.Count).Delete() }
        for ($i = 0; $i -lt $texts.Count; $i++) {
            $nodes.Item($i + 1).TextFrame2.TextRange.Text = $texts[$i]
        }
        $shape
    }

    $s = $pres.Slides.AddSlide(1, $blank)
    $null = New-Art $s 'default' 60 40 840 460 @('Planejar', 'Medir', 'Comparar', 'Corrigir', 'Publicar')

    $s = $pres.Slides.AddSlide(2, $blank)
    $null = New-Art $s 'process1' 30 60 440 200 @('Ler', 'Medir', 'Desenhar')
    $null = New-Art $s 'cycle2' 500 40 430 460 @('Um', 'Dois', 'Tres', 'Quatro')

    $s = $pres.Slides.AddSlide(3, $blank)
    $null = New-Art $s 'orgChart1' 20 40 460 400 @('Diretoria', 'Assistente', 'Area A', 'Area B', 'Area C')
    $null = New-Art $s 'vList2' 500 40 430 300 @('Primeiro item', 'Segundo item', 'Terceiro item')

    $s = $pres.Slides.AddSlide(4, $blank)
    $art = New-Art $s 'default' 60 40 600 300 @('A', 'B', 'C', 'D')
    $nodes = $art.SmartArt.AllNodes
    $nodes.Item(2).Shapes.Item(1).Fill.ForeColor.RGB = Get-Bgr 0xED7D31
    $nodes.Item(3).TextFrame2.TextRange.Font.Bold = -1
    $art.Left = 200.5
    $art.Top = 150.25

    Save-Presentation $pres $PSScriptRoot
}

$pptx = Join-Path $PSScriptRoot 'input.pptx'
function Set-Levels([string]$Xml, [string]$List, [string]$Attr, [string]$Rgb) {
    foreach ($lvl in 'lvl1pPr', 'lvl2pPr') {
        $Xml = Set-First $Xml "(<p:$List>.*?<a:$lvl[^>]*><a:defRPr sz=`"1800`" kern=`"1200`")><a:solidFill><a:schemeClr val=`"tx1`"/>" `
            "`${1} $Attr><a:solidFill><a:srgbClr val=`"$Rgb`"/>"
    }
    $Xml
}
Edit-PackageParts $pptx @{
    'ppt/presentation.xml' = { param($x) Set-Levels $x 'defaultTextStyle' 'i="1"' 'FF0000' }
    'ppt/slideMasters/slideMaster1.xml' = { param($x) Set-Levels $x 'otherStyle' 'u="sng"' '00B050' }
}
Use-PowerPoint {
    param($pp)
    Export-PresentationPdf $pp $PSScriptRoot
}
