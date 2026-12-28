# probe-text-layout: tab stops, vertical text, columns and character
# formats PowerPoint draws beyond colour and weight. Theme fonts pinned to
# Calibri, text in Arial 18 unless noted; boxes without autofit, a thin
# outline marking each.
#
# The object model does not reach every attribute: each box is named and the
# XML takes its text body afterwards.
#
# 1. Tabs, 2 columns by 5 rows: default stops (72 pt); text past the first
#    stop; stops left, centred, right and decimal; hanging indent with a tab
#    after the number; stops within a hanging indent; defTabSz 36 pt;
#    centred and right-aligned paragraphs; a tab that wraps; a right stop
#    with text too wide for it.
# 2. Vertical text: vert, vert270, eaVert, mongolianVert, wordArtVert,
#    wordArtVertRtl; vert anchored in the middle and at the bottom; vert270
#    anchored at the bottom; vert in a turned shape; bodyPr rot 30 degrees;
#    upright in a turned shape.
# 3. Columns: two with 20 pt between; three that overflow; two anchored in
#    the middle, short text; two with bullets and spacing; two anchored at
#    the bottom; two with autofit scales saved.
# 4. Hyperlink; hyperlink with its own colour; highlight; every underline;
#    underline with its own fill and line.
# 5. Gradient text, half transparent text, outlined text, outline only;
#    anchorCtr with each alignment; wrap none with anchorCtr; distributed
#    and justified low; right to left; a text with a shadow.
# 6. spcFirstLastPara at the top, in the middle, at the bottom and in
#    columns; anchorCtr around indented and bulleted paragraphs.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Get-Run([string]$Text, [string]$Attributes = '', [string]$Children = '') {
    if ($Attributes -notmatch 'sz=') { $Attributes += ' sz="1800"' }
    $fill = if ($Children -match 'Fill|a:ln') { '' } else { '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>' }
    $color = $Children -creplace '<a:(hlinkClick|highlight|uFill|uLn).*', ''
    $rest = $Children.Substring($color.Length)
    "<a:r><a:rPr lang=`"pt-BR`"$Attributes>$fill$color$(if ($rest -match '^<a:hl') { '' } else { $rest })<a:latin typeface=`"Arial`"/><a:cs typeface=`"Arial`"/>$(if ($rest -match '^<a:hl') { $rest })</a:rPr><a:t>$Text</a:t></a:r>"
}

function Get-Para([string]$Runs, [string]$Attributes = '', [string]$Children = '') {
    "<a:p><a:pPr$Attributes>$Children</a:pPr>$Runs</a:p>"
}

function Get-Body([string]$Paragraphs, [string]$Attributes = '', [string]$Fit = '<a:noAutofit/>') {
    if ($Attributes -notmatch 'wrap=') { $Attributes += ' wrap="square"' }
    if ($Attributes -notmatch 'anchor=') { $Attributes += ' anchor="t"' }
    "<p:txBody><a:bodyPr$Attributes>$Fit</a:bodyPr><a:lstStyle/>$Paragraphs</p:txBody>"
}

$tab = "`t"
$stops = '<a:tabLst><a:tab pos="1270000" algn="l"/><a:tab pos="2540000" algn="ctr"/><a:tab pos="3810000" algn="r"/><a:tab pos="4445000" algn="dec"/></a:tabLst>'
$left = ' algn="l"'
$tabs = @(
    (Get-Body ((Get-Para (Get-Run "a${tab}b${tab}c") $left) + (Get-Para (Get-Run "abc${tab}def${tab}${tab}g") $left))),
    (Get-Body ((Get-Para (Get-Run "Um texto longo${tab}b${tab}c") $left) + (Get-Para (Get-Run "abcdefg${tab}b") $left))),
    (Get-Body ((Get-Para (Get-Run "x${tab}esq${tab}meio${tab}dir${tab}12,5") $left $stops) + (Get-Para (Get-Run "xy${tab}esquerda${tab}no meio${tab}direita${tab}1234.75") $left $stops))),
    (Get-Body (Get-Para (Get-Run "1.${tab}Primeiro item que quebra em duas linhas por ser comprido demais") ' marL="457200" indent="-457200" algn="l"')),
    (Get-Body (Get-Para (Get-Run "1${tab}2${tab}3${tab}4") ' marL="914400" indent="-914400" algn="l"' '<a:tabLst><a:tab pos="457200" algn="l"/></a:tabLst>')),
    (Get-Body (Get-Para (Get-Run "a${tab}b${tab}c${tab}d") ' algn="l" defTabSz="457200"')),
    (Get-Body ((Get-Para (Get-Run "a${tab}b${tab}c") ' algn="ctr"') + (Get-Para (Get-Run "a${tab}b") ' algn="r"'))),
    (Get-Body (Get-Para (Get-Run "Texto com tabs${tab}que passa${tab}da largura${tab}toda${tab}da caixa") $left)),
    (Get-Body (Get-Para (Get-Run "Texto comprido${tab}direita bem longa${tab}z") $left '<a:tabLst><a:tab pos="2540000" algn="r"/></a:tabLst>')),
    (Get-Body (Get-Para ((Get-Run "grande${tab}" ' sz="2800"') + (Get-Run "pequeno${tab}fim" ' sz="1200"')) $left))
)

$two = (Get-Para (Get-Run 'Texto em pe') $left) + (Get-Para (Get-Run 'segundo') $left)
$vertical = @(
    (Get-Body $two ' vert="vert"'), (Get-Body $two ' vert="vert270"'), (Get-Body $two ' vert="eaVert"'),
    (Get-Body $two ' vert="mongolianVert"'),
    (Get-Body (Get-Para (Get-Run 'ABgj') $left) ' vert="wordArtVert"'),
    (Get-Body (Get-Para (Get-Run 'ABgj') $left) ' vert="wordArtVertRtl"'),
    (Get-Body $two ' vert="vert" anchor="ctr"'), (Get-Body $two ' vert="vert" anchor="b"'),
    (Get-Body $two ' vert="vert270" anchor="b" lIns="0" tIns="127000"'),
    (Get-Body $two ' vert="vert"'), (Get-Body $two ' rot="1800000"'), (Get-Body $two ' upright="1"')
)

$long = 'O texto corre pela primeira coluna ate o pe da caixa e continua no alto da segunda, linha por linha, sem voltar para a primeira.'
$bullet = '<a:spcBef><a:spcPts val="600"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/>'
$hang = ' marL="228600" indent="-228600" algn="l"'
$items = -join (1..6 | ForEach-Object { Get-Para (Get-Run "Item numero $_") $hang $bullet })
$columns = @(
    (Get-Body (Get-Para (Get-Run $long) $left) ' numCol="2" spcCol="254000"'),
    (Get-Body (Get-Para (Get-Run "$long $long") $left) ' numCol="3" spcCol="127000"'),
    (Get-Body ((Get-Para (Get-Run 'Curto') $left) + (Get-Para (Get-Run 'dois') $left)) ' numCol="2" anchor="ctr"'),
    (Get-Body $items ' numCol="2" spcCol="127000"'),
    (Get-Body $items ' numCol="2" spcCol="127000" anchor="b"'),
    (Get-Body (Get-Para (Get-Run $long) $left) ' numCol="2" spcCol="254000"' '<a:normAutofit fontScale="70000" lnSpcReduction="20000"/>')
)

$link = '<a:hlinkClick r:id="rId90"/>'
$yellow = '<a:highlight><a:srgbClr val="FFFF00"/></a:highlight>'
$kinds = 'sng', 'dbl', 'heavy', 'dotted', 'dottedHeavy', 'dash', 'dashHeavy', 'dashLong', 'dashLongHeavy',
    'dotDash', 'dotDashHeavy', 'dotDotDash', 'dotDotDashHeavy', 'wavy', 'wavyHeavy', 'wavyDbl', 'words'
$formats = @(
    (Get-Body ((Get-Para ((Get-Run 'Um ') + (Get-Run 'link do tema' '' $link) + (Get-Run ' no meio')) $left) +
        (Get-Para (Get-Run 'link vermelho' '' "<a:solidFill><a:srgbClr val=`"FF0000`"/></a:solidFill>$link") $left))),
    (Get-Body ((Get-Para ((Get-Run 'Antes ') + (Get-Run 'realce gj' '' $yellow) + (Get-Run ' depois')) $left) +
        (Get-Para ((Get-Run 'Alto ' ' sz="2800"') + (Get-Run 'baixo realcado que quebra a linha' '' $yellow)) $left '<a:lnSpc><a:spcPct val="150000"/></a:lnSpc>')))
)
$formats += foreach ($k in $kinds) { Get-Body (Get-Para (Get-Run "$k agj xy" " u=`"$k`"") $left) }
$formats += Get-Body (Get-Para (Get-Run 'uFill agj' ' u="sng"' '<a:uFill><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:uFill>') $left)

$two28 = ' sz="2800" b="1"'
$grad = '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>'
$side = $grad.Replace('5400000', '0')
$stroke = '<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>'
$fills = @(
    (Get-Body ((Get-Para (Get-Run 'Degrade' $two28 $grad) $left) + (Get-Para (Get-Run 'segunda' $two28 $grad) $left))),
    (Get-Body (Get-Para (Get-Run 'Degrade' $two28 $side) $left)),
    (Get-Body (Get-Para (Get-Run 'Alfa 50' $two28 '<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr></a:solidFill>') $left)),
    (Get-Body (Get-Para (Get-Run 'Contorno' $two28 "$stroke<a:solidFill><a:srgbClr val=`"FFFF00`"/></a:solidFill>") $left)),
    (Get-Body (Get-Para (Get-Run 'Vazado' $two28 "$stroke<a:noFill/>") $left)),
    (Get-Body ((Get-Para (Get-Run 'Um texto') $left) + (Get-Para (Get-Run 'mais comprido') $left)) ' anchorCtr="1"'),
    (Get-Body ((Get-Para (Get-Run 'Um texto') ' algn="r"') + (Get-Para (Get-Run 'mais comprido') ' algn="r"')) ' anchorCtr="1" anchor="ctr"'),
    (Get-Body ((Get-Para (Get-Run 'Um texto') $left) + (Get-Para (Get-Run 'mais comprido') $left)) ' anchorCtr="1" wrap="none"'),
    (Get-Body (Get-Para (Get-Run 'Texto distribuido em duas linhas inteiras') ' algn="dist"')),
    (Get-Body (Get-Para (Get-Run 'Texto justificado baixo em duas linhas') ' algn="justLow"')),
    (Get-Body (Get-Para (Get-Run 'Da direita') ' rtl="1" algn="l"')),
    (Get-Body (Get-Para (Get-Run 'Sombra' $two28 '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill><a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="60000"/></a:srgbClr></a:outerShdw></a:effectLst>') $left))
)

$gaps = '<a:spcBef><a:spcPts val="1200"/></a:spcBef><a:spcAft><a:spcPts val="2400"/></a:spcAft>'
$spaced = -join ('Primeiro', 'segundo', 'terceiro' | ForEach-Object { Get-Para (Get-Run $_) $left $gaps })
$outer = @(
    (Get-Body $spaced ' spcFirstLastPara="1"'), (Get-Body $spaced ' spcFirstLastPara="1" anchor="ctr"'),
    (Get-Body $spaced ' spcFirstLastPara="1" anchor="b"'),
    (Get-Body "$spaced$spaced" ' spcFirstLastPara="1" numCol="2"'),
    (Get-Body $two.Replace(' algn="l"', ' marL="914400" indent="-457200" algn="l"') ' anchorCtr="1"'),
    (Get-Body $items ' anchorCtr="1"')
)

# Per slide: the bodies, then columns, box width and height and the steps.
$slides = @(
    @($tabs, 2, 420, 80, 460, 100), @($vertical, 6, 100, 200, 150, 240), @($columns, 2, 420, 140, 460, 170),
    @($formats, 4, 210, 70, 230, 100), @($fills, 4, 210, 90, 230, 120),
    @($outer, 2, 420, 160, 460, 170)
)

Use-PowerPoint {
    param($pp)
    $pres = $pp.Presentations.Add(0)
    $theme = $pres.SlideMaster.Theme.ThemeFontScheme
    $theme.MajorFont.Item(1).Name = 'Calibri'
    $theme.MinorFont.Item(1).Name = 'Calibri'
    $blank = $pres.SlideMaster.CustomLayouts.Item(7)
    for ($k = 1; $k -le $slides.Count; $k++) {
        $s = $pres.Slides.AddSlide($k, $blank)
        $bodies, $cols, $w, $h, $dx, $dy = $slides[$k - 1]
        for ($j = 0; $j -lt $bodies.Count; $j++) {
            $x = $s.Shapes.AddShape(1, 30 + $dx * ($j % $cols), 20 + $dy * [math]::Floor($j / $cols), $w, $h)
            $x.Fill.Visible = 0
            $x.Line.Weight = 0.5
            $x.Line.ForeColor.RGB = 0xC0C0C0
            $x.Name = "E$j"
            if ($k -eq 2 -and ($j -eq 9 -or $j -eq 11)) { $x.Rotation = 30 }
        }
    }
    $pptx = Join-Path $PSScriptRoot 'input.pptx'
    Remove-Item $pptx -ErrorAction SilentlyContinue
    $pres.SaveAs($pptx, 24)                                  # ppSaveAsOpenXMLPresentation
    $pres.Close()
    Release-Com $pres

    $edits = @{}
    for ($n = 0; $n -lt $slides.Count; $n++) {
        $list = $slides[$n][0]
        $edits["ppt/slides/slide$($n + 1).xml"] = {
            param($x)
            for ($i = 0; $i -lt $list.Count; $i++) {
                $x = Set-First $x "(name=`"E$i`".*?)<p:txBody>.*?</p:txBody>" "`$1$($list[$i])"
            }
            $x
        }.GetNewClosure()
    }
    $edits['ppt/slides/_rels/slide4.xml.rels'] = {
        param($x)
        Set-First $x '</Relationships>' '<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>'
    }
    Edit-PackageParts $pptx $edits
    Write-Host "  $pptx"
    Export-PresentationPdf $pp $PSScriptRoot
}
