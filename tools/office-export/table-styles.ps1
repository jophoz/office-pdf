# Dump Excel's built-in table styles (TableStyleLight1..Dark11) from Excel
# itself into crates/xlsx/src/table_styles.txt. A workbook names them but
# does not carry their formats; they are the presets of ECMA-376
# (presetTableStyles.xml), read here through COM.
#
#     powershell -NoProfile -ExecutionPolicy Bypass -File tools\office-export\table-styles.ps1
#
# One line per element that has a format: style, element (the
# ST_TableStyleType name), then what it sets. Colours are `theme:tint`
# (the SpreadsheetML theme index: 0 lt1, 1 dk1, 2 lt2, 3 dk2, 4.. accents)
# or `#RRGGBB`; borders `style:colour` with the edges left, right, top,
# bottom, vertical, horizontal.

. "$PSScriptRoot\common.ps1"

$root = Resolve-Path "$PSScriptRoot\..\.."
$elements = @('wholeTable', 'headerRow', 'totalRow', 'firstColumn', 'lastColumn',
    'firstRowStripe', 'secondRowStripe', 'firstColumnStripe', 'secondColumnStripe',
    'firstHeaderCell', 'lastHeaderCell', 'firstTotalCell', 'lastTotalCell')
# XlBordersIndex: left 7, top 8, bottom 9, right 10, inside vertical 11,
# inside horizontal 12.
$edges = [ordered]@{ left = 7; right = 10; top = 8; bottom = 9; vertical = 11; horizontal = 12 }

function Format-Color($color, $theme, $tint) {
    if ($theme -is [int] -and $theme -gt 0) {
        $t = [double]$tint
        return '{0}:{1}' -f ($theme - 1), $t.ToString('R', [Globalization.CultureInfo]::InvariantCulture)
    }
    $c = [int]$color
    return '#{0:X2}{1:X2}{2:X2}' -f ($c -band 0xFF), (($c -shr 8) -band 0xFF), (($c -shr 16) -band 0xFF)
}

function Format-Border($b) {
    $style = switch ([int]$b.LineStyle) {
        1 {
            switch ([int]$b.Weight) { 1 { 'hair' } -4138 { 'medium' } 4 { 'thick' } default { 'thin' } }
        }
        -4119 { 'double' }
        -4115 { if ([int]$b.Weight -eq -4138) { 'mediumDashed' } else { 'dashed' } }
        -4118 { 'dotted' }
        4 { if ([int]$b.Weight -eq -4138) { 'mediumDashDot' } else { 'dashDot' } }
        5 { if ([int]$b.Weight -eq -4138) { 'mediumDashDotDot' } else { 'dashDotDot' } }
        13 { 'slantDashDot' }
        default { throw "line style $($b.LineStyle)" }
    }
    return '{0}:{1}' -f $style, (Format-Color $b.Color $b.ThemeColor $b.TintAndShade)
}

$lines = New-Object Collections.Generic.List[string]
Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $names = foreach ($ts in $wb.TableStyles) {
        if ($ts.BuiltIn -and $ts.Name -like 'TableStyle*') { $ts.Name }
    }
    foreach ($name in $names) {
        $ts = $wb.TableStyles.Item($name)
        for ($i = 0; $i -lt $elements.Count; $i++) {
            $e = $ts.TableStyleElements.Item($i)
            if (-not $e.HasFormat) { continue }
            $parts = @($name, $elements[$i])
            $in = $e.Interior
            if ($null -ne $in.Pattern -and $in.Pattern -ne [DBNull]::Value -and [int]$in.Pattern -ne -4142) {
                if ([int]$in.Pattern -ne 1) { throw "$name $($elements[$i]): pattern $($in.Pattern)" }
                $parts += 'fill=' + (Format-Color $in.Color $in.ThemeColor $in.TintAndShade)
            }
            $f = $e.Font
            if ($f.Bold -is [bool]) { $parts += 'bold=' + ([int]$f.Bold) }
            if ($f.Italic -is [bool]) { $parts += 'italic=' + ([int]$f.Italic) }
            if ($f.Strikethrough -is [bool]) { $parts += 'strike=' + ([int]$f.Strikethrough) }
            if ($f.Underline -is [int] -and $f.Underline -ne -4142) { $parts += 'underline=' + $f.Underline }
            if ($f.Color -is [double] -or $f.Color -is [int]) {
                $parts += 'color=' + (Format-Color $f.Color $f.ThemeColor $f.TintAndShade)
            }
            foreach ($k in $edges.Keys) {
                $b = $e.Borders.Item($edges[$k])
                if ([int]$b.LineStyle -ne -4142) { $parts += "$k=" + (Format-Border $b) }
            }
            if ([int]$e.StripeSize -ne 1) { $parts += 'size=' + $e.StripeSize }
            $lines.Add($parts -join ' ')
        }
    }
    $wb.Close($false)
}
$header = @(
    '# Excel''s built-in table styles, from tools/office-export/table-styles.ps1:',
    '# style element fill=, color= (theme:tint or #RRGGBB), bold=, italic=,',
    '# strike=, underline=, left/right/top/bottom/vertical/horizontal=style:colour, size=.'
)
[IO.File]::WriteAllLines("$root\crates\xlsx\src\table_styles.txt", [string[]]($header + $lines),
    (New-Object Text.UTF8Encoding $false))
"$($lines.Count) elements"
