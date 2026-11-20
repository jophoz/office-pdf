# probe-wrap: how Excel wraps and places text in cells (Arial, so the metrics
# are known: hhea 1854/434/67 of 2048).
#
# Measures (docs/MEASUREMENTS.md, "Quebra de texto no Excel"):
# - B2: a word wider than its column (does Excel break it between characters?)
# - row 3: the same sentence wrapped left, centre, right and justified
# - B4: an explicit line break (Alt+Enter) in a wrapped cell
# - row 5: wrapped text at 8 and 20 pt (line step against the font size)
# - B6/D7: unwrapped text overflowing into empty neighbours, left and centred
# - B8: text ending in a line break

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$sentence = 'Texto com várias palavras que quebra em linhas'

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Cells.Font.Name = 'Arial'
    $ws.Cells.Font.Size = 11
    foreach ($col in 'B', 'C', 'D', 'E') { $ws.Columns($col).ColumnWidth = 12 }

    function Set-Cell($addr, $text, [int]$align = -4131, [bool]$wrap = $true, [double]$size = 11) {
        $c = $ws.Range($addr)
        $c.Value2 = $text
        $c.WrapText = $wrap
        $c.HorizontalAlignment = $align
        $c.VerticalAlignment = -4160  # xlTop
        $c.Font.Size = $size
    }

    Set-Cell 'B2' 'Supercalifragilisticexpialidocious'
    Set-Cell 'B3' $sentence -4131   # xlLeft
    Set-Cell 'C3' $sentence -4108   # xlCenter
    Set-Cell 'D3' $sentence -4152   # xlRight
    Set-Cell 'E3' $sentence -4130   # xlJustify
    Set-Cell 'B4' "Linha um`nLinha dois"
    Set-Cell 'B5' $sentence -4131 $true 8
    Set-Cell 'C5' $sentence -4131 $true 20
    Set-Cell 'B6' 'Texto sem quebra que transborda para a direita' -4131 $false
    Set-Cell 'D7' 'Centralizado que transborda' -4108 $false
    Set-Cell 'B8' "Termina em quebra`n"
    $ws.Rows('2:8').AutoFit() | Out-Null

    Save-Workbook $wb $PSScriptRoot
}
