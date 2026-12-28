# probe-default-row: a default row height that is not the Normal font's
# (Calibri 11, A4, default margins): what the printed rows scale by.
#
# Sheets, in order:
# - Arial: every cell in Arial 11 (Excel stores 13.8 pt for 14.4).
# - Tamanho: every cell in 16 pt.
# - Altura: every row 20 pt high.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Fill-Rows($ws) {
    # Bottom, middle, top and wrapped text; row 3 is 30 pt high, row 5 has
    # 20 pt text, row 7 three wrapped lines.
    for ($r = 1; $r -le 12; $r++) {
        foreach ($c in 'A', 'B', 'C', 'D') { Set-ComInvariant $ws.Range("$c$r") 'Value2' "$c$r" }
    }
    $ws.Range('B1:B12').VerticalAlignment = -4108
    $ws.Range('C1:C12').VerticalAlignment = -4160
    $ws.Range('D1:D12').WrapText = $true
    $ws.Rows.Item(3).RowHeight = 30
    Set-ComInvariant $ws.Range('A5').Font 'Size' ([double]20)
    Set-ComInvariant $ws.Range('D7') 'Value2' "D7`nx7`ny7"
    foreach ($edge in 7, 8, 9, 10, 11, 12) {
        $b = $ws.Range('A1:D12').Borders.Item($edge)
        $b.LineStyle = 1
        $b.Weight = 2
    }
}

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    $names = 'Arial', 'Tamanho', 'Altura'
    while ($wb.Worksheets.Count -lt $names.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    for ($i = 0; $i -lt $names.Count; $i++) { $wb.Worksheets.Item($i + 1).Name = $names[$i] }

    Set-ComInvariant $wb.Worksheets.Item('Arial').Cells.Font 'Name' 'Arial'
    Set-ComInvariant $wb.Worksheets.Item('Tamanho').Cells.Font 'Size' ([double]16)
    $wb.Worksheets.Item('Altura').Cells.RowHeight = 20
    foreach ($name in $names) { Fill-Rows $wb.Worksheets.Item($name) }

    $wb.Worksheets.Item(1).Activate()
    Save-Workbook $wb $PSScriptRoot
}
