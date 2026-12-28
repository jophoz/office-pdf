# probe-headings-font: printed headings under other Normal fonts. The
# Normal font of this workbook is Arial 14; A4, default margins.
#
# Sheets, in order:
# - Simples: A1:D10 filled, headings and gridlines.
# - Escala: the same at 70 %.
# - Cem: print area A98:C102.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

function Fill-Grid($ws, [int]$rows, [int]$cols) {
    $data = New-Object 'object[,]' $rows, $cols
    for ($r = 0; $r -lt $rows; $r++) {
        for ($c = 0; $c -lt $cols; $c++) {
            $data[$r, $c] = [string][char](65 + $c) + ($r + 1)
        }
    }
    $range = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($rows, $cols))
    $range.Value2 = $data
}

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Arial'
    Set-ComInvariant $normal 'Size' ([double]14)
    $names = 'Simples', 'Escala', 'Cem'
    while ($wb.Worksheets.Count -lt $names.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    for ($i = 0; $i -lt $names.Count; $i++) {
        $wb.Worksheets.Item($i + 1).Name = $names[$i]
        $wb.Worksheets.Item($i + 1).PageSetup.PrintHeadings = $true
    }

    foreach ($name in 'Simples', 'Escala') {
        $ws = $wb.Worksheets.Item($name)
        Fill-Grid $ws 10 4
        $ws.PageSetup.PrintGridlines = $true
    }
    $wb.Worksheets.Item('Escala').PageSetup.Zoom = 70

    $ws = $wb.Worksheets.Item('Cem')
    Set-ComInvariant $ws.Range('A98:C102') 'Value2' 'x'
    Set-ComInvariant $ws.PageSetup 'PrintArea' '$A$98:$C$102'

    $wb.Worksheets.Item(1).Activate()
    Save-Workbook $wb $PSScriptRoot
}
