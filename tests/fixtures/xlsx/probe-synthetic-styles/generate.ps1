# probe-synthetic-styles: bold and italic asked of fonts that lack the face,
# in cells. Lucida Console, Century and Microsoft Sans Serif have a regular
# face only; Tahoma has regular and bold, no italic. Column B holds each font
# in the four styles (regular, bold, italic, bold italic) at 20 pt; then
# Century bold at 11 and 40 pt and in red. Normal font Calibri 11.
#
# Measures (docs/MEASUREMENTS.md, "Negrito e itálico sintéticos"): how the
# export draws the missing face (mutool trace: text render mode, line width,
# text matrix), and its advances (mutool stext).

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$text = 'Hamburgefonstiv 0123'

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    $ws = $wb.Worksheets.Item(1)
    $ws.Columns('B').ColumnWidth = 60
    $script:row = 2

    function Add-Cell([string]$Font, [double]$Size, [bool]$Bold, [bool]$Italic, [int]$Rgb = 0) {
        $c = $ws.Range("B$script:row")
        $c.Value2 = $text
        $c.Font.Name = $Font
        $c.Font.Size = $Size
        $c.Font.Bold = $Bold
        $c.Font.Italic = $Italic
        $c.Font.Color = $Rgb
        $c.HorizontalAlignment = -4131  # xlLeft
        $script:row++
    }

    foreach ($font in 'Lucida Console', 'Century', 'Microsoft Sans Serif', 'Tahoma') {
        Add-Cell $font 20 $false $false
        Add-Cell $font 20 $true $false
        Add-Cell $font 20 $false $true
        Add-Cell $font 20 $true $true
    }
    Add-Cell 'Century' 11 $true $false
    Add-Cell 'Century' 40 $true $false
    Add-Cell 'Century' 20 $true $false 255  # red (BGR)
    $ws.Rows("2:$script:row").AutoFit() | Out-Null

    Save-Workbook $wb $PSScriptRoot
}
