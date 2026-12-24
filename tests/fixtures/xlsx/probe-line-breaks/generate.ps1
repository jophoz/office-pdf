# probe-line-breaks: where Excel may break a wrapped line around
# punctuation and symbols (Arial 14, the Normal font Calibri 11). One row
# per character c, the text "aaaaaa" + c + "bbbbbbbbbbbb" in B and
# "123456" + c + "567856785678" in C, in columns about 76 pt wide: wider
# than "aaaaaa" + c and a "b", narrower than the whole. The first line
# ends after c where Excel may break after it, before c where it may break
# only before it, and in the "b"s or digits (a word too long for the
# column, broken by character) where it may do neither.
#
# Measures (docs/MEASUREMENTS.md, "Quebra de texto no Excel"): the break
# opportunities against UAX #14 and PowerPoint's.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$chars = @(
    0x2F, 0x5C, 0x2D, 0x2010, 0x2013, 0x2014, 0x2B, 0x3D, 0x25, 0x28, 0x29,
    0x5B, 0x5D, 0x7B, 0x7D, 0x2E, 0x2C, 0x3A, 0x3B, 0x21, 0x3F, 0x26, 0x5F,
    0x7C, 0x40, 0x23, 0x2A, 0x22, 0x27, 0x2019, 0xAB, 0xBB, 0x24, 0x20AC,
    0xB0, 0x7E, 0x3C, 0x3E, 0xB7, 0x2026
)

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    $ws = $wb.Worksheets.Item(1)
    $ws.Columns('A').ColumnWidth = 8
    $ws.Range('B:C').ColumnWidth = 14
    $row = 1
    foreach ($code in $chars) {
        $c = [string][char]$code
        $ws.Cells($row, 1).Value2 = ('U+{0:X4}' -f $code)
        $i = 0
        foreach ($text in "aaaaaa${c}bbbbbbbbbbbb", "123456${c}567856785678") {
            $cell = $ws.Cells($row, 2 + $i)
            # Text, not a formula or a number ("=", "+", "-" lead nothing here).
            $cell.NumberFormat = '@'
            $cell.Value2 = $text
            $cell.Font.Name = 'Arial'
            $cell.Font.Size = 14
            $cell.WrapText = $true
            $i++
        }
        $row++
    }
    [void]$ws.Rows("1:$($row - 1)").AutoFit()

    Save-Workbook $wb $PSScriptRoot
}
