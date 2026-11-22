# probe-print-scale: how the Normal font scales the printed grid (X3).
# probe-grid showed that Excel prints rows and columns at sizes that depend
# on the Normal font, not only on the stored widths and heights; this case
# repeats a small grid under many Normal fonts.
#
# For each font, a workbook with columns B-D 10 wide, rows 2 and 4 at the
# default height, row 3 at 30 pt, and thin borders on B2:D4, exported to
# variants/<font>-<size>.pdf. expected.tsv gets one line per font:
# font, size, the default row height and the column width in points as
# Excel reports them on screen. input.xlsx and reference.pdf are the first
# font's.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$fonts = @(
    @('Aptos Narrow', 11), @('Aptos Narrow', 8), @('Aptos Narrow', 14), @('Aptos Narrow', 20),
    @('Calibri', 11), @('Arial', 10), @('Arial', 8), @('Arial', 12), @('Arial', 20),
    @('Times New Roman', 12), @('Courier New', 10), @('Verdana', 10), @('Aptos', 11),
    @('Segoe UI', 9), @('Consolas', 11)
)

$variants = Join-Path $PSScriptRoot 'variants'
New-Item -ItemType Directory -Force $variants | Out-Null
$out = New-Object System.Collections.Generic.List[string]
$inv = [Globalization.CultureInfo]::InvariantCulture

Use-Excel {
    param($xl)
    for ($i = 0; $i -lt $fonts.Count; $i++) {
        $name, $size = $fonts[$i]
        $wb = $xl.Workbooks.Add()
        $normal = $wb.Styles.Item('Normal').Font
        Set-ComInvariant $normal 'Name' $name
        Set-ComInvariant $normal 'Size' ([double]$size)
        $ws = $wb.Worksheets.Item(1)
        Set-ComInvariant $ws.Range('B:D') 'ColumnWidth' ([double]10)
        Set-ComInvariant $ws.Rows.Item(3) 'RowHeight' ([double]30)
        $grid = $ws.Range('B2:D4')
        foreach ($edge in 7, 8, 9, 10, 11, 12) {
            $b = $grid.Borders.Item($edge)
            $b.LineStyle = 1
            $b.Weight = 2
        }
        $out.Add(('{0}`t{1}`t{2}`t{3}' -f $name, $size, $ws.Rows.Item(2).RowHeight.ToString($inv),
                $ws.Columns.Item(2).Width.ToString($inv)).Replace('`t', "`t"))
        $pdf = Join-Path $variants ('{0}-{1}.pdf' -f $name.Replace(' ', ''), $size)
        if ($i -eq 0) {
            Save-Workbook $wb $PSScriptRoot
            Copy-Item (Join-Path $PSScriptRoot 'reference.pdf') $pdf
        } else {
            Remove-Item $pdf -ErrorAction SilentlyContinue
            $wb.ExportAsFixedFormat(0, $pdf, 0, $true, $false)
            $wb.Close($false)
            Release-Com $wb
        }
    }
}
[IO.File]::WriteAllLines((Join-Path $PSScriptRoot 'expected.tsv'), $out, (New-Object Text.UTF8Encoding $false))
