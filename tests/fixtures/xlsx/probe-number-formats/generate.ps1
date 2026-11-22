# probe-number-formats: what Excel shows for each number format, for the
# formatter (X2). Each row is one format code (set in en-US syntax through
# Set-ComInvariant, so Excel stores its built-in id when there is one), each
# column one value. Columns are wide so no cell shows ####.
#
# The rows follow $sets below.
#
# Besides input.xlsx and reference.pdf, writes expected.tsv: row, column and
# Range.Text (what the cell displays) of every value cell, as Excel reports
# it. crates/xlsx/tests/numfmt.rs formats each cell and compares.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$values = @(1234.5678, -1234.5678, 0, 0.125, 45678.7535, 0.0000001, 123456789012345, 'abc')
$dateValues = @(45678.7535, 1, 60, 61, 0.999994, 45678.5000057870, 2.75, 0)

$formats = @(
    # Built-in ids 0-49 (as Excel maps them for this locale)
    'General', '0', '0.00', '#,##0', '#,##0.00', '0%', '0.00%', '0.00E+00',
    '# ?/?', '# ??/??', '#,##0 ;(#,##0)', '#,##0 ;[Red](#,##0)',
    '#,##0.00;(#,##0.00)', '#,##0.00;[Red](#,##0.00)', '##0.0E+0', '@',
    '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
    '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
    # Custom codes
    '0.0', '#,##0.000', '00000', '#', '#.##', '0.###', '?.??', '# ?/8',
    '0;[Red]-0', '[Blue]#,##0;[Red](#,##0);"zero";"txt "@',
    '[>=1000]#,##0,"K";0', '#,##0,,"M"', '"R$ "#,##0.00',
    '[$R$-416] #,##0.00', '0.00\%', '"Pre"@"Pós"', '0.0E+0', '0.00E-00'
)
$dateFormats = @(
    'm/d/yyyy', 'd-mmm-yy', 'd-mmm', 'mmm-yy', 'h:mm AM/PM', 'h:mm:ss AM/PM',
    'h:mm', 'h:mm:ss', 'm/d/yyyy h:mm', 'mm:ss', '[h]:mm:ss', 'mm:ss.0',
    'dd/mm/yyyy hh:mm:ss', 'd "de" mmmm "de" yyyy', 'dddd', 'ddd, dd/mmm/yy',
    'mmmmm', 'h:mm:ss A/P', '[mm]:ss', 'mm:ss.00', 'yyyy-mm-dd"T"hh:mm',
    'yy', 'd/m', 'hh "h" mm "min"', '[s]'
)

# The General format's width limit and switch to scientific, signs that
# round away, and dates out of Excel's range (-1, past 9999-12-31).
$generalFormats = @('General', '0', '0.00', '#,##0.0')
$generalValues = @((1 / 3), (-1 / 3), 123456789012, 12345678901, 0.00001234, 1e-10, 99999999999.5, -0.001)
$moreGeneral = @('General')
$moreGeneralValues = @(1e100, -1e-100, (0.1 + 0.2), (2 / 3), 1234567.891, 9999999999.95, 0.000123456789, 1e21)
$rangeFormats = @('dd/mm/yyyy', 'h:mm:ss')
$rangeValues = @(-1, 2958465, 2958466, 0.5, 45678.99999999, 1e-9, 2958465.99999, 100000)
# Booleans and errors (formulas: strings starting with "=") under number
# and text formats.
$otherFormats = @('General', '0.00', '"x"@')
$otherValues = @($true, $false, '=1/0', '=NA()', '=SQRT(-1)', '=1+"a"', '=xyz()', '=A1 B1')

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Columns('A').ColumnWidth = 50
    $ws.Range('B:I').ColumnWidth = 30

    $out = New-Object System.Collections.Generic.List[string]
    $row = 1
    $sets = @(
        @($formats, $values), @($dateFormats, $dateValues),
        @($generalFormats, $generalValues), @($moreGeneral, $moreGeneralValues),
        @($rangeFormats, $rangeValues), @($otherFormats, $otherValues)
    )
    foreach ($set in $sets) {
        foreach ($code in $set[0]) {
            $ws.Cells.Item($row, 1).Value2 = "'" + $code
            for ($i = 0; $i -lt $set[1].Count; $i++) {
                $cell = $ws.Cells.Item($row, $i + 2)
                $v = $set[1][$i]
                # Through InvokeMember: a plain assignment's COM binder keeps the
                # first value's type and fails on the next one.
                if ($v -is [string] -and $v.StartsWith('=')) { Set-ComInvariant $cell 'Formula' $v }
                elseif ($v -is [bool] -or $v -is [string]) { Set-ComInvariant $cell 'Value2' $v }
                else { Set-ComInvariant $cell 'Value2' ([double]$v) }
                Set-ComInvariant $cell 'NumberFormat' $code
            }
            $row++
        }
    }
    $ws.Range("A1:A$row").HorizontalAlignment = -4131  # xlLeft
    $ws.Range("B1:I$row").HorizontalAlignment = -4152  # xlRight

    for ($r = 1; $r -lt $row; $r++) {
        for ($c = 2; $c -le 9; $c++) {
            $out.Add("$r`t$c`t" + $ws.Cells.Item($r, $c).Text)
        }
    }
    [IO.File]::WriteAllLines((Join-Path $PSScriptRoot 'expected.tsv'), $out, (New-Object Text.UTF8Encoding $false))

    $xl.PrintCommunication = $false
    $ws.PageSetup.Orientation = 2  # xlLandscape
    $ws.PageSetup.Zoom = $false
    $ws.PageSetup.FitToPagesWide = 1
    $ws.PageSetup.FitToPagesTall = $false
    $xl.PrintCommunication = $true

    Save-Workbook $wb $PSScriptRoot
}
