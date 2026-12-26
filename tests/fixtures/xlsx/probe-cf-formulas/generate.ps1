# probe-cf-formulas: conditional formatting by formula and by date, as
# Excel prints it (the Normal font Calibri 11).
# Sheet "Regras", a table in A1:F13 (item, status, value, date, quantity,
# note) with rules by formula:
#   A2:F13 the whole row when the status is "Atrasado" ($B2), fill and
#   font colour; C2:C13 above the column's average, bold blue; A2:A13 an
#   item that repeats (COUNTIF), italic on yellow; E2:E13 greater than
#   the row's value / 10 (cellIs with a formula), green, and greater than
#   the defined name Limite (K2), bold; F2:F13 notes containing "ab"
#   (SEARCH), green; H2:H13 even rows (MOD(ROW(),2)), grey; I2:I13
#   greater than Dados!A1 (another sheet: an Excel 2010 rule), orange.
# Sheet "Períodos": the same dates (today's offsets in column A) under
# each of the ten time periods, one per column.
# Sheet "Conferência": formulas as text (A) and the same formulas (B),
# for the evaluator to match Excel's results (the last ones as array
# formulas, as rules work theirs out); B1 is NOW().
#
# Checks the formula evaluator (xlsx::formula) and the rules that use it.

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

Use-Excel {
    param($xl)
    $wb = $xl.Workbooks.Add()
    $normal = $wb.Styles.Item('Normal').Font
    Set-ComInvariant $normal 'Name' 'Calibri'
    Set-ComInvariant $normal 'Size' ([double]11)
    while ($wb.Worksheets.Count -lt 5) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    $missing = [Type]::Missing
    $today = (Get-Date).Date
    $scratch = $wb.Worksheets.Item(5)

    # FormatConditions.Add reads formulas in the interface's language: a
    # scratch cell turns the English text into it.
    function Get-LocalFormula([string]$Formula) {
        $cell = $scratch.Range('A1')
        Set-ComInvariant $cell 'Formula' $Formula
        $local = $cell.FormulaLocal
        [void]$cell.Clear()
        $local
    }
    # A rule by formula; relative references count from the range's first
    # cell, which is made the active one.
    function Add-Expression($ws, [string]$Range, [string]$Formula) {
        $ws.Activate()
        [void]$ws.Range($Range).Cells(1, 1).Select()
        $ws.Range($Range).FormatConditions.Add(2, $missing, (Get-LocalFormula $Formula))
    }

    $ws = $wb.Worksheets.Item(1)
    $ws.Name = 'Regras'
    $dados = $wb.Worksheets.Item(4)
    $dados.Name = 'Dados'
    $dados.Range('A1').Value2 = [double]5
    $ws.Range('A1:F1').Value2 = @('Item', 'Status', 'Valor', 'Data', 'Qtd', 'Obs')
    $items = 'Caneta', 'Lápis', 'Caderno', 'Borracha', 'Caneta', 'Régua', 'Mochila', 'Estojo', 'Cola', 'Tesoura', 'Lápis', 'Agenda'
    $status = 'Pago', 'Pendente', 'Atrasado', 'Pago', 'Pendente', 'Atrasado', 'Pago', 'Pago', 'Pendente', 'Atrasado', 'Pago', 'Pendente'
    $values = 12, 45, 80, 5, 33, 120, 60, 25, 8, 95, 15, 50
    $offsets = -40, -35, -10, -7, -3, -1, 0, 1, 3, 8, 35, 40
    $qty = 2, 5, 7, 1, 3, 9, 4, 6, 8, 3, 10, 7
    $notes = 'abc', 'xyz', 'Abacaxi', '', 'bola', 'cabana', 'nada', 'AB', 'ok', 'zabumba', 'x', 'fim'
    for ($k = 0; $k -lt 12; $k++) {
        $r = $k + 2
        $ws.Cells($r, 1).Value2 = $items[$k]
        $ws.Cells($r, 2).Value2 = $status[$k]
        $ws.Cells($r, 3).Value2 = [double]$values[$k]
        $ws.Cells($r, 4).Value2 = [double]$today.AddDays($offsets[$k]).ToOADate()
        $ws.Cells($r, 5).Value2 = [double]$qty[$k]
        if ($notes[$k] -ne '') { $ws.Cells($r, 6).Value2 = $notes[$k] }
        $ws.Cells($r, 8).Value2 = "linha $r"
        $ws.Cells($r, 9).Value2 = [double]$qty[$k]
    }
    Set-ComInvariant $ws.Range('D2:D13') 'NumberFormat' 'dd/mm/yyyy'
    $ws.Range('H1').Value2 = 'Zebra'
    $ws.Range('I1').Value2 = '>Dados'
    $ws.Range('K1').Value2 = 'Limite'
    $ws.Range('K2').Value2 = [double]8
    [void]$wb.Names.Add('Limite', '=Regras!$K$2')
    $ws.Columns('A:K').ColumnWidth = 10

    $fc = Add-Expression $ws 'A2:F13' '=$B2="Atrasado"'
    $fc.Interior.Color = 0xCEC7FF
    $fc.Font.Color = 0x06009C
    $fc = Add-Expression $ws 'C2:C13' '=C2>AVERAGE($C$2:$C$13)'
    $fc.Font.Bold = $true
    $fc.Font.Color = 0xC07000
    $fc = Add-Expression $ws 'A2:A13' '=COUNTIF($A$2:$A$13,A2)>1'
    $fc.Font.Italic = $true
    $fc.Interior.Color = 0x9CEBFF
    $ws.Activate()
    [void]$ws.Range('E2').Select()
    $fc = $ws.Range('E2:E13').FormatConditions.Add(1, 5, (Get-LocalFormula '=$C2/10'))
    $fc.Interior.Color = 0xCEEFC6
    $fc = Add-Expression $ws 'E2:E13' '=E2>Limite'
    $fc.Font.Bold = $true
    $fc = Add-Expression $ws 'F2:F13' '=ISNUMBER(SEARCH("ab",F2))'
    $fc.Interior.Color = 0xCEEFC6
    $fc = Add-Expression $ws 'H2:H13' '=MOD(ROW(),2)=0'
    $fc.Interior.Color = 0xD9D9D9
    $fc = Add-Expression $ws 'I2:I13' '=I2>Dados!$A$1'
    $fc.Interior.Color = 0x66B2FF

    $per = $wb.Worksheets.Item(2)
    $per.Name = 'Períodos'
    $names = 'hoje', 'ontem', 'amanhã', '7 dias', 'semana', 'sem. passada', 'próx. semana', 'mês', 'mês passado', 'próx. mês'
    # xlToday, xlYesterday, xlTomorrow, xlLast7Days, xlThisWeek, xlLastWeek,
    # xlNextWeek, xlThisMonth, xlLastMonth, xlNextMonth.
    $periods = 0, 1, 6, 2, 3, 4, 7, 9, 5, 8
    $days = -45, -35, -14, -8, -7, -6, -3, -1, 0, 1, 2, 6, 7, 13, 14, 35, 45
    $per.Range('A1').Value2 = 'dias'
    for ($k = 0; $k -lt $days.Count; $k++) {
        $per.Cells($k + 2, 1).Value2 = [double]$days[$k]
        for ($c = 2; $c -le 11; $c++) { $per.Cells($k + 2, $c).Value2 = [double]$today.AddDays($days[$k]).ToOADate() }
    }
    $last = $days.Count + 1
    for ($c = 2; $c -le 11; $c++) {
        $per.Cells(1, $c).Value2 = $names[$c - 2]
        $rng = $per.Range($per.Cells(2, $c), $per.Cells($last, $c))
        Set-ComInvariant $rng 'NumberFormat' 'dd/mm'
        $fc = $rng.FormatConditions.Add(11, $missing, $missing, $missing, $missing, $missing, $periods[$c - 2])
        $fc.Interior.Color = 0x9CEBFF
    }
    $per.Columns('A').ColumnWidth = 5
    $per.Range('B:K').ColumnWidth = 7.5
    $per.PageSetup.Orientation = 2   # xlLandscape

    $chk = $wb.Worksheets.Item(3)
    $chk.Name = 'Conferência'
    $chk.Range('A1').Value2 = 'NOW()'
    Set-ComInvariant $chk.Range('B1') 'Formula' '=NOW()'
    Set-ComInvariant $chk.Range('B1') 'NumberFormat' 'dd/mm/yyyy hh:mm'
    $formulas = @(
        'MOD(ROW(),2)',
        'COLUMN()',
        'Regras!$C$2>AVERAGE(Regras!$C$2:$C$13)',
        'COUNTIF(Regras!$B$2:$B$13,"Pago")',
        'COUNTIF(Regras!$C$2:$C$13,">=50")',
        'COUNTIF(Regras!$A$2:$A$13,"*a*")',
        'COUNTIF(Regras!$F$2:$F$13,"")',
        'SUMIF(Regras!$B$2:$B$13,"Pago",Regras!$C$2:$C$13)',
        'COUNTIFS(Regras!$B$2:$B$13,"<>Pago",Regras!$E$2:$E$13,">3")',
        'AVERAGEIF(Regras!$B$2:$B$13,"Pago",Regras!$C$2:$C$13)',
        'SUMPRODUCT((Regras!$B$2:$B$13="Atrasado")*Regras!$C$2:$C$13)',
        'SUMPRODUCT(--(Regras!$A$2:$A$13=Regras!$A$6))',
        'AND(Regras!$E$2>=3,Regras!$E$2<=7)',
        'OR(Regras!$B$3="Pago",ISBLANK(Regras!$G$2))',
        'XOR(TRUE,FALSE,TRUE)',
        'ISNUMBER(SEARCH("ab",Regras!$F$2))',
        'LEFT(Regras!$A$2,3)&"-"&RIGHT(Regras!$A$2,2)',
        'LEN(Regras!$F$4)',
        'MID(Regras!$F$2,2,3)',
        'UPPER(Regras!$B$2)&LOWER("XY")',
        'PROPER("joão da silva")',
        'TRIM("  a   b ")',
        'SUBSTITUTE("a-b-c","-","+")',
        'SUBSTITUTE("a-b-c","-","+",2)',
        'REPT("ab",3)',
        'FIND("b","abcb",3)',
        'SEARCH("?c","abcb")',
        'EXACT("a","A")',
        '"abc"="ABC"',
        'CONCATENATE("x",1.5,TRUE)',
        'VALUE("12,5")',
        '1.5&""',
        '1/3&""',
        'ROUND(2.345,2)',
        'ROUNDUP(-2.341,1)',
        'ROUNDDOWN(2.349,2)',
        'ROUND(1234.5,-2)',
        'INT(-2.5)',
        'MOD(-7,3)',
        'ABS(-3)+SIGN(-2)',
        'CEILING(7,3)+FLOOR(7,3)',
        '2^10/4-3*2',
        '-2^2',
        '0.1+0.2=0.3',
        '"a"<"B"',
        '1<"a"',
        'TRUE>"z"',
        'Regras!$G$2=""',
        'Regras!$G$2=0',
        '"5"+1',
        '"x"+1',
        '1/0',
        'MAX(Regras!$C$2:$C$13)-MIN(Regras!$C$2:$C$13)',
        'LARGE(Regras!$C$2:$C$13,2)',
        'SMALL(Regras!$C$2:$C$13,3)',
        'MEDIAN(Regras!$C$2:$C$13)',
        'RANK(Regras!$C$5,Regras!$C$2:$C$13)',
        'COUNT(Regras!$A$1:$F$13)',
        'COUNTA(Regras!$A$1:$F$1)',
        'COUNTBLANK(Regras!$F$2:$G$5)',
        'SUM(Regras!$C:$C)',
        'SUM({1,2;3,4})',
        'ROWS(Regras!$A$2:$C$13)*COLUMNS(Regras!$A$2:$C$13)',
        'MATCH("Pendente",Regras!$B$2:$B$13,0)',
        'MATCH(2.5,{1,2,3,4},1)',
        'INDEX(Regras!$A$2:$C$13,3,2)',
        'VLOOKUP(Regras!$A$5,Regras!$A$2:$C$13,3,FALSE)',
        'IFERROR(1/0,"erro")',
        'IF(Regras!$C$2>50,"alto","baixo")',
        'IFS(Regras!$C$2>100,"a",Regras!$C$2>10,"b",TRUE,"c")',
        'ISERROR(1/0)',
        'ISNA(MATCH("zz",Regras!$B$2:$B$13,0))',
        'NOT(ISTEXT(Regras!$C$2))',
        'ISEVEN(4)+ISODD(4)',
        'N(TRUE)+N("x")',
        'TODAY()-Regras!$D$2',
        'WEEKDAY(DATE(2025,12,31))',
        'WEEKDAY(DATE(2025,12,31),2)',
        'YEAR(TODAY())*100+MONTH(TODAY())',
        'DAY(EOMONTH(DATE(2024,1,15),1))',
        'EDATE(DATE(2024,1,31),1)',
        'DATE(2025,14,0)',
        'HOUR(0.75)+MINUTE(0.7513)',
        'Limite*2',
        'Dados!$A$1+1'
    )
    # Rules work their formulas out as arrays: these go in as array formulas.
    $arrays = @(
        'AND(Regras!$C$2:$C$4>0)',
        'SUM((Regras!$B$2:$B$13="Pago")*Regras!$E$2:$E$13)',
        'MAX(IF(Regras!$B$2:$B$13="Pendente",Regras!$C$2:$C$13))',
        'OR(Regras!$A$2:$A$13="Cola")'
    )
    $n = $formulas.Count
    for ($k = 0; $k -lt $n + $arrays.Count; $k++) {
        $f = if ($k -lt $n) { $formulas[$k] } else { $arrays[$k - $n] }
        $chk.Cells($k + 2, 1).NumberFormat = '@'
        $chk.Cells($k + 2, 1).Value2 = $f
        $property = if ($k -lt $n) { 'Formula' } else { 'FormulaArray' }
        Set-ComInvariant $chk.Cells($k + 2, 2) $property ('=' + $f)
    }
    $chk.Columns('A').ColumnWidth = 62
    $chk.Columns('B').ColumnWidth = 18

    $xl.DisplayAlerts = $false
    $scratch.Delete()
    $ws.Activate()
    [void]$ws.Range('A1').Select()
    Save-Workbook $wb $PSScriptRoot
}
