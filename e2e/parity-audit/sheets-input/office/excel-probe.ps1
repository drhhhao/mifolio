$ErrorActionPreference = 'Continue'
$out = [ordered]@{}
$x = New-Object -ComObject Excel.Application
$x.Visible = $false
$x.DisplayAlerts = $false
try {
  $out.version = $x.Version
  $out.uiLanguage = $x.LanguageSettings.LanguageID(2)
  $out.installLanguage = $x.LanguageSettings.LanguageID(1)
  $out.standardFont = $x.StandardFont
  $out.standardFontSize = $x.StandardFontSize
  $out.moveAfterReturn = $x.MoveAfterReturn
  $out.moveAfterReturnDirection = $x.MoveAfterReturnDirection
  $out.enableAutoComplete = $x.EnableAutoComplete
  $out.calculation = $x.Calculation
  $out.extendList = $x.ExtendList
  $out.autoPercentEntry = $x.AutoPercentEntry
  $out.fixedDecimal = $x.FixedDecimal
  $out.editDirectlyInCell = $x.EditDirectlyInCell
  $out.decimalSeparator = $x.International(3)
  $out.dateOrder = $x.International(32)
  $out.dateSeparator = $x.International(17)
  $out.currency = $x.International(1)

  $wb = $x.Workbooks.Add()
  $ws = $wb.Worksheets.Item(1)
  $out.sheetCount = $wb.Worksheets.Count
  $out.sheetName = $ws.Name
  $out.standardWidth = $ws.StandardWidth
  $out.colWidthChars = $ws.Columns.Item(1).ColumnWidth
  $out.colWidthPoints = $ws.Columns.Item(1).Width
  $out.standardHeight = $ws.StandardHeight
  $out.rowHeightPoints = $ws.Rows.Item(1).Height
  $out.rowsCount = $ws.Rows.Count
  $out.colsCount = $ws.Columns.Count

  # ---- data type recognition (FormulaLocal ~= typing in the user's locale)
  $inputs = @('1/2','1-2','2024/3/5','3/5/2024','12:30','1:2:3 PM','10%','$1,234.5','¥100','￥100','1e3','1 1/2','0 1/2','(100)','00123',"'00123",'TRUE','true','=1/0','123456789012345678','1.23456789012345678','-','+5','-5','=A','１２３','2024年3月5日','3月5日','2024-3-5','5-Mar','Mar-24','1,234','1.5.6','12:30:45','24:00','25:00','2024/2/30','.5','5.','1E+400','  42  ','12 %','$-5','-$5','1/2/3','100%%','3:','TRUE ','#N/A','=SUM(1,2)','1.0','0.1+0.2')
  $types = @()
  $r = 1
  foreach ($s in $inputs) {
    $c = $ws.Cells.Item($r, 1)
    $c.ColumnWidth = 20
    $err = $null
    try { $c.FormulaLocal = $s } catch { $err = $_.Exception.Message }
    $v2 = $c.Value2
    $vt = if ($null -eq $v2) { 'null' } else { $v2.GetType().Name }
    $types += [ordered]@{ input = $s; err = $err; value2 = $v2; value2Type = $vt; text = $c.Text; numberFormat = $c.NumberFormat; numberFormatLocal = $c.NumberFormatLocal; formula = $c.Formula; hasFormula = $c.HasFormula; prefix = $c.PrefixCharacter; hAlign = $c.HorizontalAlignment }
    $r++
  }
  $out.types = $types

  # numbers in a narrow (default-width) column: does Excel widen or show ####?
  $ws2 = $wb.Worksheets.Add()
  $narrow = @()
  $vals = @('123456789012','1234567890123','12345678901234567890','0.123456789012','=1/3','2024/3/5','12345.678','99999999999')
  $col = 1
  foreach ($s in $vals) {
    $c = $ws2.Cells.Item(1, $col)
    $before = $ws2.Columns.Item($col).ColumnWidth
    $c.FormulaLocal = $s
    $narrow += [ordered]@{ input = $s; widthBefore = $before; widthAfter = $ws2.Columns.Item($col).ColumnWidth; text = $c.Text; nf = $c.NumberFormat }
    $col++
  }
  $out.narrow = $narrow
  # same, with date formatted cell narrowed
  $c = $ws2.Cells.Item(3, 1); $c.FormulaLocal = '2024/12/25'; $ws2.Columns.Item(1).ColumnWidth = 4
  $out.narrowDateText = $ws2.Cells.Item(3,1).Text
  $c = $ws2.Cells.Item(3, 2); $c.FormulaLocal = '123456'; $ws2.Columns.Item(2).ColumnWidth = 3
  $out.narrowNumberText = $ws2.Cells.Item(3,2).Text
  $c = $ws2.Cells.Item(3, 3); $c.FormulaLocal = '0.123456789'; $ws2.Columns.Item(3).ColumnWidth = 5
  $out.narrowDecimalText = $ws2.Cells.Item(3,3).Text

  # wrap text auto row height
  $c = $ws2.Cells.Item(10, 10)
  $h0 = $ws2.Rows.Item(10).Height
  $c.WrapText = $true
  $c.Value2 = 'line one is long enough to wrap around several times in a narrow column'
  $out.wrapRowHeightBefore = $h0
  $out.wrapRowHeightAfter = $ws2.Rows.Item(10).Height
  $c2 = $ws2.Cells.Item(12, 10)
  $c2.Value2 = "a`nb`nc"
  $out.altEnterNoWrapFlag = $c2.WrapText
  $out.altEnterRowHeight = $ws2.Rows.Item(12).Height
  # autofit column
  $ws2.Cells.Item(15, 12).Value2 = 'a fairly long piece of text here'
  $ws2.Columns.Item(12).AutoFit() | Out-Null
  $out.autofitWidth = $ws2.Columns.Item(12).ColumnWidth

  # ---- navigation on a crafted block
  $ws3 = $wb.Worksheets.Add()
  # A1:C3 data, E1 data, A6 data, gap
  foreach ($rc in @(@(1,1),@(1,2),@(1,3),@(2,1),@(2,2),@(2,3),@(3,1),@(3,2),@(3,3),@(1,5),@(6,1),@(7,1),@(10,1))) { $ws3.Cells.Item($rc[0],$rc[1]).Value2 = 1 }
  $ws3.Cells.Item(3,2).Formula = '=""'
  $ws3.Cells.Item(20,8).Interior.Color = 255  # formatting only -> last cell
  $nav = [ordered]@{}
  $nav.A1_down = $ws3.Range('A1').End(-4121).Address(0,0)
  $nav.A3_down = $ws3.Range('A3').End(-4121).Address(0,0)
  $nav.A4_down = $ws3.Range('A4').End(-4121).Address(0,0)
  $nav.A7_down = $ws3.Range('A7').End(-4121).Address(0,0)
  $nav.A10_down = $ws3.Range('A10').End(-4121).Address(0,0)
  $nav.A1_right = $ws3.Range('A1').End(-4161).Address(0,0)
  $nav.C1_right = $ws3.Range('C1').End(-4161).Address(0,0)
  $nav.E1_right = $ws3.Range('E1').End(-4161).Address(0,0)
  $nav.B5_up = $ws3.Range('B5').End(-4162).Address(0,0)
  $nav.D1_left = $ws3.Range('D1').End(-4159).Address(0,0)
  $nav.B1_down_emptyStringFormula = $ws3.Range('B1').End(-4121).Address(0,0)
  $nav.lastCell = $ws3.Cells.SpecialCells(11).Address(0,0)
  $nav.currentRegion_B2 = $ws3.Range('B2').CurrentRegion.Address(0,0)
  $nav.currentRegion_A7 = $ws3.Range('A7').CurrentRegion.Address(0,0)
  $nav.usedRange = $ws3.UsedRange.Address(0,0)
  $out.nav = $nav

  # ---- fill / ctrl+enter equivalents
  $ws4 = $wb.Worksheets.Add()
  $ws4.Range('A1').Value2 = 5; $ws4.Range('A1').Font.Bold = $true; $ws4.Range('A1').NumberFormat = '0.00'
  $ws4.Range('B1').Formula = '=A1*2'
  $ws4.Range('A1:B3').FillDown() | Out-Null
  $out.fillDown = [ordered]@{ A3 = $ws4.Range('A3').Value2; A3bold = $ws4.Range('A3').Font.Bold; A3nf = $ws4.Range('A3').NumberFormat; B3f = $ws4.Range('B3').Formula }
  $ws4.Range('D1').Formula = '=A1'
  $ws4.Range('D1:F1').FillRight() | Out-Null
  $out.fillRight = [ordered]@{ F1f = $ws4.Range('F1').Formula }
  $ws4.Range('H1:I3').Formula = '=ROW()'
  $out.ctrlEnterFormula = [ordered]@{ I3 = $ws4.Range('I3').Formula; I3v = $ws4.Range('I3').Value2 }
  # F4 cycle via ConvertFormula
  $f4 = @()
  $f4 += $x.ConvertFormula('=A1', 1, 1, 1)
  $f4 += $x.ConvertFormula('=A1', 1, 1, 2)
  $f4 += $x.ConvertFormula('=A1', 1, 1, 3)
  $f4 += $x.ConvertFormula('=A1', 1, 1, 4)
  $out.convertFormula_abs_absRow_absCol_rel = $f4

  # Delete keeps formatting (ClearContents)
  $ws4.Range('K1').Value2 = 7; $ws4.Range('K1').Font.Bold = $true; $ws4.Range('K1').NumberFormat = '0.0%'
  $ws4.Range('K1').ClearContents() | Out-Null
  $ws4.Range('K1').Value2 = 0.5
  $out.deleteKeepsFormat = [ordered]@{ bold = $ws4.Range('K1').Font.Bold; nf = $ws4.Range('K1').NumberFormat; text = $ws4.Range('K1').Text }

  # date then number into same cell: format stays date?
  $ws4.Range('M1').FormulaLocal = '2024/3/5'
  $ws4.Range('M1').FormulaLocal = '45'
  $out.numberIntoDateCell = [ordered]@{ text = $ws4.Range('M1').Text; nf = $ws4.Range('M1').NumberFormat }
  $ws4.Range('M2').FormulaLocal = '10%'
  $ws4.Range('M2').FormulaLocal = '3'
  $out.numberIntoPercentCell = [ordered]@{ text = $ws4.Range('M2').Text; nf = $ws4.Range('M2').NumberFormat; v = $ws4.Range('M2').Value2 }
  $ws4.Range('M3').FormulaLocal = '$5'
  $ws4.Range('M3').FormulaLocal = 'abc'
  $ws4.Range('M3').FormulaLocal = '7'
  $out.numberIntoCurrencyCell = [ordered]@{ text = $ws4.Range('M3').Text; nf = $ws4.Range('M3').NumberFormat }

  # hidden rows/cols autofit etc
  $out.formatShortcutFormats = 'doc-based'
  $wb.Close($false)
}
finally {
  $x.Quit()
  [Runtime.InteropServices.Marshal]::ReleaseComObject($x) | Out-Null
}
$out | ConvertTo-Json -Depth 6 | Out-File -Encoding utf8 'C:\Users\Administrator\AppData\Local\Temp\parity\sheets-input\excel-probe.json'
