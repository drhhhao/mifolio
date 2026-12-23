$out = [ordered]@{}
$x = New-Object -ComObject Excel.Application
$x.Visible = $false; $x.DisplayAlerts = $false
try {
  $wb = $x.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
  $res = @(); $col = 1
  foreach ($s in @('2026/12/25','$1,234,567.89','1234567.891','9:05','2024/3/5 14:30','12345678%','¥1234567','2026/12/25 23:59:59')) {
    $c = $ws.Cells.Item(2,$col); $w0 = $ws.Columns.Item($col).ColumnWidth
    $c.FormulaLocal = $s
    $res += [ordered]@{ input=$s; widthBefore=$w0; widthAfter=$ws.Columns.Item($col).ColumnWidth; text=$c.Text; nf=$c.NumberFormat; v=$c.Value2 }
    $col++
  }
  $out.autoWiden = $res
  $c = $ws.Range('K5'); $c.FormulaLocal = 'TRUE'; $out.boolAlign = $c.HorizontalAlignment
  $c = $ws.Range('K6'); $c.FormulaLocal = '=1/0'; $out.errAlign = $c.HorizontalAlignment
  $wb.Close($false)
} finally { $x.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($x) | Out-Null }
$out | ConvertTo-Json -Depth 5 | Out-File -Encoding utf8 'C:\Users\Administrator\AppData\Local\Temp\parity\sheets-input\excel-probe3.json'
