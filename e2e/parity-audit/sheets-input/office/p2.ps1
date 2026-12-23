$out = [ordered]@{}
$x = New-Object -ComObject Excel.Application
$x.Visible = $false; $x.DisplayAlerts = $false
try {
  $wb = $x.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
  $res = @()
  $r=1
  foreach ($s in @('+1+2','-1+2','+A1','=','@','=+5','1+','++5','--5','5-','abc def')) {
    $c = $ws.Cells.Item($r,3); $err=$null
    try { $c.FormulaLocal = $s } catch { $err = $_.Exception.Message }
    $res += [ordered]@{ input=$s; err=$err; formula=$c.Formula; text=$c.Text; v=$c.Value2 }
    $r++
  }
  $out.extra = $res
  $ws.Range('A1').Value2 = 'x'
  $p = 'C:\Users\Administrator\AppData\Local\Temp\parity\sheets-input\excel-blank.xlsx'
  $wb.SaveAs($p, 51)
  $out.screenPixelsPerInch = 'n/a'
  $out.usableWidth = $x.UsableWidth
  $wb.Close($false)
} finally { $x.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($x) | Out-Null }
$out | ConvertTo-Json -Depth 5 | Out-File -Encoding utf8 'C:\Users\Administrator\AppData\Local\Temp\parity\sheets-input\excel-probe2.json'
