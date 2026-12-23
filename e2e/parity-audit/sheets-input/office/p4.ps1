$x = New-Object -ComObject Excel.Application
$x.Visible = $false; $x.DisplayAlerts = $false
$res = @()
try {
  $wb = $x.Workbooks.Open('C:\Users\Administrator\AppData\Local\Temp\parity\sheets-input\mifolio-typed.xlsx', 0, $true)
  $ws = $wb.Worksheets.Item(1)
  foreach ($a in @('A1','A2','A3','A4','A5','A6','A7','A8','A9','A10','A11','A12','B1')) {
    $c = $ws.Range($a); $v = $c.Value2
    $res += [ordered]@{ cell=$a; value2=$v; type= if ($null -eq $v) {'null'} else {$v.GetType().Name}; text=$c.Text; nf=$c.NumberFormat; wrap=$c.WrapText; rowH=$c.RowHeight; isTrue=$ws.Evaluate("ISLOGICAL($a)"); isNA=$ws.Evaluate("ISNA($a)") }
  }
  $res += [ordered]@{ font=$ws.Range('A1').Font.Name; size=$ws.Range('A1').Font.Size; colW=$ws.Columns.Item(1).ColumnWidth; stdH=$ws.StandardHeight }
  $wb.Close($false)
} finally { $x.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($x) | Out-Null }
$res | ConvertTo-Json -Depth 4 | Out-File -Encoding utf8 'C:\Users\Administrator\AppData\Local\Temp\parity\sheets-input\excel-reopen.json'
