. "$PSScriptRoot\common.ps1"
$file = $env:PARITY_FILE
$x = New-Excel
try {
  $tmpwb = $x.Workbooks.Add(); $x.Calculation = -4135
  $wb = $x.Workbooks.Open($file, 0, $true)
  $ws = $wb.Worksheets.Item(1)
  $cases = @(Read-Tsv 'formulas.tsv')
  $res = @(); $row = 2
  foreach ($c in $cases) { $cell = $ws.Cells.Item($row,11); $v=$cell.Value2; if ($v -is [int]) { $v=$cell.Text }; $res += [pscustomobject]@{ addr="K$row"; f=$c.f; formula2=$cell.Formula2; cached=$v; cachedText=$cell.Text }; $row++ }
  $wb.Application.CalculateFull()
  $row = 2; foreach ($r in $res) { $cell = $ws.Cells.Item($row,11); $v=$cell.Value2; if ($v -is [int]) { $v=$cell.Text }; $r | Add-Member recalced $v; $r | Add-Member recalcText $cell.Text; $row++ }
  $sp = @(Read-Tsv 'spill.tsv'); $sres=@(); $i=0
  foreach ($c in $sp) { $r0 = 2+12*$i; $cell=$ws.Cells.Item($r0,14); $sres += [pscustomobject]@{ addr="N$r0"; f=$c.f; formula2=$cell.Formula2; formula=$cell.Formula; hasSpill=$cell.HasSpill; text=$cell.Text }; $i++ }
  $meta = [ordered]@{ sheets=@($wb.Worksheets | ForEach-Object { $_.Name }); colK=$ws.Range('K1').ColumnWidth; d2fmt=$ws.Range('D2').NumberFormat; d2text=$ws.Range('D2').Text; e2type=$ws.Range('E2').Value2.GetType().Name; e5=$ws.Range('E5').Value2 }
  Save-Json @{ meta=$meta; scalars=$res; spill=$sres } 'excel-readback-formulas.json'
  $wb.Close($false); "ok"
} finally { $x.Calculation = -4105; Close-Excel $x }
