. "$PSScriptRoot\common.ps1"
$x = New-Excel
try {
  $wb = $x.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
  for ($r=1; $r -le 6; $r++) { $ws.Cells.Item($r,1).Value2 = [double](10*$r) }
  $ws.Range('B1').Formula = '=A1+1'; $ws.Range('D1').Formula = '=$A1*2'
  $names = @('Zhang San','Li Si','Wang Wu','Zhao Liu','Sun Qi','Zhou Ba')
  for ($r=1; $r -le 6; $r++) { $ws.Cells.Item($r,8).Value2 = [string]$names[$r-1] }
  $ws.Range('I1').Value2 = [string]'Zhang'; $ws.Range('J1').Value2 = [string]'san.zhang'
  [void]$ws.Range('B1:B6').FillDown()
  [void]$ws.Range('D1:G1').FillRight()
  $ws.Range('L1:L4').Formula = '=A1*10'
  $ff1 = 'ok'; try { [void]$ws.Range('I1:I6').FlashFill() } catch { $ff1 = $_.Exception.Message }
  $ff2 = 'ok'; try { [void]$ws.Range('J1:J6').FlashFill() } catch { $ff2 = $_.Exception.Message }
  $vals = @(); $forms = @()
  for ($r=1; $r -le 6; $r++) { $lv=@(); $lf=@(); for ($c=1; $c -le 12; $c++) { $cell=$ws.Cells.Item($r,$c); $lv += ,$cell.Value2; $lf += $cell.Formula }; $vals += ,$lv; $forms += ,$lf }
  Save-Json ([pscustomobject]@{ values=$vals; formulas=$forms; flash1=$ff1; flash2=$ff2 }) 'excel-fill-keys.json'
  # double-click fill handle equivalent: AutoFill K1 down to last row of adjacent A
  $ws2 = $wb.Worksheets.Add(); for ($r=1; $r -le 20; $r++) { $ws2.Cells.Item($r,1).Value2 = [double](99+$r) }
  "ok"
} finally { Close-Excel $x }
