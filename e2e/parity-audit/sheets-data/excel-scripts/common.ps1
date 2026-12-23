$ErrorActionPreference = 'Stop'
$Root = 'C:\Users\Administrator\Desktop\genoffice\e2e\parity-audit'
$CaseDir = Join-Path $Root 'sheets-data\cases'
$Out = Join-Path $Root 'results\sheets-data'
$Tmp = 'C:\Users\Administrator\AppData\Local\Temp\parity\sheets-data'
New-Item -ItemType Directory -Force -Path $Out | Out-Null
function New-Excel { $x = New-Object -ComObject Excel.Application; $x.Visible=$false; $x.DisplayAlerts=$false; $x.ScreenUpdating=$false; return $x }
function Close-Excel($x) { try { foreach($wb in @($x.Workbooks)) { $wb.Close($false) } } catch {}; $x.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($x) | Out-Null; [GC]::Collect(); [GC]::WaitForPendingFinalizers() }
function CellOut($c) {
  $v = $c.Value2
  $o = [ordered]@{}
  if ($v -is [int]) { $o.err = $c.Text; $o.v = $c.Text }
  elseif ($v -is [double]) { $o.v = $v }
  elseif ($v -is [bool]) { $o.v = $v }
  elseif ($null -eq $v) { $o.v = $null }
  else { $o.v = [string]$v }
  $o.text = $c.Text
  $o.fmt = $c.NumberFormat
  return $o
}
function Seed($ws) {
  $hd=@('Name','Qty','Price','Date','Mixed','Cat','Score','Grade'); for($j=0;$j -lt 8;$j++){ $ws.Cells.Item(1,$j+1).Value2=[string]$hd[$j] }
  $names = @('Apple','banana','Cherry','apple','Date','苹果','香蕉','橙子',$null,'Egg')
  $qty = @(10,20,30,40,50,60,70,80,$null,100)
  $price = @(1.5,2.25,3,-4,0,2.5,-2.5,0.1,0.2,1234.5678)
  $dates = @(45306,45338,45367,45398,45428,45459,45489,45520,45551,45581)
  $cat = @('x','y','x','z','y','x','x*','?y','x','y')
  for ($i=0; $i -lt 10; $i++) {
    $r = $i + 2
    if ($null -ne $names[$i]) { $ws.Cells.Item($r,1).Value2 = [string]$names[$i] }
    if ($null -ne $qty[$i]) { $ws.Cells.Item($r,2).Value2 = [double]$qty[$i] }
    $ws.Cells.Item($r,3).Value2 = [double]$price[$i]
    $ws.Cells.Item($r,4).Value2 = [double]$dates[$i]
    $ws.Cells.Item($r,4).NumberFormat = 'yyyy-mm-dd'
    $ws.Cells.Item($r,6).NumberFormat = '@'
    $ws.Cells.Item($r,6).Value2 = [string]$cat[$i]
  }
  foreach ($p in @(@(2,'1'),@(4,'abc'),@(8,' 3 '),@(9,'1e3'),@(10,'2024-01-01'),@(11,'ABC'))) { $c=$ws.Cells.Item($p[0],5); $c.NumberFormat='@'; $c.Value2=[string]$p[1] }
  $ws.Cells.Item(3,5).Value2 = [double]2
  $ws.Cells.Item(5,5).Value2 = $true
  $ws.Cells.Item(6,5).Value2 = $false
  $g = @(0,50,100,200,500); $h=@('F','D','C','B','A')
  for ($i=0; $i -lt 5; $i++) { $ws.Cells.Item($i+2,7).Value2=[double]$g[$i]; $ws.Cells.Item($i+2,8).Value2=[string]$h[$i] }
}
function Read-Tsv($name) { Get-Content -Encoding UTF8 (Join-Path $CaseDir $name) | Where-Object { $_.Trim() -ne '' } | ForEach-Object { $p = $_ -split "`t"; [pscustomobject]@{ cat=$p[0]; f=$p[1]; flag=$(if($p.Count -gt 2){$p[2]}else{''}) } } }
function Save-Json($obj, $name) { $json = $obj | ConvertTo-Json -Depth 8; [IO.File]::WriteAllText((Join-Path $Out $name), $json, (New-Object Text.UTF8Encoding($false))) }
