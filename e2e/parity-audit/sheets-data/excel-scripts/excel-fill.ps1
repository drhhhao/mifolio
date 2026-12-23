. "$PSScriptRoot\common.ps1"
$x = New-Excel
function SetSrc($cell, $s) {
  if ($s.fmt) { $cell.NumberFormat = [string]$s.fmt }
  if ($null -ne $s.n) { $cell.Value2 = [double]$s.n }
  elseif ($null -ne $s.s) { $cell.Value2 = [string]$s.s }
  elseif ($null -ne $s.b) { $cell.Value2 = [bool]$s.b }
  elseif ($null -ne $s.f) { $cell.Formula = [string]$s.f }
}
try {
  $wb = $x.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
  for ($r=1; $r -le 20; $r++) { $ws.Cells.Item($r,1).Value2 = [double](99+$r) }
  for ($c=2; $c -le 12; $c++) { $ws.Cells.Item(1,$c+10).Value2 = [double]0 }
  $cases = Get-Content -Raw -Encoding UTF8 (Join-Path $CaseDir 'fill.json') | ConvertFrom-Json
  $idx = 0; $rowR = 200
  $res = @()
  foreach ($k in $cases) {
    $n = @($k.src).Count
    $dir = if ($k.dir) { $k.dir } else { 'down' }
    if ($dir -eq 'right') { $src = $ws.Range($ws.Cells.Item($rowR,3), $ws.Cells.Item($rowR,2+$n)); $dst = $ws.Range($ws.Cells.Item($rowR,3), $ws.Cells.Item($rowR,10)); for($i=0;$i -lt $n;$i++){ SetSrc $ws.Cells.Item($rowR,3+$i) $k.src[$i] }; $rowR++ }
    else {
      $band = [math]::Floor($idx / 20); $col = 3 + ($idx % 20); $base = 40 * $band; $idx++
      if ($dir -eq 'down') { $src = $ws.Range($ws.Cells.Item($base+1,$col), $ws.Cells.Item($base+$n,$col)); $dst = $ws.Range($ws.Cells.Item($base+1,$col), $ws.Cells.Item($base+8,$col)); for($i=0;$i -lt $n;$i++){ SetSrc $ws.Cells.Item($base+1+$i,$col) $k.src[$i] } }
      else { $src = $ws.Range($ws.Cells.Item($base+21-$n,$col), $ws.Cells.Item($base+20,$col)); $dst = $ws.Range($ws.Cells.Item($base+13,$col), $ws.Cells.Item($base+20,$col)); for($i=0;$i -lt $n;$i++){ SetSrc $ws.Cells.Item($base+21-$n+$i,$col) $k.src[$i] } }
    }
    $ok = $true; $err = $null
    try { [void]$src.AutoFill($dst, [int]$k.xl) } catch { $ok = $false; $err = $_.Exception.Message }
    $vals=@(); $texts=@(); $forms=@()
    foreach ($cell in $dst.Cells) { $v=$cell.Value2; if ($v -is [int]) { $v = $cell.Text }; $vals += ,$v; $texts += $cell.Text; $forms += $cell.Formula }
    $res += [pscustomobject]@{ id=$k.id; dir=$dir; xl=$k.xl; ok=$ok; err=$err; values=$vals; texts=$texts; formulas=$forms; dest=$dst.Address(0,0) }
  }
  Save-Json $res 'excel-fill.json'
  # built-in custom lists (for reference)
  $lists = @(); for ($i=1; $i -le $x.CustomListCount; $i++) { $lists += ,(@($x.GetCustomListContents($i)) -join ',') }
  Save-Json $lists 'excel-custom-lists.json'
  "ok $($res.Count)"
} finally { Close-Excel $x }
