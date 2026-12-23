. "$PSScriptRoot\common.ps1"
$x = New-Excel
try {
  $wb = $x.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
  Seed $ws
  $ws.Range('K:K').ColumnWidth = 60
  $ws.Range('N:S').ColumnWidth = 30
  $cases = @(Read-Tsv 'formulas.tsv')
  $row = 2
  foreach ($c in $cases) { try { $ws.Cells.Item($row,11).Formula2 = $c.f } catch { $ws.Cells.Item($row,11).Value2 = "SETERR" }; $row++ }
  $spill = @(Read-Tsv 'spill.tsv')
  $i = 0
  foreach ($c in $spill) { $r = 2 + 12*$i; if ($c.flag -eq 'BLOCK') { $ws.Cells.Item($r+1,14).Value2 = 'X' }; try { $ws.Cells.Item($r,14).Formula2 = $c.f } catch { $ws.Cells.Item($r,14).Value2 = 'SETERR' }; $i++ }
  $x.CalculateFull()
  $res = @()
  $row = 2
  foreach ($c in $cases) { $cell = $ws.Cells.Item($row,11); $o = CellOut $cell; $o.addr = "K$row"; $o.f = $c.f; $o.cat = $c.cat; $o.formula = $cell.Formula2; $res += [pscustomobject]$o; $row++ }
  $sres = @(); $i = 0
  foreach ($c in $spill) {
    $r = 2 + 12*$i
    $grid = @()
    for ($rr=0; $rr -lt 11; $rr++) { $line=@(); for ($cc=0; $cc -lt 6; $cc++) { $cell=$ws.Cells.Item($r+$rr,14+$cc); $v=$cell.Value2; if ($v -is [int]) { $line += $cell.Text } elseif ($null -eq $v) { $line += $null } else { $line += $v } }; $grid += ,$line }
    $sres += [pscustomobject]@{ addr="N$r"; f=$c.f; flag=$c.flag; grid=$grid; text=$ws.Cells.Item($r,14).Text }
    $i++
  }
  Save-Json $res 'excel-formulas.json'
  Save-Json $sres 'excel-spill.json'
  $wb.SaveAs("$Tmp\excel-formulas.xlsx", 51)
  "ok $($res.Count) $($sres.Count)"
} finally { Close-Excel $x }
