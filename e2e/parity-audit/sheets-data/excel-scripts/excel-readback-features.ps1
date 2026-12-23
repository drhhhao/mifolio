. "$PSScriptRoot\common.ps1"
$file = $env:PARITY_FILE; $outName = $env:PARITY_OUT
$x = New-Excel
try {
  $wb = $x.Workbooks.Open($file, 0, $true)
  $ws = $wb.Worksheets.Item(1)
  $o = [ordered]@{ file=$file; sheets=@($wb.Worksheets | ForEach-Object { $_.Name }) }
  $cells = [ordered]@{}
  foreach ($a in 'A1','B2','C2','C3','D2','F1','F2','F3','G2','G3','G4','G5','G6','G7','G8','G10','G11','G12','G13','G14','I1','A17') { $c=$ws.Range($a); $v=$c.Value2; if ($v -is [int]) { $v=$c.Text }; $cells[$a] = [ordered]@{ formula=$c.Formula2; v=$v; text=$c.Text; fmt=$c.NumberFormat; bold=$c.Font.Bold; fill=$c.Interior.Color } }
  $o.cells = $cells
  $o.merges = @(); foreach ($a in 'I1','A1') { $o.merges += "$a merge=$($ws.Range($a).MergeCells) area=$($ws.Range($a).MergeArea.Address(0,0))" }
  $win = $wb.Windows.Item(1); $o.freeze = [ordered]@{ FreezePanes=$win.FreezePanes; SplitRow=$win.SplitRow; SplitColumn=$win.SplitColumn }
  $o.hiddenRow15 = $ws.Rows(15).Hidden; $o.hiddenColH = $ws.Columns(8).Hidden
  $o.outline = @(17,18,19,20 | ForEach-Object { "$_=" + $ws.Rows($_).OutlineLevel })
  $cf = @(); for ($i=1; $i -le $ws.Cells.FormatConditions.Count; $i++) { $fc = $ws.Cells.FormatConditions.Item($i); $f1=$null; try { $f1=$fc.Formula1 } catch {}; $cf += "type=$($fc.Type) applies=$($fc.AppliesTo.Address(0,0)) f1=$f1" }
  $o.cf = $cf
  $dv = $null; try { $v=$ws.Range('D2').Validation; $dv = "type=$($v.Type) f1=$($v.Formula1) dropdown=$($v.InCellDropdown)" } catch { $dv = 'none: ' + $_.Exception.Message }
  $o.dv = $dv
  $o.names = @(); foreach ($n in $wb.Names) { $o.names += "$($n.Name)=$($n.RefersTo)" }
  $o.tables = @(); foreach ($t in $ws.ListObjects) { $o.tables += "$($t.Name) range=$($t.Range.Address(0,0)) header=$($t.ShowHeaders) totals=$($t.ShowTotals) style=$($t.TableStyle.Name)" }
  $o.colWidths = @('A','C','K') | ForEach-Object { "$_=" + $ws.Columns($_).ColumnWidth }
  $x.CalculateFull()
  $o.recalc = [ordered]@{}; foreach ($a in 'G2','G3','G4','G5','G6','G7','G8','G10','G11','G12','G13','G14') { $c=$ws.Range($a); $v=$c.Value2; if ($v -is [int]) { $v=$c.Text }; $o.recalc[$a]=$v }
  Save-Json $o $outName
  $wb.Close($false); "ok"
} catch { "ERR " + $_.Exception.Message } finally { Close-Excel $x }
