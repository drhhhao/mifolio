. "$PSScriptRoot\common.ps1"
$file = $env:PARITY_FILE; $outName = $env:PARITY_OUT
$x = New-Excel
try {
  $wb = $x.Workbooks.Open($file, 0, $true)
  $o = [ordered]@{ file=$file; sheets=@($wb.Worksheets | ForEach-Object { $_.Name }) }
  $ws = $wb.Worksheets.Item('Data')
  $cells=[ordered]@{}; foreach ($a in 'A1','A2','C2','D2','A22','C22','F2','F3','F4','F5','F6','F7','F8','F10','H1') { $c=$ws.Range($a); $v=$c.Value2; if ($v -is [int]) { $v=$c.Text }; $cells[$a]=[ordered]@{ f=$c.Formula2; v=$v; text=$c.Text; fmt=$c.NumberFormat } }
  $o.cells=$cells
  $o.merge = "$($ws.Range('H1').MergeCells) $($ws.Range('H1').MergeArea.Address(0,0))"
  $win=$wb.Windows.Item(1); $o.freeze = "$($win.FreezePanes) r=$($win.SplitRow) c=$($win.SplitColumn)"
  $o.hidden = "row25=$($ws.Rows(25).Hidden) colK=$($ws.Columns('K').Hidden)"
  $o.outline = @(30,31,32 | ForEach-Object { $ws.Rows($_).OutlineLevel }) -join ','
  $cf=@(); for ($i=1; $i -le $ws.Cells.FormatConditions.Count; $i++) { $fc=$ws.Cells.FormatConditions.Item($i); $cf += "type=$($fc.Type) $($fc.AppliesTo.Address(0,0))" }; $o.cf=$cf
  try { $v=$ws.Range('H5').Validation; $o.dv="type=$($v.Type) f1=$($v.Formula1)" } catch { $o.dv='none' }
  $o.names=@(); foreach ($n in $wb.Names) { $o.names += "$($n.Name)=$($n.RefersTo)" }
  $o.tables=@(); foreach ($t in $ws.ListObjects) { $o.tables += "$($t.Name) $($t.Range.Address(0,0)) totals=$($t.ShowTotals) style=$($t.TableStyle.Name)" }
  $o.comments = $ws.Comments.Count
  try { $p=$wb.Worksheets.Item('Pivot'); $o.pivots = $p.PivotTables().Count; $o.pivotA4 = $p.Range('A4').Text + '|' + $p.Range('B4').Text } catch { $o.pivots = 'ERR ' + $_.Exception.Message }
  Save-Json $o $outName
  $wb.Close($false); "ok"
} catch { "ERR " + $_.Exception.Message } finally { Close-Excel $x }
