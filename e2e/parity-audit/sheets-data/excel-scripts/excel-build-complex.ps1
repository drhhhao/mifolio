. "$PSScriptRoot\common.ps1"
$x = New-Excel
try {
  $wb = $x.Workbooks.Add(); while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item(2).Delete() }
  $ws = $wb.Worksheets.Item(1); $ws.Name = 'Data'
  $hd=@('Region','Product','Qty','Date'); for($j=0;$j -lt 4;$j++){ $ws.Cells.Item(1,$j+1).Value2=[string]$hd[$j] }
  $reg=@('East','West','North'); $prod=@('Pen','Book','Bag','Cup')
  for ($i=0; $i -lt 20; $i++) { $r=$i+2; $ws.Cells.Item($r,1).Value2=[string]$reg[$i%3]; $ws.Cells.Item($r,2).Value2=[string]$prod[$i%4]; $ws.Cells.Item($r,3).Value2=[double](5+($i*7)%23); $ws.Cells.Item($r,4).Value2=[double](45300+$i*9) }
  $ws.Range('D2:D21').NumberFormat='yyyy/m/d'; $ws.Range('C2:C21').NumberFormat='#,##0'
  $lo = $ws.ListObjects.Add(1, $ws.Range('A1:D21'), [Type]::Missing, 1); $lo.Name='SalesTbl'; $lo.ShowTotals=$true; $lo.ListColumns.Item(3).TotalsCalculation = 1
  $ws.Range('F1').Value2=[string]'Total'; $ws.Range('F2').Formula2='=SUM(SalesTbl[Qty])'
  $ws.Range('F3').Formula2='=SUMIFS(SalesTbl[Qty],SalesTbl[Region],"East")'
  $ws.Range('F4').Formula2='=XLOOKUP("Bag",B2:B21,C2:C21)'
  $ws.Range('F5').Formula2='=TEXT(D2,"yyyy年m月d日 aaaa")'
  $ws.Range('F6').Formula2='=UNIQUE(A2:A21)'
  $ws.Range('F10').Formula2='=SUM(QtyRange)'
  [void]$wb.Names.Add('QtyRange','=Data!$C$2:$C$21')
  $ws.Range('H1:I2').Merge(); $ws.Range('H1').Value2=[string]'merged'
  $ws.Range('A1:D1').Font.Bold=$true
  $ws.Rows(25).Hidden=$true; $ws.Columns('K').Hidden=$true
  for($r=30;$r -le 32;$r++){ $ws.Cells.Item($r,1).Value2=[double]$r }; [void]$ws.Range('A30:A32').Rows.Group()
  [void]$ws.Range('C2:C21').FormatConditions.AddColorScale(3)
  [void]$ws.Range('C2:C21').FormatConditions.AddDatabar()
  [void]$ws.Range('F2:F4').FormatConditions.AddIconSetCondition()
  $fc = $ws.Range('A2:A21').FormatConditions.Add(2, [Type]::Missing, '=$A2="East"'); $fc.Interior.Color = 13561798
  $v = $ws.Range('H5:H10').Validation; $v.Add(3, 1, 1, 'East,West,North'); $v.InCellDropdown=$true
  [void]$ws.Range('A1').AddComment('note on A1')
  $win = $wb.Windows.Item(1); $win.SplitRow = 1; $win.SplitColumn = 1; $win.FreezePanes = $true
  # pivot
  $pws = $wb.Worksheets.Add(); $pws.Name='Pivot'
  $pc = $wb.PivotCaches().Create(1, 'Data!R1C1:R21C4'); $pt = $pc.CreatePivotTable($pws.Range('A3'), 'PT1')
  $pt.PivotFields('Region').Orientation = 1; [void]$pt.AddDataField($pt.PivotFields('Qty'), 'Sum of Qty', -4157)
  $ws.Move($pws)
  $path = "$Tmp\excel-complex.xlsx"; $wb.SaveAs($path, 51); $wb.Close($false)
  "ok $path"
} finally { Close-Excel $x }
