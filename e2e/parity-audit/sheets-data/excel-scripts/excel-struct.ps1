. "$PSScriptRoot\common.ps1"
$x = New-Excel
function Rec($wb, $tag) {
  $o = [ordered]@{ tag=$tag; sheets=@(); s1=[ordered]@{}; s2=[ordered]@{}; name=$null }
  foreach ($w in $wb.Worksheets) { $o.sheets += $w.Name }
  $s1 = $wb.Worksheets.Item('Sheet1')
  foreach ($c in $s1.Range('A1:C12').Cells) { if ($c.Formula -ne '') { $v=$c.Value2; if ($v -is [int]) { $v=$c.Text }; $o.s1[$c.Address(0,0)] = "$($c.Formula) => $v" } }
  foreach ($w in $wb.Worksheets) { if ($w.Name -ne 'Sheet1') { foreach ($c in $w.Range('A1:A3').Cells) { if ($c.Formula -ne '') { $v=$c.Value2; if ($v -is [int]) { $v=$c.Text }; $o.s2[$c.Address(0,0)] = "$($c.Formula) => $v" } } } }
  $o.name = $wb.Names.Item('myRange').RefersTo
  return $o
}
try {
  $wb = $x.Workbooks.Add(); $s1 = $wb.Worksheets.Item(1); $s1.Name = 'Sheet1'; $s2 = $wb.Worksheets.Add([Type]::Missing, $s1); $s2.Name = 'Sheet2'
  for ($r=1; $r -le 5; $r++) { $s1.Cells.Item($r,1).Value2 = [double]$r }
  [void]$wb.Names.Add('myRange', '=Sheet1!$A$1:$A$5')
  $f = @('=SUM(A1:A5)','=A3*2','=A5','=SUM(A:A)','=Sheet2!A1','=INDIRECT("A3")','=OFFSET(A1,2,0)','=A2+A4','=SUM(myRange)','=A$3+$A3')
  for ($i=0; $i -lt $f.Count; $i++) { $s1.Cells.Item($i+1,2).Formula = $f[$i] }
  $s2.Range('A1').Value2 = [double]100; $s2.Range('A2').Formula = '=Sheet1!A3'; $s2.Range('A3').Formula = '=SUM(Sheet1!A1:A5)'
  $log = @(); $log += Rec $wb 'initial'
  [void]$s1.Rows(3).Insert(); $log += Rec $wb 'insert row 3'
  [void]$s1.Rows(4).Delete(); $log += Rec $wb 'delete row 4 (old A3)'
  [void]$s1.Columns(1).Insert(); $log += Rec $wb 'insert column A'
  $s2.Name = '数据 2'; $log += Rec $wb 'rename Sheet2 -> 数据 2'
  $s2.Move($s1); $log += Rec $wb 'move 数据 2 before Sheet1'
  [void]$s1.Range('B1').Delete(-4162); $log += Rec $wb 'delete cell B1 shift up'
  Save-Json $log 'excel-struct.json'
  "ok"
} finally { Close-Excel $x }
