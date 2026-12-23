. "$PSScriptRoot\common.ps1"
$x = New-Excel
function Fill($ws) {
  $ws.Cells.Clear() | Out-Null
  $hd = @('Name','Score','Grp'); for($j=0;$j -lt 3;$j++){ $ws.Cells.Item(1,$j+1).Value2=[string]$hd[$j] }
  $names = @('张三','李四','王五','阿明','apple','Banana','banana',10,9,'10a',$null)
  $sc = @(5,3,8,1,7,2,6,4,9,10,11); $gp = @('x','y','x','y','x','y','x','y','x','y','x')
  for ($i=0;$i -lt 11;$i++) { $r=$i+2; $n=$names[$i]; if ($n -is [int]) { $ws.Cells.Item($r,1).Value2=[double]$n } elseif ($null -ne $n) { $ws.Cells.Item($r,1).Value2=[string]$n }; $ws.Cells.Item($r,2).Value2=[double]$sc[$i]; $ws.Cells.Item($r,3).Value2=[string]$gp[$i] }
}
function ColA($ws) { $o=@(); for($r=1;$r -le 12;$r++){ $v=$ws.Cells.Item($r,1).Value2; $o += ,$v }; return ,$o }
function Rows($ws) { $o=@(); for($r=1;$r -le 12;$r++){ $o += ,(@($ws.Cells.Item($r,1).Value2, $ws.Cells.Item($r,2).Value2, $ws.Cells.Item($r,3).Value2) -join '|') }; return ,$o }
try {
  $wb = $x.Workbooks.Add(); $ws = $wb.Worksheets.Item(1); $res=[ordered]@{}
  Fill $ws; [void]$ws.Range('A2:C12').Sort($ws.Range('A2'), 1, [Type]::Missing, [Type]::Missing, 1, [Type]::Missing, 1, 2, 1, $false, 1, 1); $res.T1_dataOnly_pinyin = Rows $ws
  Fill $ws; [void]$ws.Range('A2:C12').Sort($ws.Range('A2'), 1, [Type]::Missing, [Type]::Missing, 1, [Type]::Missing, 1, 2, 1, $false, 1, 2); $res.T1b_stroke = Rows $ws
  Fill $ws; [void]$ws.Range('A1:C12').Sort($ws.Range('A1'), 1, [Type]::Missing, [Type]::Missing, 1, [Type]::Missing, 1, 0, 1, $false, 1, 1); $res.T2_withHeaderGuess = Rows $ws
  Fill $ws; [void]$ws.Range('A5').Sort($ws.Range('A5'), 1, [Type]::Missing, [Type]::Missing, 1, [Type]::Missing, 1, 0, 1, $false, 1, 1); $res.T3_singleCellGuess = Rows $ws
  Fill $ws; [void]$ws.Range('A2:C12').Sort($ws.Range('C2'), 1, $ws.Range('B2'), [Type]::Missing, 2, [Type]::Missing, 1, 2, 1, $false, 1, 1); $res.T4_multi = Rows $ws
  Fill $ws; [void]$ws.Range('A2:C12').Sort($ws.Range('A2'), 1, [Type]::Missing, [Type]::Missing, 1, [Type]::Missing, 1, 2, 1, $true, 1, 1); $res.T1c_matchCase = Rows $ws
  # filter + copy visible
  Fill $ws; [void]$ws.Range('A1:C12').AutoFilter(3, 'x'); $hidden=@(); for($r=1;$r -le 12;$r++){ if ($ws.Rows($r).Hidden) { $hidden += $r } }; $res.T5_hiddenRows = $hidden
  $ws.Range('A1:C12').Copy() | Out-Null; $ws.Paste($ws.Range('E1')); $e=@(); for($r=1;$r -le 12;$r++){ $e += ,$ws.Cells.Item($r,5).Value2 }; $res.T5_pastedVisible = $e
  $ws.AutoFilterMode = $false
  # remove duplicates
  $ws2 = $wb.Worksheets.Add(); $vals=@('Key','Banana','banana',' banana','1','1','TRUE','x','x '); for($i=0;$i -lt $vals.Count;$i++){ if ($i -eq 5) { $ws2.Cells.Item(6,1).Value2=[double]1 } elseif ($i -eq 6) { $ws2.Cells.Item(7,1).Value2=$true } else { $ws2.Cells.Item($i+1,1).NumberFormat='@'; $ws2.Cells.Item($i+1,1).Value2=[string]$vals[$i] } }
  $ws2.Range('A1:A9').RemoveDuplicates(1, 1); $d=@(); for($r=1;$r -le 9;$r++){ $d += ,$ws2.Cells.Item($r,1).Value2 }; $res.T6_dedupe = $d
  # text to columns
  $ws2.Range('C1').Value2=[string]'a,b,,c'; $ws2.Range('C2').Value2=[string]'"x,y",z'; $ws2.Range('C3').Value2=[string]'001,2024/1/5,1e3'
  [void]$ws2.Range('C1:C3').TextToColumns($ws2.Range('C1'), 1, 1, $false, $false, $false, $true, $false); $t=@(); for($r=1;$r -le 3;$r++){ $l=@(); for($c=3;$c -le 7;$c++){ $l += ,$ws2.Cells.Item($r,$c).Text }; $t += ,($l -join '|') }; $res.T7_textToColumns = $t
  Save-Json $res 'excel-sort.json'
  "ok"
} finally { Close-Excel $x }
