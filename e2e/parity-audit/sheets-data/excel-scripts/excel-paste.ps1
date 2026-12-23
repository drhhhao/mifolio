. "$PSScriptRoot\common.ps1"
$x = New-Excel
function Snap($ws, $addr) { $o=[ordered]@{}; foreach ($c in $ws.Range($addr).Cells) { $a=$c.Address(0,0); $v=$c.Value2; if ($v -is [int]) { $v=$c.Text }; $o[$a] = [ordered]@{ v=$v; f=$c.Formula; merged=$c.MergeCells } }; return $o }
try {
  $wb = $x.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
  for ($r=1; $r -le 5; $r++) { $ws.Cells.Item($r,1).Value2 = [double]$r }
  $ws.Range('B1').Formula='=A1*2'; $ws.Range('C1').Formula='=$A$1+A1'; $ws.Range('D1').Formula='=SUM(A1:A5)'; $ws.Range('L1').Formula='=A3*10'
  $res = [ordered]@{}
  $ws.Range('B1').Copy() | Out-Null; $ws.Paste($ws.Range('F3')); $res.P1 = Snap $ws 'F3'
  $ws.Range('C1').Copy() | Out-Null; $ws.Paste($ws.Range('G5')); $res.P2 = Snap $ws 'G5'
  $ws.Range('B1').Copy() | Out-Null; $ws.Paste($ws.Range('H1:H4')); $res.P3 = Snap $ws 'H1:H5'
  $ws.Range('A1:A2').Copy() | Out-Null; $ws.Paste($ws.Range('I1:I6')); $res.P4 = Snap $ws 'I1:I7'
  $ws.Range('A1:A2').Copy() | Out-Null; $ws.Paste($ws.Range('J1:J5')); $res.P5 = Snap $ws 'J1:J6'
  $ws.Range('A3').Cut($ws.Range('K3')) | Out-Null; $res.P6 = Snap $ws 'A3,K3,L1,D1'
  $ws.Range('B1').Cut($ws.Range('M1')) | Out-Null; $res.P7 = Snap $ws 'B1,M1'
  $ws.Range('D1').Copy() | Out-Null; [void]$ws.Range('N1').PasteSpecial(-4163); $res.P8 = Snap $ws 'N1'
  $ws.Range('A1:B2').Copy() | Out-Null; [void]$ws.Range('P1').PasteSpecial(-4104, -4142, $false, $true); $res.P9 = Snap $ws 'P1:Q2'
  $ws.Range('A1').Copy() | Out-Null; [void]$ws.Range('A4:A5').PasteSpecial(-4163, 2); $res.P10 = Snap $ws 'A4:A5'
  $ws.Range('R1').Value2=[double]7; $ws.Range('R3').Value2=[double]9; foreach($a in 'S1','S2','S3'){ $ws.Range($a).Value2=[string]'x' }
  $ws.Range('R1:R3').Copy() | Out-Null; [void]$ws.Range('S1').PasteSpecial(-4104, -4142, $true, $false); $res.P11 = Snap $ws 'S1:S3'
  $ws.Range('T:T').ColumnWidth = 30; $ws.Range('T1').Value2=[string]'w'; $ws.Range('T1').Copy() | Out-Null; [void]$ws.Range('U1').PasteSpecial(8); $res.P12 = [ordered]@{ T=$ws.Range('T1').ColumnWidth; U=$ws.Range('U1').ColumnWidth; U1v=$ws.Range('U1').Value2 }
  foreach($i in 0..3){ $ws.Cells.Item(20+$i,22).Value2=[string]('abcd'[$i]) }; $ws.Rows(21).Hidden=$true
  $ws.Range('V20:V23').Copy() | Out-Null; $ws.Paste($ws.Range('W20')); $res.P13 = Snap $ws 'W20:W23'
  $ws.Range('X1:Y2').Merge(); $ws.Range('A1').Copy() | Out-Null; $err=$null; try { $ws.Paste($ws.Range('X1')) } catch { $err=$_.Exception.Message }; $res.P15a = [ordered]@{ err=$err; cells=(Snap $ws 'X1:Y2') }
  $ws.Range('X5:Y6').Merge(); $ws.Range('A1:A3').Copy() | Out-Null; $err=$null; try { $ws.Paste($ws.Range('X5')) } catch { $err=$_.Exception.Message }; $res.P15b = [ordered]@{ err=$err; cells=(Snap $ws 'X5:Y7') }
  $ws.Range('Z1').Value2=[double]1234.5; $ws.Range('Z1').NumberFormat='0.00%'; $ws.Range('Z1').Interior.Color=255; $ws.Range('Z3').Value2=[double]7
  $ws.Range('Z1').Copy() | Out-Null; [void]$ws.Range('Z3').PasteSpecial(-4122); $res.P17 = [ordered]@{ v=$ws.Range('Z3').Value2; fmt=$ws.Range('Z3').NumberFormat; color=$ws.Range('Z3').Interior.Color; text=$ws.Range('Z3').Text }
  try { $x.CutCopyMode = $false } catch {}
  Save-Json $res 'excel-paste.json'
  "ok"
} finally { Close-Excel $x }
