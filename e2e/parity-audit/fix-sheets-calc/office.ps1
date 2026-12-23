# Opens the generated workbook in an invisible Excel and compares the cached
# values with what Excel computes on a full recalculation.
param([string]$Path, [string]$Expected)
$cells = (Get-Content -Raw -Encoding UTF8 $Expected | ConvertFrom-Json)
$x = New-Object -ComObject Excel.Application
$x.Visible = $false
$x.DisplayAlerts = $false
try {
  $wb = $x.Workbooks.Open($Path)
  $ws = $wb.Worksheets.Item(1)
  $ws.Columns.ColumnWidth = 30
  $cached = @{}
  foreach ($c in $cells) { $r = $ws.Range($c.cell); $cached[$c.cell] = @("$($r.Value2)", $r.Text) }
  $x.CalculateFullRebuild()
  $bad = 0
  foreach ($c in $cells) {
    $r = $ws.Range($c.cell)
    $before = $cached[$c.cell]
    $mark = 'ok'
    if ($before[0] -ne "$($r.Value2)") { $mark = 'DIFF'; $bad++ }
    "{0}`t{1}`tcached={2}`texcel={3}`ttext={4}`t{5}" -f $c.cell, $mark, $before[0], "$($r.Value2)", $r.Text, $r.Formula2
  }
  "spill G2:G6 = " + (($ws.Range('G2:G6').Value2 | ForEach-Object { $_ }) -join ',')
  "spill J2:J6 = " + (($ws.Range('J2:J6').Value2 | ForEach-Object { $_ }) -join ',')
  "diffs=$bad"
  $wb.Close($false)
} finally { $x.Quit() }
