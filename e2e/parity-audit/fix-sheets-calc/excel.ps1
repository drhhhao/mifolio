# Excel COM ground truth for a case file (invisible instance).
param([string]$Cases, [string]$Out)
$ErrorActionPreference = 'Stop'
$json = [IO.File]::ReadAllText($Cases, [Text.Encoding]::UTF8)
Add-Type -AssemblyName System.Web.Extensions
$ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
$ser.MaxJsonLength = 100000000
$file = $ser.DeserializeObject($json)
$x = New-Object -ComObject Excel.Application
$x.Visible = $false; $x.DisplayAlerts = $false; $x.ScreenUpdating = $false
try {
  $wb = $x.Workbooks.Add(); $ws = $wb.Worksheets.Item(1); $ws.Name = 'Sheet1'
  $x.Calculation = -4135
  foreach ($k in @($file['data'].Keys)) {
    $v = $file['data'][$k]; if ($null -eq $v) { continue }
    $c = $ws.Range($k)
    if ($v -is [string]) {
      if ($v.StartsWith('#')) { $c.Formula = $v }
      else { $c.Value2 = "'" + $v }
    }
    elseif ($v -is [bool]) { $c.Value2 = [bool]$v }
    elseif ($v -is [System.Collections.IDictionary]) { $c.Formula2 = [string]$v['f'] }
    else { $c.Value2 = [double]$v }
  }
  if ($file.ContainsKey('names')) { foreach ($n in @($file['names'].Keys)) { [void]$wb.Names.Add($n, '=' + $file['names'][$n]) } }
  $ws.Range('N:U').ColumnWidth = 40
  $i = 0
  foreach ($case in $file['cases']) {
    $r = $i * 12 + 1
    try { $ws.Cells.Item($r, 14).Formula2 = [string]$case['f'] } catch { $ws.Cells.Item($r, 14).Value2 = 'SETERR' }
    $i++
  }
  $x.Calculation = -4105
  $x.CalculateFull()
  $results = New-Object System.Collections.ArrayList
  $i = 0
  foreach ($case in $file['cases']) {
    $r = $i * 12 + 1
    $top = $ws.Cells.Item($r, 14)
    $rows = 1; $cols = 1
    try { if ($top.HasSpill) { $rows = [Math]::Min(11, $top.SpillingToRange.Rows.Count); $cols = [Math]::Min(8, $top.SpillingToRange.Columns.Count) } } catch {}
    $grid = New-Object System.Collections.ArrayList
    for ($rr = 0; $rr -lt $rows; $rr++) {
      $line = New-Object System.Collections.ArrayList
      for ($cc = 0; $cc -lt $cols; $cc++) {
        $cell = $ws.Cells.Item($r + $rr, 14 + $cc)
        $v = $cell.Value2
        if ($v -is [int]) { [void]$line.Add([string]$cell.Text) } elseif ($null -eq $v) { [void]$line.Add($null) } else { [void]$line.Add($v) }
      }
      [void]$grid.Add($line.ToArray())
    }
    [void]$results.Add(@{ f = [string]$case['f']; grid = $grid.ToArray(); text = [string]$top.Text; fmt = [string]$top.NumberFormat })
    $i++
  }
  [IO.File]::WriteAllText($Out, $ser.Serialize(@{ results = $results.ToArray() }), (New-Object Text.UTF8Encoding($false)))
} finally {
  try { $wb.Close($false) } catch {}
  $x.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($x) | Out-Null
}
