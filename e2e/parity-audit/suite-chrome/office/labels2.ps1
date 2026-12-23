param([string]$app)
$ErrorActionPreference = 'Continue'
$base = 'C:\Users\Administrator\AppData\Local\Temp\parity\suite-chrome'
$ids = Get-Content "$base\ids2-$app.txt" -Encoding UTF8
$o = $null
try {
  if ($app -eq 'word') { $o = New-Object -ComObject Word.Application; $o.Visible = $false; $o.DisplayAlerts = 0; $doc = $o.Documents.Add() }
  elseif ($app -eq 'excel') { $o = New-Object -ComObject Excel.Application; $o.Visible = $false; $o.DisplayAlerts = $false; $doc = $o.Workbooks.Add() }
  else { $o = New-Object -ComObject PowerPoint.Application; $doc = $o.Presentations.Add(0) }
  $cb = $o.CommandBars
  $res = [ordered]@{}
  foreach ($id in $ids) {
    $r = [ordered]@{}
    try { $r.label = $cb.GetLabelMso([string]$id) } catch { $r.label = $null }
    $res[$id] = $r
  }
  $res | ConvertTo-Json -Depth 4 | Out-File "$base\labels2-$app.json" -Encoding UTF8
  "done $app $($ids.Count)"
} finally {
  if ($app -eq 'word') { $doc.Close(0); $o.Quit(); }
  elseif ($app -eq 'excel') { $doc.Close($false); $o.Quit() }
  else { $doc.Close() }
  if ($o) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) }
}
