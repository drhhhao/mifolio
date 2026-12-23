$ErrorActionPreference = 'Continue'
$base = 'C:\Users\Administrator\AppData\Local\Temp\parity\suite-chrome'
$out = [ordered]@{}
function Filters($fd) { $l = @(); for ($i = 1; $i -le $fd.Filters.Count; $i++) { $f = $fd.Filters.Item($i); $l += ($f.Description + ' | ' + $f.Extensions) }; return $l }
# ---------- Word
$w = $null
try {
  $w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
  $d1 = $w.Documents.Add(); $d2 = $w.Documents.Add()
  $out.wordNames = @($d1.Name, $d2.Name)
  $keys = [ordered]@{ 'Ctrl+N'=@(512,78); 'Ctrl+O'=@(512,79); 'Ctrl+S'=@(512,83); 'F12'=@(0,123); 'Shift+F12'=@(256,123); 'Ctrl+F12'=@(512,123); 'Ctrl+Shift+F12'=@(768,123); 'Ctrl+P'=@(512,80); 'Ctrl+F2'=@(512,113); 'Ctrl+Alt+F2'=@(1536,113); 'Ctrl+W'=@(512,87); 'Ctrl+F4'=@(512,115); 'Alt+F4'=@(1024,115); 'Ctrl+F1'=@(512,112); 'Ctrl+F6'=@(512,117); 'Ctrl+Shift+F6'=@(768,117); 'Alt+F6'=@(1024,117); 'Ctrl+Alt+P'=@(1536,80); 'Ctrl+Alt+O'=@(1536,79); 'Ctrl+Alt+N'=@(1536,78); 'Ctrl+Alt+M'=@(1536,77); 'Ctrl+Alt+S'=@(1536,83); 'Alt+Shift+C'=@(1280,67); 'F10'=@(0,121); 'Alt+Ctrl+I'=@(1536,73); 'Ctrl+F10'=@(512,121) }
  $fk = [ordered]@{}
  foreach ($k in $keys.Keys) { $c = $keys[$k]; try { $m = $c[0]; $mods = @(); if ($m -band 512) { $mods += 512 }; if ($m -band 256) { $mods += 256 }; if ($m -band 1024) { $mods += 1024 };
    if ($mods.Count -eq 0) { $code = $w.BuildKeyCode($c[1]) } elseif ($mods.Count -eq 1) { $code = $w.BuildKeyCode($c[1], $mods[0]) } else { $code = $w.BuildKeyCode($c[1], $mods[0], $mods[1]) }
    $kb = $w.FindKey($code); $fk[$k] = $kb.Command } catch { $fk[$k] = "ERR" } }
  $out.wordFindKey = $fk
  try { $out.wordSaveAsFilters = Filters ($w.FileDialog(2)) } catch { $out.wordSaveAsFilters = "ERR $_" }
  try { $out.wordOpenFilters = Filters ($w.FileDialog(1)) } catch { $out.wordOpenFilters = "ERR $_" }
  $out.wordAutoRecoverMin = $w.Options.SaveInterval
  $out.wordRecentMax = $w.RecentFiles.Maximum
  $out.wordBackgroundSave = $w.Options.BackgroundSave
  try { $out.wordZoom = $d1.ActiveWindow.View.Zoom.Percentage } catch { $out.wordZoom = "ERR" }
  $d1.Close(0); $d2.Close(0)
} finally { if ($w) { $w.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($w) } }
# ---------- Excel
$x = $null
try {
  $x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false
  $b1 = $x.Workbooks.Add(); $b2 = $x.Workbooks.Add()
  $out.excelNames = @($b1.Name, $b2.Name)
  $out.excelSheetName = $b1.Worksheets.Item(1).Name
  $out.excelSheetsInNew = $x.SheetsInNewWorkbook
  try { $out.excelSaveAsFilters = Filters ($x.FileDialog(2)) } catch { $out.excelSaveAsFilters = "ERR $_" }
  try { $out.excelOpenFilters = Filters ($x.FileDialog(1)) } catch { $out.excelOpenFilters = "ERR $_" }
  $out.excelAutoRecoverMin = $x.AutoRecover.Time
  $out.excelRecentMax = $x.RecentFiles.Maximum
  $out.excelStatusBarDefault = $x.DisplayStatusBar
  $b1.Close($false); $b2.Close($false)
} finally { if ($x) { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) } }
# ---------- PowerPoint (shared instance: never Quit)
$p = New-Object -ComObject PowerPoint.Application
$pr = $p.Presentations.Add(0)
try {
  $out.pptName = $pr.Name
  try { $out.pptSaveAsFilters = Filters ($p.FileDialog(2)) } catch { $out.pptSaveAsFilters = "ERR $_" }
  try { $out.pptOpenFilters = Filters ($p.FileDialog(1)) } catch { $out.pptOpenFilters = "ERR $_" }
  $out.pptSlideSize = @($pr.PageSetup.SlideWidth, $pr.PageSetup.SlideHeight)
  $out.pptSlidesInNew = $pr.Slides.Count
} finally { $pr.Close() }
$out | ConvertTo-Json -Depth 5 | Out-File "$base\office-truth.json" -Encoding UTF8
'ok'
