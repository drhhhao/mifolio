$ErrorActionPreference='Stop'
Add-Type -AssemblyName Microsoft.Office.Interop.PowerPoint
$out = $args[0]; $pptx = $args[1]
$p = New-Object -ComObject PowerPoint.Application
$pr = $p.Presentations.Add(0)
$rows=@()
try {
  $lay = $pr.SlideMaster.CustomLayouts.Item(7)
  $i=0
  foreach($n in [enum]::GetNames([Microsoft.Office.Interop.PowerPoint.MsoAnimEffect])){
    $v = [int][Enum]::Parse([Microsoft.Office.Interop.PowerPoint.MsoAnimEffect], $n)
    foreach($exit in @($false,$true)){
      $i++
      $s = $pr.Slides.AddSlide($i, $lay)
      $shp = $s.Shapes.AddShape(1, 100, 100, 200, 120); $shp.TextFrame.TextRange.Text = "A"
      try {
        $e = $s.TimeLine.MainSequence.AddEffect($shp, $v)
        if ($exit) { $e.Exit = -1 }
        $rows += [ordered]@{ slide=$i; name=$n; v=$v; exit=[int]$exit; type=$e.EffectType; dur=[math]::Round($e.Timing.Duration,3); trig=$e.Timing.TriggerType; dname=$e.DisplayName }
      } catch { $rows += [ordered]@{ slide=$i; name=$n; v=$v; exit=[int]$exit; err=1 } }
    }
  }
  $pr.SaveAs($pptx, 24)
} finally { $pr.Close() }
$rows | ConvertTo-Json -Depth 4 | Set-Content -Encoding UTF8 $out
"done $i"
