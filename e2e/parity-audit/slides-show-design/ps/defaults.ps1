$ErrorActionPreference='Stop'
Add-Type -AssemblyName Microsoft.Office.Interop.PowerPoint
Add-Type -AssemblyName office
$out = $args[0]
$p = New-Object -ComObject PowerPoint.Application
$pr = $p.Presentations.Add(0)
$res = [ordered]@{}
try {
  $res.newDeck = @{ w=$pr.PageSetup.SlideWidth; h=$pr.PageSetup.SlideHeight; size=$pr.PageSetup.SlideSize; firstNum=$pr.PageSetup.FirstSlideNumber }
  $m = $pr.SlideMaster
  $res.themeFonts = @{ major=$m.Theme.ThemeFontScheme.MajorFont.Item(1).Name; minor=$m.Theme.ThemeFontScheme.MinorFont.Item(1).Name }
  $cols=@(); for($i=1;$i -le 12;$i++){ $c=$m.Theme.ThemeColorScheme.Colors($i).RGB; $cols += ('{0:X6}' -f ((($c -band 0xFF) -shl 16) -bor ($c -band 0xFF00) -bor (($c -shr 16) -band 0xFF))) }
  $res.themeColors = $cols
  $lays=@(); foreach($l in $m.CustomLayouts){ $lays += $l.Name }
  $res.layouts = $lays
  $res.masterTitleFont = @{ name=$m.Shapes.Placeholders.Item(1).TextFrame.TextRange.Font.Name; size=$m.Shapes.Placeholders.Item(1).TextFrame.TextRange.Font.Size }
  $s = $pr.Slides.AddSlide(1, $m.CustomLayouts.Item(2))
  $t = $s.SlideShowTransition
  $res.transitionDefault = @{ entry=$t.EntryEffect; dur=$t.Duration; onClick=$t.AdvanceOnClick; onTime=$t.AdvanceOnTime; time=$t.AdvanceTime; hidden=$t.Hidden; speed=$t.Speed }
  # transitions
  $tr = [ordered]@{}
  foreach($n in [enum]::GetNames([Microsoft.Office.Interop.PowerPoint.PpEntryEffect])){
    $v = [int][Enum]::Parse([Microsoft.Office.Interop.PowerPoint.PpEntryEffect], $n)
    if ($v -le 0) { continue }
    try { $t.EntryEffect = $v; $tr[$n] = @{ v=$v; got=$t.EntryEffect; dur=[math]::Round($t.Duration,3) } } catch { $tr[$n] = @{ v=$v; err="$_" } }
  }
  $res.transitions = $tr
  $t.EntryEffect = 0
  # animations
  $shp = $s.Shapes.AddShape(1, 100, 100, 200, 120)
  $shp.TextFrame.TextRange.Text = "A"
  $seq = $s.TimeLine.MainSequence
  $an = [ordered]@{}
  foreach($n in [enum]::GetNames([Microsoft.Office.Interop.PowerPoint.MsoAnimEffect])){
    $v = [int][Enum]::Parse([Microsoft.Office.Interop.PowerPoint.MsoAnimEffect], $n)
    foreach($exit in @($false,$true)){
      try {
        $e = $seq.AddEffect($shp, $v)
        if ($exit) { $e.Exit = -1 }
        $an["$n|$([int]$exit)"] = @{ v=$v; type=$e.EffectType; exit=$e.Exit; dur=[math]::Round($e.Timing.Duration,3); trig=$e.Timing.TriggerType; delay=$e.Timing.TriggerDelayTime; cls=$e.EffectInformation.AfterEffect; name=$e.DisplayName }
        $e.Delete()
      } catch { $an["$n|$([int]$exit)"] = @{ v=$v; err="$_".Substring(0,[math]::Min(80,"$_".Length)) } }
    }
  }
  $res.animations = $an
  # Trigger/index semantics
  $e1 = $seq.AddEffect($shp, 10)
  $e2 = $seq.AddEffect($shp, 10, 0, 2)  # with previous
  $e3 = $seq.AddEffect($shp, 10, 0, 3)  # after previous
  $e4 = $seq.AddEffect($shp, 10)
  $res.seq = @($seq | % { @{ idx=$_.Index; trig=$_.Timing.TriggerType; dur=$_.Timing.Duration; delay=$_.Timing.TriggerDelayTime } })
} finally { $pr.Close() }
$res | ConvertTo-Json -Depth 6 | Set-Content -Encoding UTF8 $out
"done"
