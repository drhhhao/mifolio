# usage: dump.ps1 <pptx> <out.json> [pngDir]
$ErrorActionPreference='Stop'
$path=$args[0]; $out=$args[1]; $png=$args[2]
$p = New-Object -ComObject PowerPoint.Application
$res=[ordered]@{ file=$path }
$p.DisplayAlerts = 1
$pr=$null
try {
  $pr = $p.Presentations.Open($path, -1, 0, 0)
  $res.size=@{ w=$pr.PageSetup.SlideWidth; h=$pr.PageSetup.SlideHeight }
  try { $res.masterTitleFont = $pr.SlideMaster.Shapes.Placeholders.Item(1).TextFrame.TextRange.Font.Name } catch { $res.masterTitleFont = $null }
  $res.masterPlaceholders = $pr.SlideMaster.Shapes.Placeholders.Count
  $res.masterShapes = @($pr.SlideMaster.Shapes | % { $_.Name })
  try { $res.themeFonts = @{ major=$pr.SlideMaster.Theme.ThemeFontScheme.MajorFont.Item(1).Name; minor=$pr.SlideMaster.Theme.ThemeFontScheme.MinorFont.Item(1).Name } } catch {}
  $res.layouts=@($pr.SlideMaster.CustomLayouts | % { $_.Name })
  $res.designs=$pr.Designs.Count
  $secs=@(); $sp=$pr.SectionProperties
  for($i=1;$i -le $sp.Count;$i++){ $secs += @{ name=$sp.Name($i); first=$sp.FirstSlide($i); n=$sp.SlidesCount($i) } }
  $res.sections=$secs
  $hf = $pr.SlideMaster.HeadersFooters
  $slides=@()
  foreach($s in $pr.Slides){
    $t=$s.SlideShowTransition
    $sh=@()
    function shp($x){
      $o=[ordered]@{ name=$x.Name; type=$x.Type; l=[math]::Round($x.Left,1); t=[math]::Round($x.Top,1); w=[math]::Round($x.Width,1); h=[math]::Round($x.Height,1); rot=$x.Rotation; hf=$x.HorizontalFlip; vf=$x.VerticalFlip }
      try { if($x.Type -eq 14){ $o.ph=$x.PlaceholderFormat.Type } } catch {}
      try { if($x.HasTextFrame -and $x.TextFrame.HasText){ $tr=$x.TextFrame.TextRange; $o.text=$tr.Text.Replace("`r","|"); $o.font=$tr.Runs(1).Font.Name; $o.size=$tr.Runs(1).Font.Size; $o.levels=@($tr.Paragraphs() | % { $_.IndentLevel }) -join ','; $o.links=$tr.ActionSettings(1).Hyperlink.Address } } catch {}
      try { $o.fill=$x.Fill.Type; if($x.Fill.Type -eq 3){ $o.gradStops=$x.Fill.GradientStops.Count } } catch {}
      try { $o.shadow=$x.Shadow.Visible } catch {}
      try { if($x.HasTable){ $o.table="$($x.Table.Rows.Count)x$($x.Table.Columns.Count)"; $o.cell11=$x.Table.Cell(1,1).Shape.TextFrame.TextRange.Text } } catch {}
      try { if($x.HasChart){ $o.chart=$x.Chart.ChartType; $o.series=$x.Chart.SeriesCollection().Count } } catch {}
      try { if($x.HasSmartArt){ $o.smartart=$x.SmartArt.AllNodes.Count; $o.saLayout=$x.SmartArt.Layout.Name } } catch {}
      try { if($x.Type -eq 6){ $o.items=@($x.GroupItems | % { $_.Name }) } } catch {}
      try { $a=$x.ActionSettings(1); if($a.Hyperlink.Address){ $o.shapeLink=$a.Hyperlink.Address } } catch {}
      return $o
    }
    foreach($x in $s.Shapes){ $sh += (shp $x) }
    $anims=@(); foreach($e in $s.TimeLine.MainSequence){ $anims += @{ shape=$e.Shape.Name; type=$e.EffectType; exit=$e.Exit; trig=$e.Timing.TriggerType; dur=[math]::Round($e.Timing.Duration,3); delay=$e.Timing.TriggerDelayTime } }
    $notes=''; try { $notes=$s.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text } catch {}
    $hfS=@{}; try { $hfS=@{ footer=$s.HeadersFooters.Footer.Visible; footerText=$s.HeadersFooters.Footer.Text; num=$s.HeadersFooters.SlideNumber.Visible; date=$s.HeadersFooters.DateAndTime.Visible } } catch {}
    $slides += [ordered]@{ i=$s.SlideIndex; layout=$s.CustomLayout.Name; hidden=$t.Hidden; trans=$t.EntryEffect; dur=$t.Duration; onClick=$t.AdvanceOnClick; onTime=$t.AdvanceOnTime; time=$t.AdvanceTime; bg=$s.FollowMasterBackground; nShapes=$s.Shapes.Count; shapes=$sh; anims=$anims; notes=$notes; hf=$hfS; section=$s.sectionIndex }
    if($png){ $s.Export((Join-Path $png ("slide{0:D2}.png" -f $s.SlideIndex)), 'PNG', 1280, 720) }
  }
  $res.slides=$slides
  $res.ok=$true
} catch { $res.error="$_" } finally { if($pr){ $pr.Close() } }
$res | ConvertTo-Json -Depth 8 | Set-Content -Encoding UTF8 $out
"dumped"
