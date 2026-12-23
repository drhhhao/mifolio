$ErrorActionPreference='Stop'
$dir=$args[0]; $out=$args[1]
$p = New-Object -ComObject PowerPoint.Application
$res=[ordered]@{}
function shapes($s){ @($s.Shapes | % { $o=[ordered]@{ n=$_.Name; l=[math]::Round($_.Left,2); t=[math]::Round($_.Top,2); w=[math]::Round($_.Width,2); h=[math]::Round($_.Height,2) }; if($_.HasTextFrame -and $_.TextFrame.HasText){ $o.size=$_.TextFrame.TextRange.Runs(1).Font.Size }; $o }) }
# size 4:3 -> 16:9 via SlideSize and via SlideWidth
foreach($mode in @('SlideSize','SlideWidth')){
  $pr=$p.Presentations.Open("$dir\size43.pptx",0,0,0)
  try {
    $before=shapes $pr.Slides.Item(1)
    $err=$null
    try { if($mode -eq 'SlideSize'){ $pr.PageSetup.SlideSize=15 } else { $pr.PageSetup.SlideWidth=960 } } catch { $err="$_" }
    $res["43to169_$mode"]=@{ err=$err; before=$before; w=$pr.PageSetup.SlideWidth; h=$pr.PageSetup.SlideHeight; after=(shapes $pr.Slides.Item(1)) }
  } finally { $pr.Close() }
}
# 16:9 -> 4:3
$pr=$p.Presentations.Add(0)
try {
  $s=$pr.Slides.AddSlide(1,$pr.SlideMaster.CustomLayouts.Item(2)); $s.Shapes.Item(1).TextFrame.TextRange.Text="Size test"; $s.Shapes.Item(2).TextFrame.TextRange.Text="Body"
  $q=$s.Shapes.AddShape(1,20,20,100,60); $q.Name="Corner"; $c=$s.Shapes.AddShape(9,430,220,100,100); $c.Name="Center"; $e=$s.Shapes.AddShape(1,840,440,100,80); $e.Name="Edge"
  $before=shapes $s
  $pr.SaveAs("$dir\size169.pptx",24)
  $err=$null; try { $pr.PageSetup.SlideSize=1 } catch { $err="$_"; try { $pr.PageSetup.SlideWidth=720 } catch { $err+=" / width: $_" } }
  $res["169to43_SlideSize"]=@{ err=$err; before=$before; w=$pr.PageSetup.SlideWidth; h=$pr.PageSetup.SlideHeight; after=(shapes $s) }
} finally { $pr.Close() }
# header/footer: apply to all, not on title slide
$pr=$p.Presentations.Add(0)
try {
  $m=$pr.SlideMaster
  $s1=$pr.Slides.AddSlide(1,$m.CustomLayouts.Item(1)); $s2=$pr.Slides.AddSlide(2,$m.CustomLayouts.Item(2)); $s3=$pr.Slides.AddSlide(3,$m.CustomLayouts.Item(7))
  $res.hfDefault=@(1,2,3 | % { $h=$pr.Slides.Item($_).HeadersFooters; @{ footer=$h.Footer.Visible; num=$h.SlideNumber.Visible; date=$h.DateAndTime.Visible; shapes=$pr.Slides.Item($_).Shapes.Count } })
  $hf=$m.HeadersFooters; $hf.Footer.Visible=-1; $hf.Footer.Text="FOOT"; $hf.SlideNumber.Visible=-1; $hf.DateAndTime.Visible=-1; $hf.DateAndTime.UseFormat=-1; $hf.DisplayOnTitleSlide=0
  $res.hfAfter=@(1,2,3 | % { $sl=$pr.Slides.Item($_); $h=$sl.HeadersFooters; @{ footer=$h.Footer.Visible; num=$h.SlideNumber.Visible; date=$h.DateAndTime.Visible; dateFmt=$h.DateAndTime.Format; shapes=$sl.Shapes.Count; names=@($sl.Shapes | % { $_.Name }) -join ',' } })
  $res.hfLayoutsWithPh=@($m.CustomLayouts | % { $n=0; foreach($x in $_.Shapes){ try { if($x.PlaceholderFormat.Type -in 13,15,16){ $n++ } } catch {} }; "$($_.Name)=$n" })
  # master font change propagation
  $s2.Shapes.Item(1).TextFrame.TextRange.Text="Title two"
  $s4=$pr.Slides.AddSlide(4,$m.CustomLayouts.Item(2)); $s4.Shapes.Item(1).TextFrame.TextRange.Text="Local font"; $s4.Shapes.Item(1).TextFrame.TextRange.Font.Name="Courier New"
  $m.Shapes.Placeholders.Item(1).TextFrame.TextRange.Font.Name="Arial"
  $m.Shapes.Placeholders.Item(1).TextFrame.TextRange.Font.Color.RGB=255
  $res.masterFont=@{ layoutTitles=@($m.CustomLayouts | % { try { $_.Shapes.Placeholders.Item(1).TextFrame.TextRange.Font.Name } catch { '-' } }); slide2=$s2.Shapes.Item(1).TextFrame.TextRange.Font.Name; slide2color=$s2.Shapes.Item(1).TextFrame.TextRange.Font.Color.RGB; slide4local=$s4.Shapes.Item(1).TextFrame.TextRange.Font.Name }
  # layouts: add / rename / delete
  $nl=$m.CustomLayouts.Add($m.CustomLayouts.Count+1); $res.newLayout=@{ name=$nl.Name; shapes=@($nl.Shapes | % { $_.Name }) }
  $nl.Name="My Layout"; $res.layoutCount=$m.CustomLayouts.Count
  try { $m.CustomLayouts.Item(2).Delete(); $res.deleteUsedLayout='deleted' } catch { $res.deleteUsedLayout="refused: $_" }
  $res.layoutCountAfterDel=$m.CustomLayouts.Count
  # sections
  $sp=$pr.SectionProperties
  $i1=$sp.AddBeforeSlide(3,"Sec B")
  $res.sectionsAfterFirstAdd=@(1..$sp.Count | % { "$($sp.Name($_))@$($sp.FirstSlide($_))x$($sp.SlidesCount($_))" })
  $sp.Rename(1,"Renamed")
  $sp.Move(2,1)
  $res.sectionsAfterMove=@(1..$sp.Count | % { "$($sp.Name($_))@$($sp.FirstSlide($_))x$($sp.SlidesCount($_))" })
  $res.slideOrderAfterMove=@($pr.Slides | % { $_.SlideID })
  try { $sp.Delete(1,0) } catch { $res.sectionDeleteErr="$_" }
  $res.sectionsAfterDelete=@(1..$sp.Count | % { "$($sp.Name($_))@$($sp.FirstSlide($_))x$($sp.SlidesCount($_))" })
  # handout/notes master
  $res.handoutMasterShapes=@($pr.HandoutMaster.Shapes | % { $_.Name })
  $res.notesMasterShapes=@($pr.NotesMaster.Shapes | % { $_.Name })
  $res.notesPageSize=@{ w=$pr.PageSetup.NotesWidth; h=$pr.PageSetup.NotesHeight }
  # show settings defaults
  $ss=$pr.SlideShowSettings
  $res.showSettings=@{ loop=$ss.LoopUntilStopped; showType=$ss.ShowType; advanceMode=$ss.AdvanceMode; withNarr=$ss.ShowWithNarration; withAnim=$ss.ShowWithAnimation; rangeType=$ss.RangeType; penColor=$ss.PointerColor.RGB; presenterView=$ss.ShowPresenterView; showMediaControls=$ss.ShowMediaControls }
  # new slide inherits transition? apply-to-all
  $s2.SlideShowTransition.EntryEffect=3849
  $s5=$pr.Slides.AddSlide(5,$m.CustomLayouts.Item(1))
  $res.newSlideAfterTransition=$s5.SlideShowTransition.EntryEffect
} finally { $pr.Close() }
$res | ConvertTo-Json -Depth 6 | Set-Content -Encoding UTF8 $out
"ok"
