# build rich.pptx, show.pptx, size43.pptx
$ErrorActionPreference='Stop'
$dir=$args[0]
$p = New-Object -ComObject PowerPoint.Application
function L($pr,$i){ $pr.SlideMaster.CustomLayouts.Item($i) }
# ---------- rich ----------
$pr = $p.Presentations.Add(0)
try {
  $s1=$pr.Slides.AddSlide(1,(L $pr 1)); $s1.Shapes.Item(1).TextFrame.TextRange.Text="Rich Deck Title"; $s1.Shapes.Item(2).TextFrame.TextRange.Text="Subtitle line"
  $s1.SlideShowTransition.EntryEffect=3849  # FadeSmoothly
  $s1.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text="Notes for slide one"
  $s2=$pr.Slides.AddSlide(2,(L $pr 2)); $s2.Shapes.Item(1).TextFrame.TextRange.Text="Bullets"
  $tr=$s2.Shapes.Item(2).TextFrame.TextRange; $tr.Text="Level one`rLevel two`rLevel three`rBack to one with link"
  $tr.Paragraphs(2).IndentLevel=2; $tr.Paragraphs(3).IndentLevel=3
  $lk=$tr.Paragraphs(4).Characters(14,4); $lk.ActionSettings(1).Hyperlink.Address="https://example.com/"
  $s2.SlideShowTransition.EntryEffect=3866 # push? set below by name
  $s2.SlideShowTransition.EntryEffect=[int][Enum]::Parse([Microsoft.Office.Interop.PowerPoint.PpEntryEffect],'ppEffectPushUp')
  $seq=$s2.TimeLine.MainSequence; $null=$seq.AddEffect($s2.Shapes.Item(2),2); $null=$seq.AddEffect($s2.Shapes.Item(1),10,0,3)
  $s2.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text="Second notes"
  $s3=$pr.Slides.AddSlide(3,(L $pr 6)); $s3.Shapes.Item(1).TextFrame.TextRange.Text="Table and fills"
  $tb=$s3.Shapes.AddTable(3,3,40,120,420,150); $tb.Name="Tbl"
  for($r=1;$r -le 3;$r++){ for($c=1;$c -le 3;$c++){ $tb.Table.Cell($r,$c).Shape.TextFrame.TextRange.Text="R${r}C${c}" } }
  $g=$s3.Shapes.AddShape(1,520,120,300,150); $g.Name="Grad"; $g.Fill.TwoColorGradient(1,1); $g.Fill.ForeColor.RGB=0x0000FF; $g.Fill.BackColor.RGB=0xFF0000
  $sd=$s3.Shapes.AddShape(9,520,320,180,120); $sd.Name="Shadowed"; $sd.Shadow.Visible=-1; $sd.Shadow.OffsetX=6; $sd.Shadow.OffsetY=6
  $s3.SlideShowTransition.EntryEffect=[int][Enum]::Parse([Microsoft.Office.Interop.PowerPoint.PpEntryEffect],'ppEffectWipeLeft')
  $null=$pr.Slides.InsertFromFile("$dir\chartsrc.pptx",3,1,1); $s4=$pr.Slides.Item(4); $s4.CustomLayout=(L $pr 6)
  $s4.SlideShowTransition.AdvanceOnTime=-1; $s4.SlideShowTransition.AdvanceTime=3
  $s5=$pr.Slides.AddSlide(5,(L $pr 6)); $s5.Shapes.Item(1).TextFrame.TextRange.Text="Picture"
  $pic=$s5.Shapes.AddPicture("$dir\pic.png",0,-1,100,120,320,240); $pic.Name="Pic1"; $pic.PictureFormat.CropLeft=10; $pic.Line.Visible=-1; $pic.Line.Weight=4
  $s6=$pr.Slides.AddSlide(6,(L $pr 7))
  $a=$s6.Shapes.AddShape(1,60,60,160,100); $a.Name="GA"; $b=$s6.Shapes.AddShape(9,240,60,120,100); $b.Name="GB"
  $grp=$s6.Shapes.Range([object[]]@("GA","GB")).Group(); $grp.Name="Group1"
  $r=$s6.Shapes.AddShape(5,420,60,200,120); $r.Name="Rot30"; $r.Rotation=30; $r.TextFrame.TextRange.Text="rotated"
  $f=$s6.Shapes.AddShape(7,660,60,200,120); $f.Name="FlipH"; $f.Flip(0); $f.TextFrame.TextRange.Text="flipped"
  $fv=$s6.Shapes.AddShape(7,660,240,200,120); $fv.Name="FlipV"; $fv.Flip(1)
  $ln=$s6.Shapes.AddLine(60,300,400,420); $ln.Name="Arrow"; $ln.Line.EndArrowheadStyle=2; $ln.Line.Weight=3
  $tx=$s6.Shapes.AddTextbox(1,60,440,500,50); $tx.Name="LinkBox"; $tx.TextFrame.TextRange.Text="Click me"; $tx.ActionSettings(1).Hyperlink.Address="https://www.microsoft.com/"
  $null=$s6.TimeLine.MainSequence.AddEffect($r, 8, 0, 1) # spin emph
  $null=$s6.TimeLine.MainSequence.AddEffect($f, 10, 0, 2)
  $s7=$pr.Slides.AddSlide(7,(L $pr 6)); $s7.Shapes.Item(1).TextFrame.TextRange.Text="Hidden slide"; $s7.SlideShowTransition.Hidden=-1
  $s8=$pr.Slides.AddSlide(8,(L $pr 4)); $s8.Shapes.Item(1).TextFrame.TextRange.Text="Two content"; $s8.Shapes.Item(2).TextFrame.TextRange.Text="Left"; $s8.Shapes.Item(3).TextFrame.TextRange.Text="Right"
  $s9=$pr.Slides.AddSlide(9,(L $pr 3)); $s9.Shapes.Item(1).TextFrame.TextRange.Text="Section header"; $s9.Shapes.Item(2).TextFrame.TextRange.Text="sub"
  $sp=$pr.SectionProperties; $null=$sp.AddBeforeSlide(1,"Intro"); $null=$sp.AddBeforeSlide(3,"Data"); $null=$sp.AddBeforeSlide(6,"Misc")
  $pr.SaveAs("$dir\rich.pptx",24)
} finally { $pr.Close() }
# ---------- show ----------
$pr = $p.Presentations.Add(0)
try {
  for($i=1;$i -le 6;$i++){ $s=$pr.Slides.AddSlide($i,(L $pr 6)); $s.Shapes.Item(1).TextFrame.TextRange.Text="S$i" }
  $s2=$pr.Slides.Item(2); $x1=$s2.Shapes.AddShape(1,100,200,200,100); $x1.Name="A1"; $x2=$s2.Shapes.AddShape(1,400,200,200,100); $x2.Name="A2"
  $null=$s2.TimeLine.MainSequence.AddEffect($x1,10); $null=$s2.TimeLine.MainSequence.AddEffect($x2,10)
  $pr.Slides.Item(3).SlideShowTransition.Hidden=-1
  $pr.SaveAs("$dir\show.pptx",24)
} finally { $pr.Close() }
# ---------- 4:3 size deck ----------
$pr = $p.Presentations.Add(0)
try {
  $pr.PageSetup.SlideSize=1  # on-screen 4:3
  $s=$pr.Slides.AddSlide(1,(L $pr 2)); $s.Shapes.Item(1).TextFrame.TextRange.Text="Size test"; $s.Shapes.Item(2).TextFrame.TextRange.Text="Body text"
  $q=$s.Shapes.AddShape(1,20,20,100,60); $q.Name="Corner"
  $c=$s.Shapes.AddShape(9,310,220,100,100); $c.Name="Center"
  $e=$s.Shapes.AddShape(1,600,440,100,80); $e.Name="Edge"
  $pr.SaveAs("$dir\size43.pptx",24)
} finally { $pr.Close() }
"built"
