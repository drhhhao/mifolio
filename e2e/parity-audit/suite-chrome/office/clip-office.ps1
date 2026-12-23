Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
$base = 'C:\Users\Administrator\AppData\Local\Temp\parity\suite-chrome'
$C = [System.Windows.Forms.Clipboard]
# ---- save user clipboard
$saved = @{}
$saved.formats = @($C::GetDataObject().GetFormats())
if ($C::ContainsText()) { $saved.text = $C::GetText() }
if ($C::ContainsText([System.Windows.Forms.TextDataFormat]::Html)) { $saved.html = $C::GetText([System.Windows.Forms.TextDataFormat]::Html) }
if ($C::ContainsText([System.Windows.Forms.TextDataFormat]::Rtf)) { $saved.rtf = $C::GetText([System.Windows.Forms.TextDataFormat]::Rtf) }
if ($C::ContainsImage()) { $saved.image = $C::GetImage() }
if ($C::ContainsFileDropList()) { $saved.files = $C::GetFileDropList() }
$out = [ordered]@{ savedFormats = $saved.formats }
$x = $null; $w = $null
try {
  $x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false
  $b = $x.Workbooks.Add(); $sh = $b.Worksheets.Item(1)
  $sh.Range('A1').Value2 = '名称'; $sh.Range('B1').Value2 = '数量'
  $sh.Range('A2').Value2 = '苹果'; $sh.Range('B2').Value2 = 12
  $sh.Range('A3').Value2 = '香蕉'; $sh.Range('B3').Value2 = 3.5
  $sh.Range('A1:B1').Font.Bold = $true
  $sh.Range('A1:B1').Interior.Color = 0x00FFFF
  $sh.Range('B3').NumberFormat = '0.00'
  [void]$sh.Range('A1:B3').Copy()
  Start-Sleep -Milliseconds 500
  $out.excelClipFormats = @($C::GetDataObject().GetFormats())
  $w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
  $d = $w.Documents.Add()
  $d.Range().Paste()
  $out.wordTables = $d.Tables.Count
  if ($d.Tables.Count -gt 0) {
    $t = $d.Tables.Item(1)
    $out.wordTableDims = @($t.Rows.Count, $t.Columns.Count)
    $out.wordCellB3 = $t.Cell(3,2).Range.Text
    $out.wordA1Bold = $t.Cell(1,1).Range.Font.Bold
    $out.wordA1Shading = $t.Cell(1,1).Shading.BackgroundPatternColor
    $out.wordTableStyle = "$($t.Style.NameLocal)"
    $out.wordBorders = $t.Borders.Enable
  }
  $out.wordText = $d.Range().Text
  $d.Close(0)
  # PowerPoint (shared instance: never Quit)
  $p = New-Object -ComObject PowerPoint.Application
  $pr = $p.Presentations.Add(0)
  try {
    $sl = $pr.Slides.Add(1, 12)
    [void]$sh.Range('A1:B3').Copy()
    Start-Sleep -Milliseconds 300
    $sr = $sl.Shapes.Paste()
    $shp = $sr.Item(1)
    $out.pptShapeType = $shp.Type
    $out.pptHasTable = $shp.HasTable
    if ($shp.HasTable) { $tb = $shp.Table; $out.pptTableDims = @($tb.Rows.Count, $tb.Columns.Count); $out.pptCellB3 = $tb.Cell(3,2).Shape.TextFrame.TextRange.Text; $out.pptA1Bold = $tb.Cell(1,1).Shape.TextFrame.TextRange.Font.Bold }
  } finally { $pr.Close() }
  $x.CutCopyMode = $false
  $b.Close($false)
} finally {
  if ($w) { $w.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($w) }
  if ($x) { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
  # ---- restore user clipboard
  $do = New-Object System.Windows.Forms.DataObject
  $any = $false
  if ($saved.text) { $do.SetText($saved.text); $any = $true }
  if ($saved.html) { $do.SetText($saved.html, [System.Windows.Forms.TextDataFormat]::Html); $any = $true }
  if ($saved.rtf) { $do.SetText($saved.rtf, [System.Windows.Forms.TextDataFormat]::Rtf); $any = $true }
  if ($saved.image) { $do.SetImage($saved.image); $any = $true }
  if ($saved.files) { $do.SetFileDropList($saved.files); $any = $true }
  if ($any) { $C::SetDataObject($do, $true) } else { $C::Clear() }
  $out.restoredFormats = @($C::GetDataObject().GetFormats())
}
$out | ConvertTo-Json -Depth 4 | Out-File "$base\clip-office.json" -Encoding UTF8
'ok'
