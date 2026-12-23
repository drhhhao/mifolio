$w = New-Object -ComObject Word.Application; $w.Visible = $false
try {
  $d = $w.Documents.Add()
  $keys = [ordered]@{ 'Ctrl+Shift+S'=@(83,512,256); 'Ctrl+Shift+N'=@(78,512,256); 'Ctrl+N'=@(78,512); 'Ctrl+O'=@(79,512); 'Ctrl+S'=@(83,512); 'F12'=@(123); 'Shift+F12'=@(123,256); 'Ctrl+F12'=@(123,512); 'Ctrl+Shift+F12'=@(123,512,256); 'Ctrl+P'=@(80,512); 'Ctrl+F2'=@(113,512); 'Ctrl+Alt+F2'=@(113,512,1024); 'Ctrl+W'=@(87,512); 'Ctrl+F4'=@(115,512); 'Alt+F4'=@(115,1024); 'Ctrl+F1'=@(112,512); 'Ctrl+F6'=@(117,512); 'Ctrl+Shift+F6'=@(117,512,256); 'Alt+F6'=@(117,1024); 'Ctrl+Alt+P'=@(80,512,1024); 'Ctrl+Alt+O'=@(79,512,1024); 'Ctrl+Alt+N'=@(78,512,1024); 'Ctrl+Alt+M'=@(77,512,1024); 'Ctrl+Alt+S'=@(83,512,1024); 'F10'=@(121); 'Ctrl+F10'=@(121,512); 'Ctrl+Alt+I'=@(73,512,1024); 'Ctrl+Alt+V'=@(86,512,1024); 'Ctrl+Tab'=@(9,512) }
  foreach ($k in $keys.Keys) {
    $c = $keys[$k]
    try {
      $code = 0; foreach ($v in $c) { $code += [int]$v }
      $kb = $w.FindKey($code)
      "$k`t$($kb.Command)"
    } catch { "$k`tERR $($_.Exception.Message)" }
  }
  $d.Close(0)
} finally { $w.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($w) }
