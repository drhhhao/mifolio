. "$PSScriptRoot\common.ps1"
$x = New-Excel
try { $wb = $x.Workbooks.Add(); while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item(2).Delete() }; $wb.SaveAs("$Tmp\blank.xlsx", 51); $wb.Close($false); "ok" } finally { Close-Excel $x }
