# Cập nhật mục lục/trường và xuất PDF bằng Word: word_update.ps1 <file.docx> [...]
param([string[]]$Files)
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
foreach ($f in $Files) {
  $d = $w.Documents.Open($f)
  $d.Fields.Update() | Out-Null
  foreach ($t in $d.TablesOfContents) { $t.Update() | Out-Null }
  foreach ($t in $d.TablesOfFigures) { $t.Update() | Out-Null }
  $d.Save()
  $pdf = [IO.Path]::ChangeExtension($f, '.pdf')
  $d.ExportAsFixedFormat($pdf, 17)
  "$([IO.Path]::GetFileName($f)) pages=$($d.ComputeStatistics(2))"
  $d.Close()
}
$w.Quit()
