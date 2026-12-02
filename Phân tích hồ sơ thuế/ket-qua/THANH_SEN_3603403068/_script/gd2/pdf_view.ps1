param([string]$Path,[string]$PdfDir)
$xl = New-Object -ComObject Excel.Application; $xl.Visible=$false; $xl.DisplayAlerts=$false
try {
  $wb=$xl.Workbooks.Open($Path,0,$true); $xl.CalculateFull()
  $areas=@{'KQ2_Doi_chieu_GTGT'='$A$153:$R$165';'KQ2_NCC_mua_vao'='$A$1:$O$34';'KQ2_TNCN_LD2'='$A$1:$O$95';'IN07_NCC_CanhBao'='$A$1:$K$30'}
  $bad=0
  foreach($s in $wb.Worksheets){ foreach($c in $s.UsedRange.Cells){ if(-not $c.EntireRow.Hidden -and ([string]$c.Text) -match '^#'){$bad++} } }
  'o loi hoac tran so: ' + $bad
  foreach($n in $areas.Keys){ $s=$wb.Worksheets.Item($n); $ps=$s.PageSetup; $ps.PrintArea=$areas[$n]; $ps.Orientation=2; $ps.PaperSize=8; $ps.Zoom=$false; $ps.FitToPagesWide=1; $ps.FitToPagesTall=$false; $s.ExportAsFixedFormat(0,(Join-Path $PdfDir ($n+'.pdf'))) }
  $wb.Close($false)
} finally { $xl.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }