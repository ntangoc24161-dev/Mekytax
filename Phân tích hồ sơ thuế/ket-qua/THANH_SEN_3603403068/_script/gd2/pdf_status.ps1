param([string]$Path,[string]$Sheet,[string]$Pdf)
$xl = New-Object -ComObject Excel.Application; $xl.Visible=$false; $xl.DisplayAlerts=$false
try { $wb=$xl.Workbooks.Open($Path,0,$true); $xl.CalculateFull(); $s=$wb.Worksheets.Item($Sheet); $last=$s.UsedRange.Row + $s.UsedRange.Rows.Count - 1
 $start=1; for($i=1;$i -le $last;$i++){ if(([string]$s.Cells.Item($i,1).Text) -like '*NG K? THU?*' -or ([string]$s.Cells.Item($i,1).Text) -cmatch 'TR.NG TH.I '){ $start=$i; break } }
 $ps=$s.PageSetup; $ps.PrintArea=('$A${0}:$P${1}' -f $start,$last); $ps.Orientation=2; $ps.PaperSize=8; $ps.Zoom=$false; $ps.FitToPagesWide=1; $ps.FitToPagesTall=$false
 $s.ExportAsFixedFormat(0,$Pdf); 'tu dong ' + $start + ' den ' + $last; $wb.Close($false) } finally { $xl.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }