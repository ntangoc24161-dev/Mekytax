param([string]$Dir)
$xl = New-Object -ComObject Excel.Application; $xl.Visible=$false; $xl.DisplayAlerts=$false
try { foreach($f in Get-ChildItem -LiteralPath $Dir -Filter 'b_*.xlsx'){ try { $wb=$xl.Workbooks.Open($f.FullName,0,$true); 'MO DUOC  ' + $f.Name; $wb.Close($false) } catch { 'KHONG    ' + $f.Name } } }
finally { $xl.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }