$src = (Get-ChildItem "G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\18. THANH THANH PHUONG_3600840461\0. BIEN BAN\TONG HOP.docx").FullName
$tmp = "$env:TEMP\ttp_check"; New-Item -ItemType Directory -Force $tmp | Out-Null
Add-Type -A System.IO.Compression.FileSystem
Copy-Item $src "$tmp\t.docx" -Force
$z=[IO.Compression.ZipFile]::Open("$tmp\t.docx",'Update'); $e=$z.GetEntry('word/settings.xml')
$r=New-Object IO.StreamReader($e.Open()); $s=$r.ReadToEnd(); $r.Close(); $e.Delete()
$s=[regex]::Replace($s,'(?s)<w:mailMerge>.*?</w:mailMerge>','')
$w=New-Object IO.StreamWriter($z.CreateEntry('word/settings.xml').Open()); $w.Write($s); $w.Close(); $z.Dispose()
$app=New-Object -ComObject Word.Application; $app.Visible=$false; $app.DisplayAlerts=0
$d=$app.Documents.Open("$tmp\t.docx",$false,$true)
"pages " + $d.ComputeStatistics(2)
$d.ExportAsFixedFormat("$tmp\t.pdf",17)
$d.Close($false); $app.Quit()
