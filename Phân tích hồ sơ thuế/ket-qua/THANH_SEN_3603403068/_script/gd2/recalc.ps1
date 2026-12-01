param([string]$Path, [string[]]$Show)
# Mở bản đọc, tính lại, đếm ô lỗi và in vùng yêu cầu dạng "Sheet!A1:J20". Không lưu.
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($Path, 0, $true)
    $xl.CalculateFull()
    foreach ($ws in $wb.Worksheets) {
        $err = 0; $first = @()
        $ur = $ws.UsedRange
        foreach ($c in $ur.Cells) {
            $t = $c.Text
            if ($t -match '^#(REF|VALUE|DIV/0|NAME|N/A|NUM|NULL)') { $err++; if ($first.Count -lt 4) { $first += $c.Address(0, 0) + ' ' + $t } }
        }
        '{0}: o loi = {1} {2}' -f $ws.Name, $err, ($first -join ', ')
    }
    foreach ($spec in $Show) {
        $p = $spec.Split('!')
        '--- ' + $spec
        $rg = $wb.Worksheets.Item($p[0]).Range($p[1])
        foreach ($row in $rg.Rows) {
            $vals = @()
            foreach ($c in $row.Cells) { $v = [string]$c.Value2; if ($v) { if ($v.Length -gt 34) { $v = $v.Substring(0, 34) }; $vals += $v } }
            if ($vals.Count) { '{0}: {1}' -f $row.Row, ($vals -join ' | ') }
        }
    }
    $wb.Close($false)
}
finally {
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
