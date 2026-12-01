param([string]$Path, [string]$Pdf)
# Chỉnh cỡ chữ, độ rộng cột, chiều cao dòng của KQ2_Doi_chieu_GTGT để không mất chữ; xuất PDF để xem.
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($Path)
    $ws = $wb.Worksheets.Item('KQ2_Doi_chieu_GTGT')
    $xl.CalculateFull()
    $lastCol = 28   # AB
    $ws.Range('A5:AB169').Font.Size = 10

    # Độ rộng cột theo dữ liệu hiển thị (bỏ dòng ẩn, ô gộp, cột ghi chú)
    $rows = @(121..125) + @(134..139) + @(148) + @(156..165)
    for ($c = 1; $c -le $lastCol; $c++) { $ws.Columns.Item($c).ColumnWidth = 40 }
    for ($c = 1; $c -le $lastCol; $c++) {
        $max = 0
        foreach ($r in $rows) {
            $cell = $ws.Cells.Item($r, $c)
            if ($cell.MergeCells) { continue }
            $len = ([string]$cell.Text).Length
            if ($cell.Font.Bold) { $len = [math]::Ceiling($len * 1.08) }
            if ($len -gt $max) { $max = $len }
        }
        $w = [math]::Max(9, $max + 2)
        if ($c -eq 1) { $w = [math]::Max(11, $w) }
        if ($c -eq $lastCol) { $w = 30 }
        $ws.Columns.Item($c).ColumnWidth = [math]::Min($w, 30)
    }

    # Số không xuống dòng; tiêu đề xuống dòng
    foreach ($a in 'A9:AB149', 'A156:AA167') { $ws.Range($a).WrapText = $false }
    $ws.Range('AB156:AB167').WrapText = $true
    foreach ($a in 'A7:R8', 'A154:AB155') {
        $rg = $ws.Range($a); $rg.WrapText = $true; $rg.VerticalAlignment = -4108; $rg.HorizontalAlignment = -4108
    }

    # Chiều cao dòng: ước theo số ký tự trên bề rộng ô (kể cả ô gộp)
    function Fit-Rows([int[]]$list) {
        foreach ($r in $list) {
            if ($ws.Rows.Item($r).Hidden) { continue }
            $lines = 1; $size = 10
            for ($c = 1; $c -le $lastCol; $c++) {
                $cell = $ws.Cells.Item($r, $c)
                $text = [string]$cell.Text
                if (-not $text) { continue }
                $area = $cell.MergeArea
                if ($area.Row -ne $r -or $area.Column -ne $c) { continue }
                $width = 0
                foreach ($col in $area.Columns) { $width += $col.ColumnWidth }
                $s = [double]$cell.Font.Size
                $chars = [math]::Max(1, [math]::Floor($width * 10.5 / $s) - 1)
                $n = 0
                foreach ($part in $text.Split("`n")) { $n += [math]::Max(1, [math]::Ceiling($part.Length / $chars)) }
                if ($area.Rows.Count -gt 1) { $n = [math]::Ceiling($n / $area.Rows.Count) }
                if ($n -gt $lines) { $lines = $n; $size = $s }
                if ($s -gt $size -and $n -eq $lines) { $size = $s }
            }
            $ws.Rows.Item($r).RowHeight = [math]::Min(409, [math]::Max(15, $lines * ($size * 1.38) + 3))
        }
    }
    Fit-Rows (@(1..8) + @(150..155) + @(169))
    foreach ($r in @(121..125) + @(134..139) + @(148) + @(156..167)) { $ws.Rows.Item($r).RowHeight = 15.75 }
    $wb.Save()

    # Kiểm tra ô bị tràn số (####)
    $bad = @()
    foreach ($cell in $ws.UsedRange.Cells) {
        if (-not $cell.EntireRow.Hidden -and ([string]$cell.Text) -match '^#') { $bad += $cell.Address(0, 0) + ' ' + $cell.Text }
    }
    'o bi tran so hoac loi: ' + $bad.Count + ' ' + (($bad | Select-Object -First 6) -join ', ')

    $ps = $ws.PageSetup
    $ps.PrintArea = '$A$1:$AB$169'
    $ps.Orientation = 2
    $ps.PaperSize = 8
    $ps.Zoom = $false
    $ps.FitToPagesWide = 1
    $ps.FitToPagesTall = $false
    $ws.ExportAsFixedFormat(0, $Pdf)
    $wb.Close($false)   # không lưu thiết lập in
}
finally {
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
