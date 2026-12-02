param([string]$Path, [string]$Json, [string]$PdfDir)
# KQ2.1: thêm cột chênh lệch Phần II (GTGT) và điền KQ2_TNCN_LD2. Dùng Excel để công thức tham chiếu tự dịch.
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$d = Get-Content -LiteralPath $Json -Raw -Encoding UTF8 | ConvertFrom-Json
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($Path)
    # ---------- GTGT ----------
    $ws = $wb.Worksheets.Item('KQ2_Doi_chieu_GTGT')
    if ([string]$ws.Range('K155').Text -notlike 'CL *') {
        $ws.Range('A153:J153').UnMerge()
        [void]$ws.Range('K153:R167').Insert(-4161)
        # Phần III dịch sang phải 8 cột: cột L cũ -> T, P cũ -> X
        [void]$ws.Range('X154:X165').Copy()
        [void]$ws.Range('K154:R165').PasteSpecial(-4122)
        $ws.Range('A153:R153').Merge()
        [void]$ws.Range('J153').Copy()
        $ws.Range('K154:M154').UnMerge(); $ws.Range('N154:P154').UnMerge(); $ws.Range('Q154:R154').UnMerge()
        $ws.Range('K154').Value2 = $d.gtgt.group1; $ws.Range('K154:M154').Merge()
        $ws.Range('N154').Value2 = $d.gtgt.group2; $ws.Range('N154:P154').Merge()
        $ws.Range('Q154').Value2 = $d.gtgt.group3; $ws.Range('Q154:R154').Merge()
        $cols = 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R'
        for ($i = 0; $i -lt 8; $i++) { $ws.Range($cols[$i] + '155').Value2 = $d.gtgt.heads[$i] }
        $pairs = @(@('B', 'D'), @('B', 'F'), @('D', 'F'), @('C', 'E'), @('C', 'G'), @('E', 'G'), @('H', 'F'), @('I', 'F'))
        for ($r = 156; $r -le 165; $r++) {
            for ($i = 0; $i -lt 8; $i++) {
                $a = $pairs[$i][0] + $r; $b = $pairs[$i][1] + $r
                $cell = $ws.Range($cols[$i] + $r)
                $cell.Formula = '=IF(OR(' + $a + '="",' + $b + '=""),"",' + $a + '-' + $b + ')'
                $null = $cell
                if ($r -eq 160 -or $r -eq 165) { $cell.Font.Bold = $true; $cell.Interior.Color = $ws.Range('A' + $r).Interior.Color }
            }
        }
        $rg = $ws.Range('K156:R165')
        # định dạng điều kiện chênh lệch đã theo định dạng sao từ Phần III
        $ws.Range('A153:R165').Borders.LineStyle = 1
    }
    $xl.CalculateFull()
    $rows = @(121..125) + @(134..139) + @(148) + @(156..165)
    for ($c = 1; $c -le 36; $c++) { $ws.Columns.Item($c).ColumnWidth = 40 }
    for ($c = 1; $c -le 36; $c++) {
        $max = 0
        foreach ($r in $rows) {
            $cell = $ws.Cells.Item($r, $c)
            if ($cell.MergeCells) { continue }
            $len = ([string]$cell.Text).Length
            if ($cell.Font.Bold) { $len = [math]::Ceiling($len * 1.08) }
            if ($len -gt $max) { $max = $len }
        }
        $w = [math]::Max(11, $max + 2)
        if ($c -eq 36) { $w = 30 }
        if ($c -eq 19) { $w = 4 }
        $ws.Columns.Item($c).ColumnWidth = [math]::Min($w, 30)
    }
    $ws.Range('A154:AJ155').WrapText = $true
    $ws.Rows.Item(154).RowHeight = 30
    $ws.Rows.Item(155).RowHeight = 44

    # ---------- TNCN ----------
    $t = $wb.Worksheets.Item('KQ2_TNCN_LD2')
    $n = $d.tncn.persons.Count
    $extra = [math]::Max(0, $n - 25)
    if ($extra -gt 0 -and [string]$t.Range('A' + (77 + $extra)).Text -notlike 'T*ng c*') {
        [void]$t.Rows.Item(('76:' + (75 + $extra))).Insert()
        [void]$t.Rows.Item(75).Copy()
        [void]$t.Range(('A76:N' + (75 + $extra))).PasteSpecial(-4122)
    }
    $last3 = 51 + [math]::Max($n, 25)
    foreach ($w in $d.tncn.cells) {
        $c = $t.Range($w.ref)
        if ($w.fmt -eq '@') { $c.NumberFormat = '@' }
        if ($w.value -is [string]) { $c.Value2 = [string]$w.value } elseif ($null -ne $w.value) { $c.Formula = ([double]$w.value).ToString([Globalization.CultureInfo]::InvariantCulture) }
        $c.Font.Name = 'Times New Roman'
    }
    for ($i = 0; $i -lt [math]::Max($n, 25); $i++) {
        $r = 52 + $i
        $t.Range('H' + $r).Formula = '=IF(OR(G' + $r + '="",E' + $r + '="",E' + $r + '=0),"",G' + $r + '/E' + $r + ')'
        $t.Range('K' + $r).Formula = '=IF(D' + $r + '="","",IF(COUNTIFS($D$24:$D$48,D' + $r + ',$N$24:$N$48,"Có")>0,"Có",IF(COUNT($H$24:$H$48)=0,"Chưa đủ nguồn","Không")))'
        $t.Range('M' + $r).Formula = '=IF(D' + $r + '="","",IF(COUNTIF($D$52:$D$' + $last3 + ',D' + $r + ')>1,"Có","Không"))'
    }
    $t.Range('A52:N' + $last3).Borders.LineStyle = 1
    $t.Columns.Item('B').ColumnWidth = 28
    foreach ($col in 'C', 'D', 'F') { $t.Columns.Item($col).ColumnWidth = 17 }
    foreach ($col in 'E', 'G', 'H', 'I', 'J') { if ($t.Columns.Item($col).ColumnWidth -lt 17) { $t.Columns.Item($col).ColumnWidth = 17 } }
    $t.Columns.Item('N').ColumnWidth = 82
    $xl.CalculateFull()
    $wb.Save()

    $bad = @()
    foreach ($s in $wb.Worksheets) {
        foreach ($cell in $s.UsedRange.Cells) { if (-not $cell.EntireRow.Hidden -and ([string]$cell.Text) -match '^#') { $bad += $s.Name + '!' + $cell.Address(0, 0) + ' ' + $cell.Text } }
    }
    'o loi hoac tran so: ' + $bad.Count + ' ' + (($bad | Select-Object -First 6) -join ', ')
    foreach ($spec in 'KQ2_Tong_hop_co!A4:I23', 'KQ2_Doi_chieu_GTGT!A156:R165', 'KQ2_TNCN_LD2!A8:G9', 'KQ2_TNCN_LD2!A52:M55', 'KQ2_NCC_mua_vao!A14:F19') {
        $p = $spec.Split('!'); '--- ' + $spec
        foreach ($row in $wb.Worksheets.Item($p[0]).Range($p[1]).Rows) {
            $vals = @(); foreach ($c in $row.Cells) { $v = [string]$c.Value2; if ($v) { if ($v.Length -gt 30) { $v = $v.Substring(0, 30) }; $vals += $v } }
            if ($vals.Count) { '{0}: {1}' -f $row.Row, ($vals -join ' | ') }
        }
    }
    foreach ($name in 'KQ2_Doi_chieu_GTGT', 'KQ2_NCC_mua_vao', 'KQ2_TNCN_LD2') {
        $s = $wb.Worksheets.Item($name)
        $ps = $s.PageSetup; $ps.Orientation = 2; $ps.PaperSize = 8; $ps.Zoom = $false; $ps.FitToPagesWide = 1; $ps.FitToPagesTall = $false
        if ($name -eq 'KQ2_Doi_chieu_GTGT') { $ps.PrintArea = '$A$150:$AJ$169' }
        if ($name -eq 'KQ2_NCC_mua_vao') { $ps.PrintArea = '$A$1:$O$40' }
        $s.ExportAsFixedFormat(0, (Join-Path $PdfDir ($name + '.pdf')))
    }
    $wb.Close($false)
}
finally {
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
