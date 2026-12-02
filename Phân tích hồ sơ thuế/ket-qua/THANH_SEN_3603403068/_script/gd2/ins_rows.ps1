param([string]$Path)
# Chen 22 dong vao Phan II cua KQ2_TNCN_LD2 bang Excel de cong thuc tham chieu tu mo rong.
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($Path)
    $t = $wb.Worksheets.Item('KQ2_TNCN_LD2')
    if ([string]$t.Range('A50').Text -like 'PH*') {
        [void]$t.Rows.Item('48:69').Insert()
        [void]$t.Rows.Item(47).Copy()
        [void]$t.Range('A48:N69').PasteSpecial(-4122)
        $wb.Save()
        'da chen 22 dong'
    }
    else { 'khong chen, A50 = ' + $t.Range('A50').Text }
    $wb.Close($false)
}
finally {
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
