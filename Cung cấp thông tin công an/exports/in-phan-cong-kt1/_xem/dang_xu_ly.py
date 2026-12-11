import shutil, win32com.client
X=r"I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\Bao_cao_cong_van.xlsx"
shutil.copy2(X, r"D:\HSO CONG AN FILE MD\Bao_cao_cong_van_backup_20261210_truoc_dang_xu_ly.xlsx")
rows=[911,913,915,917,920,921,923,924,925,926,928,930,931,932,937,938,941,942]
app=win32com.client.DispatchEx("Excel.Application"); app.Visible=False; app.DisplayAlerts=False
try:
    wb=app.Workbooks.Open(X); assert not wb.ReadOnly
    ws=wb.Worksheets("NHAP_HO_SO")
    for r in rows:
        assert str(ws.Cells(r,13).Value).strip()=="KT1" and str(ws.Cells(r,15).Value).strip()=="Mới" and str(ws.Cells(r,14).Value).startswith("Nhóm"), r
    for r in rows: ws.Cells(r,15).Value="Đang xử lý"
    wb.Save(); wb.Close()
finally:
    app.Quit()
