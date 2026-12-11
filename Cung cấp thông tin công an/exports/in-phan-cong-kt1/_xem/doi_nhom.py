import shutil, win32com.client
X=r"I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\Bao_cao_cong_van.xlsx"
shutil.copy2(X, r"D:\HSO CONG AN FILE MD\Bao_cao_cong_van_backup_20261210_truoc_doi_nhom.xlsx")
app=win32com.client.DispatchEx("Excel.Application"); app.Visible=False; app.DisplayAlerts=False
try:
    wb=app.Workbooks.Open(X)
    assert not wb.ReadOnly, "so dang mo noi khac"
    ws=wb.Worksheets("NHAP_HO_SO")
    so=""; n13=n46=0
    for r in range(5, 960):
        so=str(ws.Cells(r,3).Value or "").strip() or so
        cur=str(ws.Cells(r,14).Value or "").strip()
        if so.startswith("13047") and cur=="Nhóm 4": ws.Cells(r,14).Value="Nhóm 3"; n13+=1
        elif so.startswith("46712") and cur=="Nhóm 1": ws.Cells(r,14).Value="Nhóm 4"; n46+=1
    print(n13,n46)
    assert (n13,n46)==(15,1)
    wb.Save(); wb.Close()
finally:
    app.Quit()
