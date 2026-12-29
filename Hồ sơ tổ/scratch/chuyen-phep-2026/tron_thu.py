# Cho Word tron thu phoi, luu ban gop + PDF. Doi so: <thu muc xuat>
import sys, os, win32com.client, pythoncom
sys.stdout.reconfigure(encoding="utf-8")
OUT = os.path.abspath(sys.argv[1])
phoi = os.path.join(OUT, "02_Don_chuyen_phep_2026_KT1_MailMerge.docx")
xlsx = os.path.join(OUT, "01_DS_chuyen_phep_2026_KT1.xlsx")
gop = os.path.join(OUT, "03_Don_chuyen_phep_2026_KT1_DA_GOP.docx")
pdf = os.path.join(sys.argv[2], "03_DA_GOP_preview.pdf")
pythoncom.CoInitialize()
w = win32com.client.DispatchEx("Word.Application")
w.Visible = False; w.DisplayAlerts = 0
try:
    d = w.Documents.Open(phoi, ReadOnly=True, AddToRecentFiles=False)
    mm = d.MailMerge
    print("da mo", flush=True); print("state khi mo:", mm.State, "| fields:", mm.Fields.Count)
    if mm.State != 2:
        mm.OpenDataSource(Name=xlsx, ConfirmConversions=False, ReadOnly=True, LinkToSource=True,
                          SQLStatement="SELECT * FROM `MailMerge$`")
    print("so ban ghi:", mm.DataSource.RecordCount)
    mm.Destination = 0  # wdSendToNewDocument
    mm.SuppressBlankLines = True
    mm.Execute(Pause=False)
    r = w.ActiveDocument
    print("trang ban gop:", r.ComputeStatistics(2))
    r.SaveAs2(gop, FileFormat=16)
    r.ExportAsFixedFormat(pdf, 17)
    r.Close(False)
    d.Close(False)
finally:
    w.Quit()
print("OK")
