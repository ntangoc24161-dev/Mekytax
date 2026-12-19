import sys; sys.stdout.reconfigure(encoding='utf-8')
import win32com.client as w
PHOI=r"D:\SECOND BRAIN\javis-os\brains\Hồ sơ kiểm tra\templates\MAUTONG HOP.docx"
SO=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
app=w.gencache.EnsureDispatch('Word.Application')
app.Visible=False; app.DisplayAlerts=0
doc=app.Documents.Open(PHOI, ConfirmConversions=False, ReadOnly=False, AddToRecentFiles=False)
mm=doc.MailMerge
mm.MainDocumentType=0  # wdFormLetters
mm.OpenDataSource(Name=SO, ConfirmConversions=False, ReadOnly=True, LinkToSource=True,
    AddToRecentFiles=False,
    Connection="Provider=Microsoft.ACE.OLEDB.12.0;User ID=Admin;Data Source="+SO+";Mode=Read;Extended Properties=\"HDR=YES;IMEX=1;\"",
    SQLStatement="SELECT * FROM `'01_DA_BAN_HANH$'`",
    SubType=8)
print("RecordCount:", mm.DataSource.RecordCount)
mm.ViewMailMergeFieldCodes=True
mm.DataSource.ActiveRecord=1
doc.Save()
doc.Close(0)
app.Quit()
print("Đã nhúng xong")
