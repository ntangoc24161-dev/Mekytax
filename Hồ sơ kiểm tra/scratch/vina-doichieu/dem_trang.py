import sys,os,re,shutil,zipfile,tempfile; sys.stdout.reconfigure(encoding='utf-8')
SRC=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
tmp=os.path.join(tempfile.gettempdir(),"vina_demtrang.docx")
zi=zipfile.ZipFile(SRC); names=zi.namelist()
zo=zipfile.ZipFile(tmp,"w",zipfile.ZIP_DEFLATED)
for n in names:
    data=zi.read(n)
    if n=="word/settings.xml":
        s=data.decode("utf-8")
        s=re.sub(r"<w:mailMerge>.*?</w:mailMerge>","",s,flags=re.S)
        data=s.encode("utf-8")
    zo.writestr(n,data)
zo.close(); zi.close()
import win32com.client as w
app=w.Dispatch("Word.Application"); app.Visible=False; app.DisplayAlerts=0
d=app.Documents.Open(tmp,ReadOnly=True,AddToRecentFiles=False)
d.Repaginate()
print("TONG SO TRANG:",d.ComputeStatistics(2))
marks=["V/v: Cam kết doanh thu","BIÊN BẢN LÀM VIỆC","V/v: Hỗ trợ cung cấp thông tin","TỜ TRÌNH LÃNH ĐẠO THUẾ CƠ SỞ"]
for i in range(1,d.Paragraphs.Count+1):
    t=d.Paragraphs(i).Range.Text.strip()
    for m in marks:
        if m in t and len(t)<100:
            print(f"  trang {d.Paragraphs(i).Range.Information(3)}: {t[:70]}")
d.Close(False); app.Quit()
