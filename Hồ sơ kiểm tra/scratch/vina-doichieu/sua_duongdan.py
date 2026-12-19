import sys,zipfile,shutil; sys.stdout.reconfigure(encoding='utf-8')
D=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
BAK=D.replace('.docx','.bak-truoc-sua-duong-dan-nguon-20261218.docx')
shutil.copy2(D,BAK); print("sao lưu:",BAK)
CU=r"D:\1. CONG TAC KIEM TRA"
MOI=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA"
CU_URL="D:/1.%20CONG%20TAC%20KIEM%20TRA".replace('/','\\')
MOI_URL="G:\\Other%20computers\\My%20Laptop\\1.%20CONG%20TAC%20KIEM%20TRA"
src=zipfile.ZipFile(D); items=[(i,src.read(i.filename)) for i in src.infolist()]; src.close()
out=[];n=0
for info,data in items:
    if info.filename in ('word/settings.xml','word/_rels/settings.xml.rels'):
        s=data.decode('utf-8'); before=s
        s=s.replace(CU,MOI).replace(CU_URL,MOI_URL)
        if s!=before: n+=1
        data=s.encode('utf-8')
    out.append((info,data))
tmp=D+'.tmp'
z=zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED)
for info,data in out:
    zi=zipfile.ZipInfo(info.filename,date_time=info.date_time); zi.compress_type=zipfile.ZIP_DEFLATED
    z.writestr(zi,data)
z.close(); shutil.move(tmp,D)
print("đã sửa",n,"phần")
z=zipfile.ZipFile(D)
s=z.read('word/settings.xml').decode('utf-8')
print("còn D:\\1. CONG TAC?", r"D:\1. CONG TAC KIEM TRA" in s)
i=s.find('Data Source='); print(s[i:i+140])
print(z.read('word/_rels/settings.xml.rels').decode('utf-8')[:400])
