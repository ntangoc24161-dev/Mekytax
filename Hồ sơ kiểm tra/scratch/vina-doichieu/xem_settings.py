import sys,zipfile,re; sys.stdout.reconfigure(encoding='utf-8')
for k,p in {'VINA':r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx",'PHOI':r"D:\SECOND BRAIN\javis-os\brains\Hồ sơ kiểm tra\templates\MAUTONG HOP.docx"}.items():
    s=zipfile.ZipFile(p).read('word/settings.xml').decode('utf-8')
    tags=re.findall(r'<(w:[A-Za-z]+)',s)
    out=[];prev=None
    for t in tags:
        if t!=prev: out.append(t); prev=t
    print(k, out[:28])
