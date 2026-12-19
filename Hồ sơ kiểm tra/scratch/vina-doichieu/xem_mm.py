import sys,zipfile,re; sys.stdout.reconfigure(encoding='utf-8')
docs={
 'VINA':r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx",
 'PHOI':r"D:\SECOND BRAIN\javis-os\brains\Hồ sơ kiểm tra\templates\MAUTONG HOP.docx",
}
for k,p in docs.items():
    print("="*25,k)
    z=zipfile.ZipFile(p)
    names=z.namelist()
    print("settings.xml.rels:", 'word/_rels/settings.xml.rels' in names)
    s=z.read('word/settings.xml').decode('utf-8')
    m=re.search(r'<w:mailMerge>.*?</w:mailMerge>',s,re.S)
    print("mailMerge:", m.group(0) if m else None)
    if 'word/_rels/settings.xml.rels' in names:
        print("RELS:",z.read('word/_rels/settings.xml.rels').decode('utf-8'))
