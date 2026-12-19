import sys,zipfile,re; sys.stdout.reconfigure(encoding='utf-8')
files={
 "PHOI": r"D:\SECOND BRAIN\javis-os\brains\Hồ sơ kiểm tra\templates\MAUTONG HOP.docx",
 "VINA": r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx",
}
for tag,p in files.items():
    z=zipfile.ZipFile(p)
    s=z.read("word/settings.xml").decode("utf-8")
    for m in re.findall(r'w:connectString="([^"]*)"', s): print(tag,"CONN:",m)
    for m in re.findall(r'<w:query[^>]*w:val="([^"]*)"', s): print(tag,"QUERY:",m)
    try:
        r=z.read("word/_rels/settings.xml.rels").decode("utf-8")
        for m in re.findall(r'Target="([^"]*)"[^>]*mailMergeSource', r)+re.findall(r'Target="([^"]*)"', r): print(tag,"REL:",m)
    except KeyError: print(tag,"REL: (khong co)")
    print("-"*60)
