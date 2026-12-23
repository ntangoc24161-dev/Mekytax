import io, sys, docx
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
VINA = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
PHOI = r"D:\SECOND BRAIN\javis-os\brains\Hồ sơ kiểm tra\templates\MAUTONG HOP.docx"
for tag, path, rng in (('VINA', VINA, range(0,30)), ('PHOI', PHOI, range(0,30))):
    d = docx.Document(path)
    print('==', tag)
    for i in rng:
        t = d.paragraphs[i].text.strip()
        if 'ngày' in t and 'tháng' in t: print(i, '>>', t)
