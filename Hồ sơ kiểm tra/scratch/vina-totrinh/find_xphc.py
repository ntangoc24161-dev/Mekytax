import io, sys, docx
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
VINA = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
PHOI = r"D:\SECOND BRAIN\javis-os\brains\Hồ sơ kiểm tra\templates\MAUTONG HOP.docx"
for tag, path in (('VINA', VINA), ('PHOI', PHOI)):
    d = docx.Document(path)
    print('='*20, tag, len(d.paragraphs), 'paragraphs')
    for i, p in enumerate(d.paragraphs):
        t = p.text.strip()
        if 'TỜ TRÌNH' in t.upper() or 'TO TRINH' in t.upper():
            print(i, '|', t[:120])
