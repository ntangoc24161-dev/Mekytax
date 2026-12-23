import io, sys, docx
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
VINA = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
PHOI = r"D:\SECOND BRAIN\javis-os\brains\Hồ sơ kiểm tra\templates\MAUTONG HOP.docx"
def dump(tag, path, a, b):
    d = docx.Document(path)
    print('='*25, tag)
    for i in range(a, min(b, len(d.paragraphs))):
        p = d.paragraphs[i]
        szs = set()
        fonts = set()
        for r in p.runs:
            szs.add(r.font.size.pt if r.font.size else None)
            fonts.add(r.font.name)
        pb = 'PB' if p.paragraph_format.page_break_before else '  '
        print(f"{i:4d} {pb} [{','.join(str(x) for x in sorted(szs, key=str))}|{','.join(str(x) for x in sorted(fonts, key=str))}] {p.text.strip()[:150]}")
dump('VINA', VINA, 640, 700)
dump('PHOI', PHOI, 635, 695)
