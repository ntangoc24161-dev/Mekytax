import io, sys, docx
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
VINA = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d = docx.Document(VINA)
ps = d.paragraphs
changed = 0
for i in (663, 670, 679):
    p = ps[i]
    print(i, 'runs truoc:', [r.text for r in p.runs])
    for r in p.runs:
        if '2026' in r.text:
            r.text = r.text.replace('2026', '')
            changed += 1
    print(i, 'sau  :', repr(p.text))
if changed:
    d.save(VINA)
    print('DA LUU, so run sua:', changed)
else:
    print('khong co gi de sua')
