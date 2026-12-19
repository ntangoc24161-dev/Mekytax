import sys; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\18. THANH THANH PHUONG_3600840461\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
for ti in (57,59,60,62,63,64,65,66):
    t=d.tables[ti]
    print(f"=========== BANG {ti}: {len(t.rows)}x{len(t.columns)}")
    for ri,row in enumerate(t.rows):
        cells=[c.text.strip().replace("\n"," / ") for c in row.cells]
        print(f"  r{ri}: " + " || ".join(x[:58] for x in cells))
