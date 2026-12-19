# -*- coding: utf-8 -*-
import io
from docx import Document
P = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d = Document(P)
o = io.open("scratch/vina-bangke/tonghop.txt", "w", encoding="utf-8")
ti = 0
for i, blk in enumerate(d.element.body.iterchildren()):
    tag = blk.tag.split('}')[-1]
    o.write("[%d] <%s>\n" % (i, tag))
o.write("\n===== PARAGRAPHS =====\n")
for i, p in enumerate(d.paragraphs):
    t = p.text.strip()
    if t:
        o.write("P%d: %s\n" % (i, t))
o.write("\n===== TABLES =====\n")
for ti, tb in enumerate(d.tables):
    o.write("--- T%d (%dx%d)\n" % (ti, len(tb.rows), len(tb.columns)))
    for ri, row in enumerate(tb.rows):
        cells = [c.text.strip().replace("\n", " | ") for c in row.cells]
        o.write("  r%d: %s\n" % (ri, " || ".join(cells)))
o.close()
print("OK")
