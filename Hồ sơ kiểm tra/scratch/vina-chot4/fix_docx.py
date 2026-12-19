import sys,shutil; sys.stdout.reconfigure(encoding="utf-8")
from docx import Document
base=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN"
p=base+r"\TONG HOP.docx"
shutil.copy2(p,base+r"\TONG HOP.bak-truoc-chot-4-diem-20261218.docx")
d=Document(p)
n=0
def fix_par(par):
    global n
    for r in par.runs:
        if "Hỏe" in r.text:
            r.text=r.text.replace("Hỏe","Hòe"); n+=1
    # fallback: text split across runs
    if "Hỏe" in par.text and not any("Hòe" in r.text for r in par.runs):
        print("SPLIT RUN:",par.text[:60])
for par in d.paragraphs: fix_par(par)
for t in d.tables:
    for row in t.rows:
        for c in row.cells:
            for par in c.paragraphs: fix_par(par)
d.save(p)
print("runs fixed:",n)
d2=Document(p)
rest=[x.text for x in d2.paragraphs if "Hỏe" in x.text]
for t in d2.tables:
    for row in t.rows:
        for c in row.cells:
            if "Hỏe" in c.text: rest.append(c.text[:40])
print("remaining:",len(rest),rest)
