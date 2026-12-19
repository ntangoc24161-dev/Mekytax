import sys; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
P=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(P); ps=d.paragraphs
print("--- P723..P742 ---")
for i in range(723,743):
    t=ps[i].text.strip()
    if t: print(f"P{i}: {t[:110]}")
print("\n--- the thuc trong khoi xac minh (P727 tro di) ---")
import re
hits={"TCS3-KTr1":0,"nam trong":0,"o check":0,"mau khac den":[]}
ns='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
def scan(el,tag):
    for r in el.findall(f'.//{ns}r'):
        for sym in r.findall(f'{ns}sym'):
            if sym.get(f'{ns}font')=='Wingdings': hits["o check"]+=1
        for c in r.findall(f'.//{ns}color'):
            v=c.get(f'{ns}val')
            if v and v.lower() not in ('000000','auto'): hits["mau khac den"].append((tag,v))
for i in range(727,len(ps)):
    t=ps[i].text
    if 'TCS3-KTr1' in t: hits["TCS3-KTr1"]+=1
    if re.search(r'năm\s{3,}', t) or 'năm       ' in t: hits["nam trong"]+=1
    scan(ps[i]._p,f"P{i}")
for ti in range(45,len(d.tables)):
    for row in d.tables[ti].rows:
        for c in row.cells:
            for p in c.paragraphs:
                t=p.text
                if 'TCS3-KTr1' in t: hits["TCS3-KTr1"]+=1
                if re.search(r'năm\s{3,}', t): hits["nam trong"]+=1
                scan(p._p,f"T{ti}")
print(hits["TCS3-KTr1"],"cho ky hieu TCS3-KTr1")
print(hits["nam trong"],"cho 'nam' de trong")
print(hits["o check"],"o check Wingdings")
print("mau chu khac den:",len(hits["mau khac den"]), hits["mau khac den"][:5])
print("\n--- cac dong 'Số:' trong khoi ---")
for i in range(727,len(ps)):
    t=ps[i].text.strip()
    if t.startswith('Số:'): print(f"P{i}: {t!r}")
for ti in range(45,len(d.tables)):
    for ri,row in enumerate(d.tables[ti].rows):
        for ci,c in enumerate(row.cells):
            if c.text.strip().startswith('Số:'): print(f"T{ti}r{ri}c{ci}: {c.text.strip()!r}")
