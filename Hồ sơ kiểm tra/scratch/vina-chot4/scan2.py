import sys; sys.stdout.reconfigure(encoding="utf-8")
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
import re
pat=re.compile(r"(tài chính|lãi vay|chi phí lãi)",re.I)
datepat=re.compile(r"(ngày\s*[\.…]{2,}|tháng\s*[\.…]{2,}|năm\s*[\.…]{2,}|Hôm nay|hồi\s+\d|giờ\s)",re.I)
for i,par in enumerate(d.paragraphs):
    t=par.text
    if pat.search(t) and ("nguyên nhân" in t.lower() or "không phục vụ" in t.lower() or "loại" in t.lower() or "hạch toán" in t.lower()):
        print("CPTC P%d: %s"%(i,t.strip()[:260]));print()
print("====== NGAY ======")
for i,par in enumerate(d.paragraphs):
    if datepat.search(par.text): print("P%d: %s"%(i,par.text.strip()[:160]))
