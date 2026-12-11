from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
p_='G:/Other computers/My Laptop/1. CONG TAC KIEM TRA/1- KIEM TRA/1. KIEM TRA TAI TRU SO NNT/2026/1. TD/18. THANH THANH PHUONG_3600840461/0. BIEN BAN/TONG HOP.docx'
d=Document(p_); body=d.element.body
txt=lambda e:''.join(t.text or '' for t in e.iter(qn('w:t'))).strip()
# Dieu 1: tab truoc ngat dong de khong gian chu
for br in body.iter(qn('w:br')):
    prev=br.getprevious()
    if br.get(qn('w:type')) is None and prev is not None and (prev.text or '').startswith('- Chi ph') and prev.getprevious() is not None:
        br.addprevious(OxmlElement('w:tab'))
# To trinh trang 1: bot 1 dong trong truoc ten nguoi ky
ps=list(body.iter(qn('w:p'))); done=0
for i,p in enumerate(ps[:80]):
    if txt(p) in ('Nguyễn Thị Ánh Ngọc','Nguyễn Trường Giang') and done<2:
        for q in ps[i-1:i-4:-1]:
            if not txt(q) and not q.findall('.//'+qn('w:drawing')) and not q.findall('.//'+qn('w:pict')) and not q.findall('.//'+qn('w:sectPr')) and not q.findall('.//'+qn('w:fldChar')) and not (q.getparent().tag==qn('w:tc') and len(q.getparent().findall(qn('w:p')))<2):
                q.getparent().remove(q); done+=1; break
print('removed',done)
d.save(p_)
