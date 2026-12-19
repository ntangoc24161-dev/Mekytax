import io
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph
P=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(P); o=io.open('fix_kemtheo.txt','w',encoding='utf-8'); done=False
for ch in d.element.body.iterchildren():
    if ch.tag.endswith('}p'):
        par=Paragraph(ch,d)
        if par.text.startswith("(Kèm theo Biên bản xác nhận số liệu"):
            for r in list(par.runs): r._element.getparent().remove(r._element)
            def run(txt):
                r=par.add_run(txt); r.italic=True; r.font.size=Pt(12); r.font.name='Times New Roman'
                r._element.rPr.rFonts.set(qn('w:eastAsia'),'Times New Roman'); return r
            def fld(name):
                f=OxmlElement('w:fldSimple'); f.set(qn('w:instr'),' MERGEFIELD %s \\* MERGEFORMAT '%name)
                rr=OxmlElement('w:r'); rpr=OxmlElement('w:rPr')
                it=OxmlElement('w:i'); rpr.append(it)
                sz=OxmlElement('w:sz'); sz.set(qn('w:val'),'24'); rpr.append(sz)
                rr.append(rpr); t=OxmlElement('w:t'); t.text=u'«%s»'%name; rr.append(t); f.append(rr)
                par._p.append(f)
            run("(Kèm theo Biên bản xác nhận số liệu ngày ")
            fld("Ngay_ket_thuc")
            run(" tại ")
            fld("Ten_NNT")
            run(")")
            done=True
            o.write("Da gan truong tron vao dong kem theo\n")
if done: d.save(P); o.write("Da luu.\n")
else: o.write("Khong thay dong.\n")
o.close()
