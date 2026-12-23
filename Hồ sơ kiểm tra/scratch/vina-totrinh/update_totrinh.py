import sys, io, copy
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn

VINA = sys.argv[1]
PHOI = sys.argv[2]

dv = Document(VINA)
dp = Document(PHOI)

ps = dv.paragraphs
# sanity check
assert ps[9].text.startswith('Căn cứ Quyết định số 1412'), ps[9].text[:40]
assert ps[10].text.startswith('Căn cứ Luật Quản lý thuế'), ps[10].text[:40]
assert ps[11].text.startswith('Căn cứ Quyết định số 4342'), ps[11].text[:40]
assert ps[12].text.startswith('- Ý kiến tham gia'), ps[12].text[:40]

el_1412 = ps[9]._p
el_luat = ps[10]._p
el_4342 = ps[11]._p

# 1. dua 4342 len ngay sau 1412 (cung nhom quyet dinh ke hoach)
el_1412.addnext(el_4342)

# 2. chen 4 can cu moi tu phoi, ngay sau Luat QLT
new_src = [dp.paragraphs[i]._p for i in (11, 12, 13, 14)]
for src in reversed(new_src):
    el_luat.addnext(copy.deepcopy(src))

# 3. chuan hoa font 13pt Times New Roman cho khoi than to trinh
dv_ps = dv.paragraphs
for i in range(5, 20):
    p = dv_ps[i]
    if not p.text.strip():
        continue
    if p.text.strip().startswith('Trấn Biên'):
        break
    for r in p.runs:
        r.font.size = Pt(13)
        rPr = r._element.get_or_add_rPr()
        rf = rPr.find(qn('w:rFonts'))
        if rf is None:
            rf = rPr.makeelement(qn('w:rFonts'), {})
            rPr.insert(0, rf)
        for a in ('w:ascii', 'w:hAnsi', 'w:cs'):
            rf.set(qn(a), 'Times New Roman')

# 4. Doi thue -> To Kiem tra
fixed = 0
for p in dv.paragraphs:
    if 'lãnh đạo Đội thuế' in p.text:
        for r in p.runs:
            if 'Đội thuế' in r.text:
                r.text = r.text.replace('Đội thuế', 'Tổ Kiểm tra')
                fixed += 1
        if 'Đội thuế' in p.text:
            # nam rai nhieu run -> gop ve run dau
            full = p.text.replace('Đội thuế', 'Tổ Kiểm tra')
            for r in p.runs[1:]:
                r.text = ''
            p.runs[0].text = full
            fixed += 1
print('doi Doi thue ->', fixed)

dv.save(VINA)
print('saved')
