import io, sys, copy, docx
from docx.oxml.ns import qn
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
from docx.shared import Pt

VINA = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
PHOI = r"D:\SECOND BRAIN\javis-os\brains\Hồ sơ kiểm tra\templates\MAUTONG HOP.docx"

VAL = {
    'Ten_NNT': 'Công ty TNHH Vina Minh Phát',
    'MST': '3602373999',
    'Ngay_ky_BBKT': '23/12/2026',
    'So_QDKT': '8229/QĐ-TCS3',
    'Ngay_QDKT': '11/12/2026',
    'Tong_phat_sinh': '9.054.319',
}

def fill_cached(p):
    """Dat lai ket qua cache cua tung MERGEFIELD trong doan theo VAL."""
    state = 0          # 0 ngoai field, 1 sau begin, 2 sau separate
    name = None
    first_result = True
    done = []
    for el in p._element.iter():
        tag = el.tag
        if tag == qn('w:fldChar'):
            t = el.get(qn('w:fldCharType'))
            if t == 'begin':
                state, name, first_result = 1, None, True
            elif t == 'separate':
                state = 2
            elif t == 'end':
                state, name = 0, None
        elif tag == qn('w:instrText') and state == 1:
            txt = (el.text or '').strip()
            if txt.startswith('MERGEFIELD'):
                name = txt.split()[1]
        elif tag == qn('w:t') and state == 2 and name:
            if first_result and name in VAL:
                el.text = VAL[name]
                done.append(name)
                first_result = False
            else:
                el.text = ''
    return done

dv = docx.Document(VINA)
dp = docx.Document(PHOI)

def find(d, frag, a, b):
    ps = d.paragraphs
    for i in range(a, min(b, len(ps))):
        if frag in ps[i].text:
            return i
    raise SystemExit('khong thay: ' + frag)

pairs = [
    ('Nội dung công việc', 647),
    ('xuất của cán bộ giải quyết', 657),
]
for frag, src_i in pairs:
    i = find(dv, frag, 645, 700)
    old = dv.paragraphs[i]._element
    new = copy.deepcopy(dp.paragraphs[src_i]._element)
    old.addnext(new)
    old.getparent().remove(old)
    p = dv.paragraphs[i]
    got = fill_cached(p)
    for r in p.runs:
        r.font.name = 'Times New Roman'
        r.font.size = Pt(13)
    print(i, 'fields:', got)
    print('   ', p.text[:200])

dv.save(VINA)
print('DA LUU')
