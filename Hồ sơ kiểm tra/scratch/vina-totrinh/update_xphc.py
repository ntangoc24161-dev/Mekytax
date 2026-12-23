import io, sys, copy, docx
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
from docx.shared import Pt

VINA = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
PHOI = r"D:\SECOND BRAIN\javis-os\brains\Hồ sơ kiểm tra\templates\MAUTONG HOP.docx"
TEN = 'Công ty TNHH Vina Minh Phát'

dv = docx.Document(VINA)
dp = docx.Document(PHOI)
ps = dv.paragraphs

def set_text(p, text):
    """Giu run dau, xoa cac run con lai."""
    runs = p.runs
    assert runs, 'paragraph khong co run'
    runs[0].text = text
    for r in runs[1:]:
        r._element.getparent().remove(r._element)

# 1. Trich yeu
set_text(ps[650], 'Về việc: ban hành Quyết định xử phạt vi phạm hành chính.')
print('650 ->', ps[650].text)

# 2. Noi dung cong viec: bo "trong linh vuc thue", bo "cua" thua
t = ps[652].text
t = t.replace('vi phạm hành chính trong lĩnh vực thuế đối với', 'vi phạm hành chính đối với')
t = t.replace('của Đoàn kiểm tra của theo quyết định số', 'của Đoàn kiểm tra theo quyết định số')
set_text(ps[652], t)
print('652 ->', ps[652].text)

# 3. Can cu phap ly: thay 1 doan gop bang 1 tieu de + 7 can cu cua phoi (648..655)
anchor = ps[653]._element
src = [dp.paragraphs[i]._element for i in range(648, 656)]
prev = anchor
for el in src:
    new = copy.deepcopy(el)
    prev.addnext(new)
    prev = new
anchor.getparent().remove(anchor)
print('da thay can cu: chen', len(src), 'doan')

# doc lai sau khi doi cau truc
dv_ps = dv.paragraphs
base = 653 + len(src)   # vi tri doan "Y kien tham gia..." moi

def find(frag, start=640, end=720):
    for i in range(start, min(end, len(dv_ps))):
        if frag in dv_ps[i].text:
            return i
    raise SystemExit('khong thay: ' + frag)

i_ykien = find('Ý kiến tham gia của các đơn vị liên quan')
set_text(dv_ps[i_ykien], 'Ý kiến tham gia của các đơn vị liên quan: Không.')
print(i_ykien, '->', dv_ps[i_ykien].text)

i_dx = find('Đề xuất của cán bộ giải quyết')
set_text(dv_ps[i_dx],
    'Đề xuất của cán bộ giải quyết: Đề nghị Lãnh đạo Thuế Cơ sở 3 Thành phố Đồng Nai '
    'ban hành Quyết định xử phạt vi phạm hành chính đối với ' + TEN + '. '
    'Tổng số tiền kiến nghị (truy thu, phạt và chậm nộp): 9.054.319 đồng '
    '(chi tiết tại dự thảo Quyết định kèm theo).')
print(i_dx, '->', dv_ps[i_dx].text)

# 4. Bo nam 2026 co dinh o 3 dong dia danh - ngay thang trong khoi to trinh XPHC
fixed = 0
for i in range(i_dx, min(i_dx + 30, len(dv_ps))):
    p = dv_ps[i]
    if 'Trấn Biên, ngày' in p.text and p.text.rstrip().endswith('2026'):
        for r in p.runs:
            if '2026' in r.text:
                r.text = r.text.replace(' năm 2026', ' năm').replace('năm 2026', 'năm')
        fixed += 1
        print(i, '-> bo nam 2026:', repr(p.text))
print('so dong ngay da sua:', fixed)

# 5. Chuan font 13pt Times New Roman cho toan khoi to trinh XPHC
i_tt = find('TỜ TRÌNH LÃNH ĐẠO THUẾ CƠ SỞ 3', 640, 700)
i_end = find('THAM GIA', i_tt, i_tt + 80)
cnt = 0
for i in range(i_tt, i_end):
    for r in dv_ps[i].runs:
        if r.text.strip() == '' and r.font.size is None:
            continue
        if r.font.name != 'Times New Roman' or (r.font.size and r.font.size.pt != 13.0) or r.font.size is None:
            r.font.name = 'Times New Roman'
            r.font.size = Pt(13)
            cnt += 1
print('runs da chuan font:', cnt, '| khoi to trinh:', i_tt, '->', i_end)

dv.save(VINA)
print('DA LUU')
