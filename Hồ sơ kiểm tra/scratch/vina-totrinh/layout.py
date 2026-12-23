import sys, io, copy
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
from docx import Document
VINA = sys.argv[1]
d = Document(VINA)
ps = d.paragraphs
# 1. them 1 dong trong khoi CAN BO DE XUAT cho du 4 dong nhu phoi
assert ps[20].text.strip() == 'CÁN BỘ ĐỀ XUẤT', ps[20].text
assert ps[24].text.strip() == 'Nguyễn Thị Ánh Ngọc', ps[24].text
blank = copy.deepcopy(ps[23]._p)
ps[23]._p.addnext(blank)
# 2. ngat trang truoc khoi y kien To Kiem tra
d2 = Document(VINA) if False else d
ps = d.paragraphs
tgt = None
for p in ps[20:32]:
    if p.text.strip().startswith('Ý kiến của lãnh đạo Tổ Kiểm tra'):
        tgt = p; break
assert tgt is not None
tgt.paragraph_format.page_break_before = True
d.save(VINA)
print('ok')
