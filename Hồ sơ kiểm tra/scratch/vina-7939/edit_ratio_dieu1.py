import sys, copy, docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

path = sys.argv[1]
d = docx.Document(path)

def ptext(p):
    return ''.join(x.text or '' for x in p.iter(qn('w:t')))

def set_text(p, text):
    rpr = None
    for r in p.iter(qn('w:r')):
        if r.find(qn('w:t')) is not None and r.find(qn('w:rPr')) is not None:
            rpr = copy.deepcopy(r.find(qn('w:rPr')))
            break
    for r in list(p.findall(qn('w:r'))):
        p.remove(r)
    r = OxmlElement('w:r')
    if rpr is not None:
        r.append(rpr)
    t = OxmlElement('w:t')
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    t.text = text
    r.append(t)
    p.append(r)

paras = list(d.element.body.iter(qn('w:p')))
counts = {'dieu1': 0, 'giavon_only': 0, 'giavon_cpqlkd': 0}
for p in paras:
    t = ptext(p).strip()
    if t == 'Chi phí quản lý kinh doanh; Chi phí tài chính':
        counts['dieu1'] += 1
        set_text(p, '- Chi phí quản lý kinh doanh;')
        new = copy.deepcopy(p)
        set_text(new, '- Chi phí tài chính.')
        p.addnext(new)
    elif t.startswith('- Tỷ lệ giá vốn hàng bán trên doanh thu'):
        counts['giavon_only'] += 1
        p.getparent().remove(p)
    elif t.startswith('- Tỷ lệ giá vốn hàng bán và chi phí quản lý'):
        counts['giavon_cpqlkd'] += 1
        set_text(p, '- Tỷ lệ chi phí quản lý kinh doanh trên doanh thu biến động không đều qua các năm, không tương ứng biến động doanh thu.')
print(counts)
d.save(sys.argv[2])
