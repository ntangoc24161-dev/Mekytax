import sys, docx
from docx.oxml.ns import qn
src, out = sys.argv[1], sys.argv[2]
d = docx.Document(src)
lines = []
def walk(el, depth=0):
    for child in el.iterchildren():
        tag = child.tag.split('}')[1]
        if tag == 'p':
            t = ''.join(x.text or '' for x in child.iter(qn('w:t')))
            if t.strip():
                lines.append(f"{'  '*depth}P: {t}")
        elif tag == 'tbl':
            lines.append(f"{'  '*depth}[TABLE]")
            for r in child.iter(qn('w:tr')):
                cells = []
                for c in r.iterchildren(qn('w:tc')):
                    cells.append(' / '.join(''.join(x.text or '' for x in p.iter(qn('w:t'))) for p in c.iter(qn('w:p'))).strip())
                lines.append(f"{'  '*depth}  ROW: " + ' | '.join(cells))
walk(d.element.body)
open(out, 'w', encoding='utf-8').write('\n'.join(lines))
print(len(lines))
