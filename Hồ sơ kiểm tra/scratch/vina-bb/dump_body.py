import sys
from docx import Document
d = Document(sys.argv[1])
body = d.element.body
import re
pi = 0; ti = 0
a = int(sys.argv[2]); b = int(sys.argv[3])
for child in body.iterchildren():
    tag = child.tag.split('}')[1]
    if tag == 'p':
        txt = "".join(n.text or "" for n in child.iter() if n.tag.endswith('}t'))
        if a <= pi <= b:
            print(f"P{pi}: {txt}")
        pi += 1
    elif tag == 'tbl':
        rows = []
        for tr in child.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tr'):
            cells = []
            for tc in tr.findall('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tc'):
                cells.append(" ".join("".join(n.text or "" for n in p.iter() if n.tag.endswith('}t')) for p in tc.findall('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p')).strip())
            rows.append(cells)
        if a <= pi <= b:
            print(f"=== TBL{ti} (sau P{pi-1}) {len(rows)}x{len(rows[0]) if rows else 0}")
            for r in rows[:30]:
                print("   | " + " | ".join(x[:40] for x in r))
        ti += 1
