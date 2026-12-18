import sys
from docx import Document
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
d=Document(sys.argv[1]); ti=0
want=set(int(x) for x in sys.argv[2].split(','))
for child in d.element.body.iterchildren():
    if child.tag==W+'tbl':
        if ti in want:
            print(f"--- TBL{ti}")
            for i,tr in enumerate(child.findall(W+'tr')):
                tcs=tr.findall(W+'tc')
                print(f"  r{i} ncell={len(tcs)}: " + " || ".join("".join(n.text or '' for n in tc.iter(W+'t'))[:35] for tc in tcs))
        ti+=1
