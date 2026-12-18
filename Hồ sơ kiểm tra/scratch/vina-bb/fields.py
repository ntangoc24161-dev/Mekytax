import sys
from docx import Document
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
d=Document(sys.argv[1]); pi=0
targets=set(int(x) for x in sys.argv[2].split(','))
for child in d.element.body.iterchildren():
    if child.tag==W+'p':
        if pi in targets:
            instr=[n.text for n in child.iter(W+'instrText') if n.text]
            txt="".join(n.text or "" for n in child.iter(W+'t'))
            print(f"P{pi}: TXT={txt!r}")
            print(f"     FLD={instr}")
        pi+=1
