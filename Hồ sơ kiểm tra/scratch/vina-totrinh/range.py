import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
from docx import Document
p = sys.argv[1]; a=int(sys.argv[2]); b=int(sys.argv[3])
d = Document(p)
for i, para in enumerate(d.paragraphs):
    if i<a or i>b: continue
    print(i, '|', repr(para.text))
