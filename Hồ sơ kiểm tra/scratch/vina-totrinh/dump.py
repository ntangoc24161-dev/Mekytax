import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
from docx import Document
p = sys.argv[1]
kw = sys.argv[2] if len(sys.argv)>2 else None
d = Document(p)
for i, para in enumerate(d.paragraphs):
    t = para.text.strip()
    if not t: continue
    if kw and kw.lower() not in t.lower(): continue
    print(i, '|', t[:200])
