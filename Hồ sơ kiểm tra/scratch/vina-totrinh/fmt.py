import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
from docx import Document
from docx.shared import Pt
p = sys.argv[1]; a=int(sys.argv[2]); b=int(sys.argv[3])
d = Document(p)
for i, para in enumerate(d.paragraphs):
    if i<a or i>b: continue
    pf = para.paragraph_format
    print(f"--- {i} style={para.style.name} align={para.alignment} first={pf.first_line_indent} left={pf.left_indent} before={pf.space_before} after={pf.space_after} ls={pf.line_spacing}")
    for r in para.runs:
        print("    run:", repr(r.text[:60]), r.font.name, r.font.size, r.bold, r.italic)
