import sys, io, json
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
from docx import Document
d = Document(sys.argv[1])
out=[d.paragraphs[i].text for i in (11,12,13,14)]
print(json.dumps(out, ensure_ascii=False, indent=1))
