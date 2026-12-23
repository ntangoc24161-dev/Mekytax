import sys, io, zipfile, re
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
from docx import Document
p = sys.argv[1]
z = zipfile.ZipFile(p)
st = z.read('word/settings.xml').decode('utf-8')
print('mailMerge:', '<w:mailMerge>' in st)
m = re.search(r'<w:query w:val="([^"]*)"', st)
print('query:', m.group(1) if m else None)
m = re.search(r'<w:activeRecord w:val="([^"]*)"', st)
print('activeRecord:', m.group(1) if m else None)
print('rels settings:', 'word/_rels/settings.xml.rels' in z.namelist())
doc = Document(p)
print('paragraphs:', len(doc.paragraphs), 'tables:', len(doc.tables))
body = z.read('word/document.xml').decode('utf-8')
print('MERGEFIELD count:', body.count('MERGEFIELD'))
