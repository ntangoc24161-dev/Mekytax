import sys,zipfile; sys.stdout.reconfigure(encoding='utf-8')
from xml.dom.minidom import parseString
from docx import Document
P=r"D:\SECOND BRAIN\javis-os\brains\Hồ sơ kiểm tra\templates\MAUTONG HOP.docx"
z=zipfile.ZipFile(P)
bad=z.testzip(); print("zip hỏng:",bad)
for n in ('word/settings.xml','word/_rels/settings.xml.rels','word/document.xml'):
    parseString(z.read(n)); print("XML hợp lệ:",n)
s=z.read('word/settings.xml').decode('utf-8')
i=s.find('<w:mailMerge'); print("mailMerge tại vị trí",i)
print(s[i:i+220])
d=Document(P)
print("đoạn:",len(d.paragraphs),"bảng:",len(d.tables))
import re
fl=re.findall(r'MERGEFIELD\s+(\w+)', z.read('word/document.xml').decode('utf-8'))
print("số trường trộn:",len(fl),"| tên khác nhau:",len(set(fl)))
