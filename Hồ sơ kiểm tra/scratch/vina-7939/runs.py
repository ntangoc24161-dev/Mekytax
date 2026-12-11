import sys, docx
from docx.oxml.ns import qn
from lxml import etree
d = docx.Document(sys.argv[1])
keys = sys.argv[2:]
for i, p in enumerate(d.element.body.iter(qn('w:p'))):
    t = ''.join(x.text or '' for x in p.iter(qn('w:t')))
    if any(k in t for k in keys):
        runs = [''.join(x.text or '' for x in r.iter(qn('w:t'))) for r in p.iter(qn('w:r'))]
        ppr = p.find(qn('w:pPr'))
        print(i, 'TEXT=', t[:120])
        print('   RUNS=', runs[:8])
        print('   PPR=', etree.tostring(ppr).decode()[:400] if ppr is not None else None)
