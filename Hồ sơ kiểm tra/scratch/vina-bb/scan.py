import sys, re
from docx import Document
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
d=Document(sys.argv[1])
pats=['78.475.200','117.712.800','13.776.004.215','10.643.637.220','8.632.787.527','11.260.000.000',
      '247.658.136','297.072.695','49.414.559','40.829.663','44.566.965','37.645.537','73.145.835',
      '7.529.107','14.629.167','14.674.144','970.731','50.502.358','49.531.627','144.281.478',
      '1.748.198.921','285.191.642','288.289.977','26.064.088','56.995.151','43.061.972','35.532.865',
      '70.903.698','70.401.340','6.500.000','quản lý kinh doanh','\\#','\\@','MERGEFIELD So_QDXPHC']
def walk(el, ctx):
    txt="".join(n.text or "" for n in el.iter(W+'t'))
    ins="".join(n.text or "" for n in el.iter(W+'instrText'))
    return txt+" ||INSTR|| "+ins
pi=ti=0
for ch in d.element.body.iterchildren():
    if ch.tag==W+'p':
        s=walk(ch,'P'); loc=f"P{pi}"; pi+=1
    elif ch.tag==W+'tbl':
        s=walk(ch,'T'); loc=f"TBL{ti}"; ti+=1
    else: continue
    hits=[p for p in pats if p in s]
    if hits: print(loc, hits, "|", s[:160].replace("\n"," "))
