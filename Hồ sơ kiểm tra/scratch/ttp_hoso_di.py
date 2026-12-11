import zipfile,re,copy,os,glob,datetime,openpyxl
from lxml import etree
R=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT"
CASE=R+r"\2026\1. TD\18. THANH THANH PHUONG_3600840461\0. BIEN BAN"
OUT=CASE+r"\TONG HOP.docx"; assert not os.path.exists(OUT)
PNT=R+r"\2026\1. TD\17. PHUC NGUYEN TIEN_3603698904\0. BIEN BAN\TONG HOP.docx"
wb=openpyxl.load_workbook(R+r"\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm",data_only=True,read_only=True)
rows=list(wb['01_DA_BAN_HANH'].iter_rows(values_only=True))
row=dict(zip(rows[0],rows[23])); assert str(row['MST']).startswith('3600840461')
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
def q(t): return '{%s}%s'%(W,t)
def val(n):
    v=row.get(n)
    if v is None or v=='':
        if n in('So_QDKT','So_QDGS','So_QDXPHC'): return '          '
        if n.startswith('Ngay_') and n[-2:] in('dd','MM'): return '....'
        if n.endswith('yyyy'): return '....'
        if n.startswith('Ngay_'): return '..../..../....'
        return '..........'
    if isinstance(v,datetime.datetime): return v.strftime('%d/%m/%Y')
    if isinstance(v,float) and v.is_integer(): v=int(v)
    return str(v)
def set_text(t,s):
    t.text=s; t.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
def fill(root):
    stack=[];n=0
    for el in list(root.iter(q('fldChar'),q('instrText'),q('t'))):
        if el.tag==q('fldChar'):
            k=el.get(q('fldCharType'))
            if k=='begin': stack.append({'i':'','r':[],'s':False})
            elif k=='separate': stack[-1]['s']=True
            else:
                f=stack.pop(); m=re.match(r'\s*MERGEFIELD\s+"?([^\s"\\]+)',f['i'])
                if m:
                    name=m.group(1); assert name in row,name; assert f['r'],name
                    set_text(f['r'][0],val(name))
                    for t in f['r'][1:]: t.text=''
                    n+=1
                    if name=='Noi_dung_KT':
                        p=next(el.iterancestors(q('p')))
                        ptxt=''.join(x.text or '' for x in p.iter(q('t'))).strip()
                        if ptxt==val(name):
                            items=[x.strip() for x in val(name).split(';')]
                            t=f['r'][0]; set_text(t,'- '+items[0]+';')
                            last=t
                            for j,it in enumerate(items[1:],1):
                                br=etree.Element(q('br')); nt=etree.Element(q('t'))
                                set_text(nt,'- '+it+(';' if j<len(items)-1 else '.'))
                                last.addnext(br); br.addnext(nt); last=nt
        elif stack:
            if el.tag==q('instrText'): stack[-1]['i']+=el.text or ''
            elif stack[-1]['s']: stack[-1]['r'].append(el)
    return n
def text(p): return ''.join(x.text or '' for x in p.iter(q('t')))
def retext(p,s):
    runs=[r for r in p.iter(q('r')) if r.find(q('t')) is not None]
    nr=copy.deepcopy(runs[0])
    for c in list(nr):
        if c.tag!=q('rPr'): nr.remove(c)
    t=etree.SubElement(nr,q('t')); set_text(t,s)
    for c in list(p):
        if c.tag!=q('pPr'): p.remove(c)
    p.append(nr)
def blank_spans(p,rx,rep):
    ts=[t for t in p.iter(q('t'))]; s=''.join(t.text or '' for t in ts)
    ms=list(re.finditer(rx,s))
    for m in reversed(ms):
        pos=0;first=True
        for t in ts:
            a=pos; L=len(t.text or ''); pos+=L
            if pos<=m.start() or a>=m.end(): continue
            x=max(m.start()-a,0); y=min(m.end()-a,L)
            set_text(t,t.text[:x]+(rep if first else '')+t.text[y:]); first=False
    return len(ms)
zin=zipfile.ZipFile('templates/MAUTONG HOP.docx'); parts={i.filename:zin.read(i) for i in zin.infolist()}
doc=etree.fromstring(parts['word/document.xml'])
ps=list(doc.iter(q('p'))); T=[text(p) for p in ps]
def idx(s,start=0): return next(i for i in range(start,len(T)) if s in T[i])
# xoa so mau BBXN/BBKT
a=idx('+ NĂM 2022'); b=idx('Tiền chậm nộp tiền thuế: Xử phạt 0,03%',a)
blanked=0
for i in range(a,b):
    s=T[i].strip()
    if s.startswith('*/'): retext(ps[i],'*/ ....................................................................................'); blanked+=1
    elif s.startswith('Công ty báo cáo'): retext(ps[i],'Công ty báo cáo .................... đồng, Đoàn kiểm tra xác định .................... đồng, chênh lệch .................... đồng, nguyên nhân:'); blanked+=1
    elif s.startswith('=>Thuế'): retext(ps[i],'=>Thuế TNDN truy thu qua kiểm tra: .................... đồng.'); blanked+=1
    elif s.startswith('Giảm lỗ') and re.search(r'\d',s): retext(ps[i],'Giảm lỗ: .................... đồng.'); blanked+=1
    else: blanked+=blank_spans(ps[i],r'\(?\d{1,3}(?:\.\d{3})+\)?','')
# Muc III
i0=idx('kê khai lãi từ năm'); i1=idx('Tỷ lệ Chi phí quản lý kinh doanh trên doanh thu năm'); i2=idx('biến động không đều qua các năm')
retext(ps[i0],'- Doanh nghiệp kê khai lỗ từ năm 2020 đến năm 2024; kê khai lãi năm 2025.')
retext(ps[i1],'- Tỷ lệ Chi phí quản lý doanh nghiệp trên doanh thu thuần năm 2020 là 7,01%, năm 2021 là 7,77%, năm 2022 là 6,16%, năm 2023 là 10,17%, năm 2024 là 5,03%, năm 2025 là 5,18%.')
x=copy.deepcopy(ps[i1]); retext(x,'- Tỷ lệ Chi phí bán hàng trên doanh thu thuần năm 2022 là 0,26%, năm 2023 là 0,13%; các năm còn lại không phát sinh.'); ps[i1].addnext(x)
y=copy.deepcopy(ps[i1]); retext(y,'- Tỷ lệ Chi phí tài chính trên doanh thu thuần năm 2024 là 2,25%, năm 2025 là 1,98%; các năm 2020 đến 2023 không đáng kể.'); x.addnext(y)
retext(ps[i2],'- Tỷ lệ các chi phí trên doanh thu biến động không đều qua các năm, không tương ứng biến động doanh thu.')
n=fill(doc)
parts['word/document.xml']=etree.tostring(doc,xml_declaration=True,encoding='UTF-8',standalone=True)
for name in list(parts):
    if re.match(r'word/(header|footer|footnotes)\d*\.xml',name):
        r=etree.fromstring(parts[name]); n+=fill(r); parts[name]=etree.tostring(r,xml_declaration=True,encoding='UTF-8',standalone=True)
# mail merge: lay cau hinh tu vu PNT, tro dong 24 (ban ghi 23)
zp=zipfile.ZipFile(PNT)
ps_=zp.read('word/settings.xml').decode(); mm=re.search(r'<w:mailMerge>.*?</w:mailMerge>',ps_,re.S).group(0)
mm=re.sub(r'<w:recipientData [^>]*/>','',mm)
mm=re.sub(r'(<w:activeRecord w:val=")\d+',r'\g<1>23',mm)
st=parts['word/settings.xml'].decode(); assert 'mailMerge' not in st
rels='word/_rels/settings.xml.rels'
prels=zp.read(rels).decode()
have=parts.get(rels,b'').decode()
for rid in sorted(set(re.findall(r'r:id="(\w+)"',mm))):
    rel=re.search(r'<Relationship [^>]*Id="%s"[^>]*/>'%rid,prels).group(0)
    new='rIdMM'+rid[3:]
    mm=mm.replace('r:id="%s"'%rid,'r:id="%s"'%new)
    rel=rel.replace('Id="%s"'%rid,'Id="%s"'%new)
    if not have: have='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
    have=have.replace('</Relationships>',rel+'</Relationships>')
parts[rels]=have.encode()
# chen dung thu tu schema
m=None
for tag in ['trackRevisions','doNotTrackMoves','doNotTrackFormatting','documentProtection','autoFormatOverride','styleLockTheme','styleLockQFSet','defaultTabStop']:
    m=re.search('<w:%s[ />]'%tag,st)
    if m: break
parts['word/settings.xml']=(st[:m.start()]+mm+st[m.start():]).encode()
with zipfile.ZipFile(OUT,'w',zipfile.ZIP_DEFLATED) as z:
    for k,v in parts.items(): z.writestr(k,v)
print('fields',n,'blanked',blanked)
from docx import Document
d=Document(OUT); all_=[text(p) for p in d.element.body.iter(q('p'))]; J='\n'.join(all_)
print('«',J.count('«'),'sample left',re.findall(r'\d{1,3}(?:\.\d{3}){2,}|Vạn Phát|Tâm Hoàng|Phúc Nguyên|9,96',J)[:20])
