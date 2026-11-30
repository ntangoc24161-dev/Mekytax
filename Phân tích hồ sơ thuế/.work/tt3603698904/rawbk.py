import openpyxl,io,warnings,collections,datetime,re,glob,os,unicodedata
warnings.filterwarnings('ignore')
exec(open('peek.py',encoding='utf-8').read().split('def peek')[0])
S='2. HO SO NNT CUNG CAP/2.5. Bang ke mua vao ban ra/'
def norm(s): return unicodedata.normalize('NFC',str(s or '')).lower()
def read(f):
    d=rd(S+f)
    wb=openpyxl.load_workbook(io.BytesIO(d),data_only=True)
    out=[]
    for ws in wb:
        rows=list(ws.iter_rows(values_only=True))
        col={}; 
        for i,r in enumerate(rows[:25]):
            t=[norm(x) for x in r]
            if any('mã số thuế' in x or x=='mst' for x in t) or (any('số hóa đơn' in x or 'số hoá đơn' in x for x in t)):
                for sub in (t,[norm(x) for x in rows[i+1]] if i+1<len(rows) else []):
                    for j,x in enumerate(sub):
                        if ('số hóa đơn' in x or 'số hoá đơn' in x or x in('số','số hđ')) : col.setdefault('so',j)
                        if 'ngày' in x: col.setdefault('ngay',j)
                        if 'mã số thuế' in x or x=='mst': col.setdefault('mst',j)
                        if 'tên người' in x or 'người bán' in x and 'mã' not in x: col.setdefault('ten',j)
                        if 'chưa có thuế' in x or 'chưa thuế' in x: col.setdefault('gt',j)
                        if x.startswith('thuế gtgt') or x.startswith('tiền thuế'): col.setdefault('thue',j)
                        if 'mặt hàng' in x: col.setdefault('mh',j)
                start=i+1; break
        if 'gt' not in col or 'so' not in col: 
            if len(rows)>3: out.append(('ERR',ws.title,col,rows[:8]))
            continue
        for r in rows[start:]:
            g={k:(r[j] if j<len(r) else None) for k,j in col.items()}
            if isinstance(g.get('gt'),(int,float)) and g.get('so') not in (None,'') and not re.search('Số dòng|tổng',str(g['so']),re.I): out.append(g)
    return out
