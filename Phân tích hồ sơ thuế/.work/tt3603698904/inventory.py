import os, hashlib, json, re, collections, datetime as dt, sys
import openpyxl

BASE = "G:/Other computers/My Laptop/1. CONG TAC KIEM TRA/1- KIEM TRA/1. KIEM TRA TAI TRU SO NNT/2026/Dang kiem tra/KE HOACH/PHUC_NGUYEN_TIEN_3603698904"
MST = "3603698904"
out = []


def lp(p):
    return "\\\\?\\" + os.path.abspath(p)


def excel_info(p):
    info = {'sheets': [], 'head': [], 'msts': collections.Counter(), 'names': set(), 'years': collections.Counter()}
    with open(lp(p), 'rb') as fh:
        sig = fh.read(4)
    if sig[:2] != b'PK':
        try:
            import xlrd
            wb = xlrd.open_workbook(lp(p))
            sheets = [(s.name, [s.row_values(i) for i in range(s.nrows)]) for s in wb.sheets()]
        except Exception as e:
            info['err'] = 'khong doc duoc: %s sig=%r' % (type(e).__name__, sig)
            return info
    else:
        import io
        wb = openpyxl.load_workbook(io.BytesIO(open(lp(p), 'rb').read()), read_only=True, data_only=True)
        sheets = []
        for ws in wb.worksheets:
            try:
                ws.reset_dimensions()
            except Exception:
                pass
            sheets.append((ws.title, [list(r) for r in ws.iter_rows(values_only=True)]))
    for name, rows in sheets:
        nonempty = [r for r in rows if any(v not in (None, '') for v in r)]
        info['sheets'].append((name, len(nonempty)))
        for r in nonempty[:8]:
            t = ' | '.join(str(v) for v in r if v not in (None, ''))[:140]
            if len(info['head']) < 10:
                info['head'].append(t)
        for i, r in enumerate(nonempty):
            for v in r:
                if isinstance(v, dt.datetime):
                    info['years'][v.year] += 1
                elif isinstance(v, str):
                    m = re.match(r'^\s*\d{1,2}/\d{1,2}/(20\d\d)\s*$', v)
                    if m:
                        info['years'][int(m.group(1))] += 1
                    if i < 12:
                        for x in re.findall(r'(?:CÔNG TY|Công ty|CTY|DNTN|DOANH NGHIỆP)[^|\n]{3,60}', v):
                            info['names'].add(x.strip())
                        for x in re.findall(r'(?<!\d)(\d{10})(?!\d)', v):
                            info['msts'][x] += 1
    return info


for root, dirs, files in os.walk(BASE):
    for f in files:
        p = os.path.join(root, f)
        rel = os.path.relpath(p, BASE).replace('\\', '/')
        data = open(lp(p), 'rb').read()
        rec = {'rel': rel, 'size': len(data), 'md5': hashlib.md5(data).hexdigest()}
        low = f.lower()
        try:
            if low.endswith('.xml'):
                t = data.decode('utf-8', 'ignore')

                def g(k):
                    m = re.search(r'<%s>\s*([^<]*?)\s*</%s>' % (k, k), t)
                    return m.group(1) if m else ''
                rec['xml'] = {k: g(k) for k in ('mst', 'maTKhai', 'tenTKhai', 'kyKKhai', 'loaiTKhai', 'soLan', 'tenNNT')}
            elif data[:2] == b'PK' and low.endswith(('.xlsx', '.xls', '.xlsm')) or data[:4] == b'\xd0\xcf\x11\xe0' or low.endswith(('.xlsx', '.xls')):
                i = excel_info(p)
                rec['x'] = {'sheets': i['sheets'], 'head': i['head'], 'msts': dict(i['msts'].most_common(6)),
                            'names': sorted(i['names'])[:6], 'years': dict(sorted(i['years'].items())), 'err': i.get('err')}
            else:
                rec['sig'] = repr(data[:60])
        except Exception as e:
            rec['err'] = '%s: %s' % (type(e).__name__, str(e)[:100])
        out.append(rec)

json.dump(out, open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'inventory.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=0)
print('files', len(out))
by = collections.defaultdict(list)
for r in out:
    by[r['md5']].append(r['rel'])
print('unique', len(by), 'dup groups', sum(1 for v in by.values() if len(v) > 1))
print('errors', [(r['rel'], r.get('err') or r.get('x', {}).get('err')) for r in out if r.get('err') or r.get('x', {}).get('err')])
