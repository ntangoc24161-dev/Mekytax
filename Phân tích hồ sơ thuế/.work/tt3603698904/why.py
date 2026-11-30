import json
for r in json.load(open('xml_all.json',encoding='utf-8'))['recs']:
    for k,v in r['vals'].items():
        if 'lyDo' in k or 'GIAITHICH' in k.upper() or 'noiDung' in k:
            t=' | '.join(x for x in v if not x.replace('.','').replace('-','').isdigit())
            if t: print(r['meta'].get('maTKhai'),r['meta'].get('kyKKhai'),r['meta'].get('soLan'),k.split('/')[-1],':',t[:200])
