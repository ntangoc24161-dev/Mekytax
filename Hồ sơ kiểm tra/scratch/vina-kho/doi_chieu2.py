import openpyxl
from collections import defaultdict
B = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT"
def num(x):
    try: return float(x)
    except: return 0.0
def bangke(path):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True); ws = wb["Bangke"]
    rows = list(ws.iter_rows(min_row=2, values_only=True)); wb.close()
    agg = defaultdict(lambda: {"sl":0.0,"tien":0.0,"ten":set(),"n":0})
    for r in rows:
        ma = r[6]
        if ma is None or not str(ma).strip(): continue
        a = agg[str(ma).strip()]
        a["sl"] += num(r[9]); a["tien"] += num(r[11]); a["n"] += 1
        if r[7]: a["ten"].add(str(r[7]).strip())
    return agg
def xnt(path):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True); ws = wb.worksheets[0]
    rows = list(ws.iter_rows(min_row=9, values_only=True)); wb.close()
    out, tong = {}, None
    for r in rows:
        ma = str(r[0]).strip() if r[0] is not None else None
        if not ma or ma.startswith("Tổng"): continue
        d = dict(ten=str(r[1] or ""), dk_sl=num(r[3]), dk_t=num(r[4]), nh_sl=num(r[5]), nh_t=num(r[6]),
                 x_sl=num(r[7]), x_t=num(r[8]), ck_sl=num(r[9]), ck_t=num(r[10]))
        if ma == "HH": tong = d
        else: out[ma] = d
    return out, tong
for year in ("2024","2025"):
    mv = bangke(rf"{B}\2. HO SO NNT CUNG CAP\2.5. Bang ke mua vao ban ra\{year}_Bang_ke_mua_vao.xlsx")
    br = bangke(rf"{B}\2. HO SO NNT CUNG CAP\2.5. Bang ke mua vao ban ra\{year}_Bang_ke_ban_ra.xlsx")
    kho, t = xnt(rf"{B}\2. HO SO NNT CUNG CAP\2.2. Kho - Chi phi - Gia thanh\{year}_Tong_hop_ton_kho_XNT.xlsx")
    mvs=sum(v['sl'] for v in mv.values()); mvt=sum(v['tien'] for v in mv.values())
    brs=sum(v['sl'] for v in br.values()); brt=sum(v['tien'] for v in br.values())
    print("="*78); print("NAM", year)
    print(f"  KHO  dau ky {t['dk_sl']:>14,.2f} | {t['dk_t']:>18,.0f}  -> don gia {t['dk_t']/t['dk_sl'] if t['dk_sl'] else 0:,.0f}")
    print(f"       nhap    {t['nh_sl']:>14,.2f} | {t['nh_t']:>18,.0f}  -> {t['nh_t']/t['nh_sl']:,.0f}")
    print(f"       xuat    {t['x_sl']:>14,.2f} | {t['x_t']:>18,.0f}  -> {t['x_t']/t['x_sl']:,.0f}")
    print(f"       cuoi ky {t['ck_sl']:>14,.2f} | {t['ck_t']:>18,.0f}  -> {t['ck_t']/t['ck_sl']:,.0f}")
    print(f"  BK mua vao  {mvs:>14,.2f} | {mvt:>18,.0f}   lech SL {mvs-t['nh_sl']:,.2f}  lech tien {mvt-t['nh_t']:,.0f}")
    print(f"  BK ban ra   {brs:>14,.2f} | {brt:>18,.0f}   lech SL {brs-t['x_sl']:,.2f}")
    print(f"  Lai gop = doanh thu {brt:,.0f} - gia von xuat {t['x_t']:,.0f} = {brt-t['x_t']:,.0f}  ({(brt-t['x_t'])/brt*100:.3f}%)")
    print(f"  Can doi SL: {t['dk_sl']+t['nh_sl']-t['x_sl']:,.2f} vs {t['ck_sl']:,.2f} | Can doi tien: {t['dk_t']+t['nh_t']-t['x_t']:,.0f} vs {t['ck_t']:,.0f}")
    # lech theo ma
    lech=[]; bankhongmua=[]; tenloan=[]
    for m in sorted(set(mv)|set(br)|set(kho)):
        k=kho.get(m,{}); a=mv.get(m,{}); b=br.get(m,{})
        ln=a.get('sl',0)-k.get('nh_sl',0); lx=b.get('sl',0)-k.get('x_sl',0)
        if abs(ln)>0.5 or abs(lx)>0.5: lech.append((m,ln,lx))
        if m not in kho and (a.get('sl',0) or b.get('sl',0)): bankhongmua.append(m)
        if b.get('sl',0)>0 and a.get('sl',0)==0 and k.get('dk_sl',0)==0: bankhongmua.append(m+" (ban khong mua, khong ton dk)")
        tens=set(x for x in (a.get('ten',set())|b.get('ten',set())) if x)
        if k.get('ten'): tens.add(k['ten'])
        if len(tens)>1: tenloan.append((m,k.get('ten',''),len(tens)))
    print(f"  Ma vt lech nhap/xuat so voi kho: {len(lech)}  -> {lech if lech else 'KHONG CO'}")
    print(f"  Ban ra khong co nguon mua/ton: {bankhongmua if bankhongmua else 'KHONG CO'}")
    tenloan.sort(key=lambda x:-x[2])
    print(f"  Ma vt co TEN HANG khong thong nhat: {len(tenloan)}/{len(set(mv)|set(br)|set(kho))} ma. Top:")
    for m,tk,c in tenloan[:12]: print(f"     {m} ({tk}): {c} ten khac nhau tren bang ke")
    # ton kho khong luan chuyen
    tondong=[(m,k['ck_sl'],k['ck_t']) for m,k in kho.items() if k['nh_sl']==0 and k['x_sl']==0 and k['ck_sl']>0]
    print(f"  Ton kho KHONG PHAT SINH ca nam: {len(tondong)} ma, gia tri {sum(x[2] for x in tondong):,.0f} d")
