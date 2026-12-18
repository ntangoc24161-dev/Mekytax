import openpyxl, sys, json
from collections import defaultdict
B = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT"
def num(x):
    try: return float(x)
    except: return 0.0

def bangke(path):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb["Bangke"]
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    wb.close()
    agg = defaultdict(lambda: {"sl":0.0,"tien":0.0,"ten":set(),"dvt":set(),"n":0})
    for r in rows:
        ma = r[6]
        if ma is None or str(ma).strip()=="" : continue
        ma = str(ma).strip()
        a = agg[ma]
        a["sl"] += num(r[9]); a["tien"] += num(r[11]); a["n"] += 1
        if r[7]: a["ten"].add(str(r[7]).strip())
        if r[8]: a["dvt"].add(str(r[8]).strip())
    return agg

def xnt(path):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(min_row=9, values_only=True))
    wb.close()
    out = {}
    tong = None
    for r in rows:
        ma = r[0]
        if ma is None: continue
        ma = str(ma).strip()
        if ma == "HH":
            tong = dict(dk_sl=num(r[2]), dk_t=num(r[3]), nh_sl=num(r[4]), nh_t=num(r[5]),
                        x_sl=num(r[6]), x_t=num(r[7]), ck_sl=num(r[8]), ck_t=num(r[9]))
            continue
        out[ma] = dict(ten=str(r[1] or ""), dvt=str(r[2] or ""),
                       dk_sl=num(r[3]), dk_t=num(r[4]), nh_sl=num(r[5]), nh_t=num(r[6]),
                       x_sl=num(r[7]), x_t=num(r[8]), ck_sl=num(r[9]), ck_t=num(r[10]))
    return out, tong

res = {}
for year in ("2024","2025"):
    mv = bangke(rf"{B}\2. HO SO NNT CUNG CAP\2.5. Bang ke mua vao ban ra\{year}_Bang_ke_mua_vao.xlsx")
    br = bangke(rf"{B}\2. HO SO NNT CUNG CAP\2.5. Bang ke mua vao ban ra\{year}_Bang_ke_ban_ra.xlsx")
    kho, tong = xnt(rf"{B}\2. HO SO NNT CUNG CAP\2.2. Kho - Chi phi - Gia thanh\{year}_Tong_hop_ton_kho_XNT.xlsx")
    print("="*90)
    print(f"NAM {year}")
    print(f"  Tong XNT (dong HH): dau ky {tong['dk_sl']:,.2f} kg / {tong['dk_t']:,.0f} d")
    print(f"                      nhap    {tong['nh_sl']:,.2f} kg / {tong['nh_t']:,.0f} d")
    print(f"                      xuat    {tong['x_sl']:,.2f} kg / {tong['x_t']:,.0f} d")
    print(f"                      cuoi ky {tong['ck_sl']:,.2f} kg / {tong['ck_t']:,.0f} d")
    tmv_sl = sum(v['sl'] for v in mv.values()); tmv_t = sum(v['tien'] for v in mv.values())
    tbr_sl = sum(v['sl'] for v in br.values()); tbr_t = sum(v['tien'] for v in br.values())
    print(f"  Bang ke MUA VAO : {tmv_sl:,.2f} dvt / {tmv_t:,.0f} d  ({sum(v['n'] for v in mv.values())} dong, {len(mv)} ma vt)")
    print(f"  Bang ke BAN RA  : {tbr_sl:,.2f} dvt / {tbr_t:,.0f} d  ({sum(v['n'] for v in br.values())} dong, {len(br)} ma vt)")
    print(f"  Lech NHAP (bang ke mua vao - XNT nhap): SL {tmv_sl - tong['nh_sl']:,.2f} ; TIEN {tmv_t - tong['nh_t']:,.0f}")
    print(f"  Lech XUAT (bang ke ban ra  - XNT xuat): SL {tbr_sl - tong['x_sl']:,.2f}")
    print(f"  Kiem tra can doi XNT: dau+nhap-xuat = {tong['dk_sl']+tong['nh_sl']-tong['x_sl']:,.2f} vs cuoi ky {tong['ck_sl']:,.2f}")
    print(f"  Kiem tra can doi tien: {tong['dk_t']+tong['nh_t']-tong['x_t']:,.0f} vs {tong['ck_t']:,.0f}")

    mas = sorted(set(mv) | set(br) | set(kho))
    print(f"\n  {'Ma':8} {'Ten kho':26} {'MV_SL':>12} {'Kho_Nhap':>12} {'Lech_N':>12} {'BR_SL':>12} {'Kho_Xuat':>12} {'Lech_X':>12} {'Ton_CK':>12}")
    flags = []
    for m in mas:
        k = kho.get(m, {})
        a = mv.get(m, {}); b = br.get(m, {})
        mvs = a.get('sl',0); brs = b.get('sl',0)
        kn = k.get('nh_sl',0); kx = k.get('x_sl',0); ck = k.get('ck_sl',0)
        ln = mvs-kn; lx = brs-kx
        print(f"  {m:8} {k.get('ten','(KHONG CO TRONG KHO)')[:26]:26} {mvs:12,.2f} {kn:12,.2f} {ln:12,.2f} {brs:12,.2f} {kx:12,.2f} {lx:12,.2f} {ck:12,.2f}")
        ten_mv = a.get('ten', set()); ten_br = b.get('ten', set())
        if m not in kho and (mvs or brs): flags.append(f"{m}: co tren bang ke nhung KHONG co trong so kho")
        if abs(ln) > 0.5: flags.append(f"{m}: lech NHAP {ln:,.2f}")
        if abs(lx) > 0.5: flags.append(f"{m}: lech XUAT {lx:,.2f}")
        allten = set(x for x in (ten_mv|ten_br) if x)
        if k.get('ten'): allten.add(k['ten'])
        if len(allten) > 1: flags.append(f"{m}: TEN KHONG THONG NHAT -> {sorted(allten)}")
        if brs > 0 and mvs == 0 and k.get('dk_sl',0) == 0: flags.append(f"{m}: BAN RA ma khong mua vao va khong ton dau ky")
    print("\n  --- CANH BAO ---")
    for f in flags: print("   *", f)
