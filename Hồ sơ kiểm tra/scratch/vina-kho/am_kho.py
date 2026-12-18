import openpyxl, datetime
from collections import defaultdict
B = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT"
def num(x):
    try: return float(x)
    except: return 0.0
def d(x):
    if isinstance(x, datetime.datetime): return x.date()
    try:
        dd,mm,yy = str(x).split("/"); return datetime.date(int(yy),int(mm),int(dd))
    except: return None
def rows(path):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True); ws=wb["Bangke"]
    out=[r for r in ws.iter_rows(min_row=2, values_only=True) if r[6]]; wb.close(); return out
def xnt(path):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True); ws=wb.worksheets[0]
    rs=list(ws.iter_rows(min_row=9, values_only=True)); wb.close()
    return {str(r[0]).strip(): num(r[3]) for r in rs if r[0] and not str(r[0]).startswith("Tổng") and str(r[0]).strip()!="HH"}
for year in ("2024","2025"):
    dk = xnt(rf"{B}\2. HO SO NNT CUNG CAP\2.2. Kho - Chi phi - Gia thanh\{year}_Tong_hop_ton_kho_XNT.xlsx")
    ev=defaultdict(list)
    for r in rows(rf"{B}\2. HO SO NNT CUNG CAP\2.5. Bang ke mua vao ban ra\{year}_Bang_ke_mua_vao.xlsx"):
        ev[str(r[6]).strip()].append((d(r[3]), +num(r[9]), "N", r[4]))
    for r in rows(rf"{B}\2. HO SO NNT CUNG CAP\2.5. Bang ke mua vao ban ra\{year}_Bang_ke_ban_ra.xlsx"):
        ev[str(r[6]).strip()].append((d(r[3]), -num(r[9]), "X", r[4]))
    bad=[]
    for m, lst in ev.items():
        lst.sort(key=lambda x:(x[0] or datetime.date(1900,1,1), 0 if x[2]=="N" else 1))
        bal = dk.get(m, 0.0); mn=(bal, None)
        for dt,q,k,who in lst:
            bal += q
            if bal < mn[0]-0.001: mn=(bal, dt)
        if mn[0] < -0.5: bad.append((m, mn[0], mn[1], dk.get(m,0.0)))
    bad.sort(key=lambda x:x[1])
    print("="*70); print(f"NAM {year}: so ma vt AM KHO theo thoi diem = {len(bad)}")
    for m,v,dt,dkq in bad[:25]:
        print(f"   {m:8} am toi da {v:>14,.2f} vao {dt}   (ton dau ky {dkq:,.2f})")
