"""Ghép doanh thu 511 (theo mã hàng = số hợp đồng) với giá vốn nghiệm thu theo hợp đồng, từng năm."""
import re
from collections import defaultdict
import openpyxl
import build_books as m

KQ12 = m.b.OUT / "KQ1.2_Kiem_ke_ho_so_NNT_3603403068_2024-2025_v2.xlsx"


def key(code):
    return re.sub(r"[^0-9A-ZĐ]", "", str(code or "").upper())


def cost_by_contract(year):
    rows = m.rows_of(m.find_file(m.F22, year, "chi ph"))
    h = next(i for i, r in enumerate(rows) if m.norm(r[0]) == "số hợp đồng")
    H = rows[h]
    c_kh, c_nt = m.col_of(H, "Khách hàng"), m.col_of(H, "Lũy kế đã nghiệm thu")
    m.need("nghiệm thu", c_kh, c_nt)
    out = {}
    for r in rows[h + 1:]:
        so = m.txt(r[0]) if r[0] not in (None, "") else ""
        if so and any(m.isnum(x) for x in r[1:]):
            out[key(so)] = (so, m.txt(r[c_kh]), m.num(r[c_nt]))
    return out


def build():
    ws = openpyxl.load_workbook(KQ12, read_only=True, data_only=True)["IN13_So_511_632"]
    dt511 = defaultdict(float)
    code511 = {}
    gv_total = defaultdict(float)
    dt_total = defaultdict(float)
    for r in ws.iter_rows(min_row=3, values_only=True):
        y, tk, mh, co, no, tkdu = r[0], str(r[4]), r[6], r[10] or 0, r[11] or 0, str(r[5])
        if tk == "511" and co:
            k = key(mh)
            dt511[(y, k)] += co
            code511[k] = mh
            dt_total[y] += co
        if tk == "632" and no:
            gv_total[y] += no
    c24, c25 = cost_by_contract(2024), cost_by_contract(2025)
    gv = {}
    for k, (so, kh, nt) in c24.items():
        if nt:
            gv[(2024, k)] = (so, kh, nt)
    for k, (so, kh, nt) in c25.items():
        delta = nt - (c24.get(k, ("", "", 0.0))[2])
        if delta:
            gv[(2025, k)] = (so, kh, delta)
    names = {k: v[1] for d in (c24, c25) for k, v in d.items()}
    table = []
    for y in (2024, 2025):
        keys = sorted({k for (yy, k) in dt511 if yy == y} | {k for (yy, k) in gv if yy == y})
        for k in keys:
            d = dt511.get((y, k), 0.0)
            so, kh, c = gv.get((y, k), (code511.get(k, ""), names.get(k, ""), 0.0))
            table.append(dict(nam=y, ma=so or code511.get(k, ""), kh=kh, dt=d, gv=c))
    return table, dict(dt_total), dict(gv_total)


if __name__ == "__main__":
    table, dt_total, gv_total = build()
    for y in (2024, 2025):
        t = [r for r in table if r["nam"] == y]
        print(y, "DT 511", f"{dt_total[y]:,.0f}", "tong DT bang", f"{sum(r['dt'] for r in t):,.0f}",
              "| GV 632", f"{gv_total[y]:,.0f}", "GV nghiem thu theo HD", f"{sum(r['gv'] for r in t):,.0f}")
        both = [r for r in t if r["dt"] and r["gv"]]
        print("   HD ghep duoc:", len(both), "| chi DT:", sum(1 for r in t if r["dt"] and not r["gv"]),
              "| chi GV:", sum(1 for r in t if r["gv"] and not r["dt"]))
        for r in t:
            print(f"   {str(r['ma'])[:34]:34s} DT {r['dt']:>16,.0f} GV {r['gv']:>16,.0f}")
