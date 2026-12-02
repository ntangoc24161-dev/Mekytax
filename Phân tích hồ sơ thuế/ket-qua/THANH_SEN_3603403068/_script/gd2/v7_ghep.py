"""Sửa phép ghép: HĐ ghi nhầm số (cùng MST, cùng tiền, ngày lệch tối đa 5). Cộng chênh vào KQ2.1. Chạy một lần."""
import shutil
from pathlib import Path
import openpyxl
import build_kq22 as k
import ncc_status as st

D = Path(__file__).parent
KQ21 = k.OUT / "KQ2.1_Phan_tich_CQT_3603403068_2024-2025_v2.xlsx"
with open(KQ21, "r+b"):
    pass
before = st.compute()[0]


def patch(name, old, new):
    p = D / name
    s = p.read_text(encoding="utf-8")
    assert old in s, (name, old[:70])
    (D / (name + ".truoc_v7.bak")).write_text(s, encoding="utf-8")
    p.write_text(s.replace(old, new, 1), encoding="utf-8")


patch("ncc_status.py", "    for i, x in enumerate(bk):\n        if not used[i]:\n", '''    # số hóa đơn ghi nhầm: cùng MST, cùng tiền, ngày lệch tối đa 5 ngày
    paired = {(so_(x["So_HD"]), dig(x["MST_chuan"])) for i, x in enumerate(bk) if used[i]}
    free = [line for line in lines if (so_(line["so"]), line["mst"]) not in paired]
    for i, x in enumerate(bk):
        if used[i]:
            continue
        for line in free:
            d_ = to_date(x["Ngay_HD"])
            if (line["mst"] == dig(x["MST_chuan"]) and abs(line["gt"] - float(x["GT_chua_thue"] or 0)) <= 1000
                    and float(x["GT_chua_thue"] or 0) > 1000 and d_ and line["ngay"] and abs((d_ - line["ngay"]).days) <= 5):
                used[i] = True
                free.remove(line)
                break
    for i, x in enumerate(bk):
        if not used[i]:
''')
patch("kq3_data.py", '    d["only_hd"] = [h for i, h in enumerate(rest_hd) if i not in used]\n', '''    # số hóa đơn ghi nhầm: cùng MST, cùng tiền, ngày lệch tối đa 5 ngày
    d["renum"], left = [], []
    for x in d["only_bk"]:
        kb, vx, dx = key(x, "So_HD", "MST_chuan"), f(x["GT_chua_thue"]), ncc_status.to_date(x["Ngay_HD"])
        hit = None
        for i, h in enumerate(rest_hd):
            dh = ncc_status.to_date(h["Ngay_HD"])
            if (i not in used and vx > 1000 and key(h, "So_HD", "MST_DoiTac_chuan")[1] == kb[1] and abs(f(h["GT_chua_thue"]) - vx) <= 1000
                    and dx and dh and abs((dx - dh).days) <= 5):
                hit = i
                break
        if hit is None:
            left.append(x)
        else:
            used.add(hit)
            d["renum"].append((x, rest_hd[hit]))
    d["only_bk"] = left
    d["only_hd"] = [h for i, h in enumerate(rest_hd) if i not in used]
''')

import importlib
importlib.reload(st)
after = st.compute()[0]
delta = {m: (after[m]["y2024"] - before[m]["y2024"], after[m]["y2025"] - before[m]["y2025"], after[m]["n"] - before[m]["n"],
             after[m]["thue"] - before[m]["thue"]) for m in after if after[m]["gt"] != before[m]["gt"] or after[m]["n"] != before[m]["n"]}
for m, v in delta.items():
    print("NCC doi:", m, str(after[m]["ten"])[:45], "2024", f"{v[0]:,.0f}", "2025", f"{v[1]:,.0f}", "so HD", v[2], "thue", f"{v[3]:,.0f}",
          "| truoc 2025", f"{before[m]['y2025']:,.0f}", "sau", f"{after[m]['y2025']:,.0f}", "|", after[m]["status"])

shutil.copy2(KQ21, D / "KQ2.1_truoc_v7.xlsx")
wb = openpyxl.load_workbook(KQ21)
n = wb["KQ2_NCC_mua_vao"]
last = 19
while isinstance(n.cell(last + 1, 1).value, int) and n.cell(last + 1, 2).value:
    last += 1
hit = set()
for r in range(19, last + 1):
    m = st.dig(n.cell(r, 2).value)
    if m not in delta:
        continue
    print("  KQ2.1 dong", r, "D", n.cell(r, 4).value, "E", n.cell(r, 5).value, "F", n.cell(r, 6).value, "H", n.cell(r, 8).value, "M", n.cell(r, 13).value)
    assert abs((n.cell(r, 5).value or 0) - before[m]["y2024"]) < 2 and abs((n.cell(r, 6).value or 0) - before[m]["y2025"]) < 2, "KQ2.1 khac du kien"
    n.cell(r, 4).value = after[m]["n"]
    n.cell(r, 5).value = after[m]["y2024"]
    n.cell(r, 6).value = after[m]["y2025"]
    n.cell(r, 8).value = round(after[m]["thue"])
    if isinstance(n.cell(r, 13).value, int):
        n.cell(r, 13).value = max(0, n.cell(r, 13).value + 2 * delta[m][2])
    hit.add(m)
assert hit == set(delta)
cols = (2, 3, 4, 5, 6, 8, 10, 11, 12, 13)
data = [[n.cell(r, c).value for c in cols] for r in range(19, last + 1)]
data.sort(key=lambda d: -((d[3] or 0) + (d[4] or 0)))
for i, d in enumerate(data):
    for c, v in zip(cols, d):
        n.cell(19 + i, c).value = v
wb.save(KQ21)
