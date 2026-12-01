"""Điền giá trị cho HĐ bán hàng không có giá chưa thuế (lấy tổng thanh toán) ở KQ1.1, rồi cộng chênh vào các ô tĩnh của KQ2."""
import shutil
from collections import defaultdict
from pathlib import Path
import openpyxl
import build_kq22 as k
import build_kq21 as g
import ncc_status as st

SCR = Path(__file__).parent
KQ21 = k.OUT / "KQ2.1_Phan_tich_CQT_3603403068_2024-2025_v2.xlsx"
KQ22 = k.OUT / "KQ2.2_Phan_tich_ho_so_cty_3603403068_2024-2025_v2.xlsx"
for p in (k.K11, KQ21, KQ22):
    with open(p, "r+b"):
        pass
    shutil.copy2(p, SCR / (Path(p).name[:5] + "_truoc_8hd.xlsx"))

before = st.compute()[0]

# ---- KQ1.1 ----
wb = openpyxl.load_workbook(k.K11)
ws = wb["IN01_HDDT"]
col = {c.value: c.column for c in ws[2]}
fixed = []
for r in range(3, ws.max_row + 1):
    v = lambda n: ws.cell(r, col[n]).value
    if v("Chieu") == "MUA" and v("GT_chua_thue") is None and v("Thue_GTGT") is None and (v("Tong_TT") or 0) > 0:
        ws.cell(r, col["GT_chua_thue"]).value = v("Tong_TT")
        fixed.append(dict(so=v("So_HD"), mst=st.dig(v("MST_DoiTac_chuan")), nam=int(v("Nam")), quy=int(v("Quy")), gt=float(v("Tong_TT")),
                          tinh=str(v("Tinh_vao_tong")).startswith("Có")))
assert len(fixed) == 7 and all(x["tinh"] for x in fixed), fixed
wb.save(k.K11)
total = sum(x["gt"] for x in fixed)
after = st.compute()[0]

# ---- chênh cần cộng ----
q, y = defaultdict(float), defaultdict(float)
for x in fixed:
    q[f"Q{x['quy']}/{x['nam']}"] += x["gt"]
    y[x["nam"]] += x["gt"]
delta = {m: (after[m]["y2024"] - before[m]["y2024"], after[m]["y2025"] - before[m]["y2025"]) for m in after
         if after[m]["gt"] != before[m]["gt"]}
print("7 HD:", f"{total:,.0f}", "| theo quy", dict(q), "| NCC doi", len(delta), f"{sum(a + b for a, b in delta.values()):,.0f}")

wb = openpyxl.load_workbook(KQ21)
s = wb["KQ2_Doi_chieu_GTGT"]
seen = []
for r in range(1, s.max_row + 1):
    lab = s.cell(r, 20).value  # cột T
    if lab in q and isinstance(s["U%d" % r].value, (int, float)):
        s["U%d" % r].value += q[lab]
        seen.append((lab, r, s["U%d" % r].value))
print("GTGT cot U:", seen)
assert len(seen) == len(q)

n = wb["KQ2_NCC_mua_vao"]
last = 19
while isinstance(n.cell(last + 1, 1).value, int) and n.cell(last + 1, 2).value:
    last += 1
hit = 0
for r in range(19, last + 1):
    m = st.dig(n.cell(r, 2).value)
    if m in delta:
        assert abs((n.cell(r, 5).value or 0) - before[m]["y2024"]) < 2, (m, n.cell(r, 5).value, before[m]["y2024"])
        n.cell(r, 5).value = after[m]["y2024"]
        n.cell(r, 6).value = after[m]["y2025"]
        hit += 1
assert hit == len(delta), (hit, len(delta))
# xếp lại theo tổng giảm dần, giữ nguyên cột công thức A, G, I
cols = (2, 3, 4, 5, 6, 8, 10, 11, 12, 13)
data = [[n.cell(r, c).value for c in cols] for r in range(19, last + 1)]
data.sort(key=lambda d: -((d[3] or 0) + (d[4] or 0)))
for i, d in enumerate(data):
    for c, v in zip(cols, d):
        n.cell(19 + i, c).value = v
print("NCC dong 19 ..", last, "| D13 =", n["D13"].value, "| D12:E15", [n.cell(r, 4).value for r in (13, 14, 15)])

# ghi chú nhóm không tính vào bảng trạng thái
excl = [x for x in after.values() if x["status"] and x["status"] != st.ACTIVE and st.is_excluded(x["status"])]
for row in n.iter_rows(min_row=200):
    c = row[0]
    if str(c.value or "").startswith("Không tính vào bảng:"):
        c.value = (f"Không tính vào bảng: {len(excl)} nhà cung cấp ở trạng thái ngừng hoạt động và đã hoàn thành thủ tục chấm dứt hiệu lực MST "
                   f"(mua {sum(x['gt'] for x in excl):,.0f}).").replace(",", ".")

# ô tĩnh khác còn mang số cũ
old = {}
inv_new = g.invoices(k.K11, "IN01_HDDT", "MUA")
tot_new = sum(float(x["GT_chua_thue"] or 0) for x in inv_new)
for yy, d in y.items():
    now = sum(float(x["GT_chua_thue"] or 0) for x in inv_new if int(x["Nam"]) == yy)
    old[round(now - d)] = ("HDDT mua " + str(yy), round(now))
old[round(tot_new - total)] = ("HDDT mua tong", round(tot_new))
old[round(sum(x["gt"] for x in before.values()))] = ("mua hop 2 nguon", round(sum(x["gt"] for x in after.values())))
for yy in (2024, 2025):
    old[round(sum(x[f"y{yy}"] for x in before.values()))] = (f"mua hop {yy}", round(sum(x[f"y{yy}"] for x in after.values())))
for book, path in ((wb, KQ21), (openpyxl.load_workbook(KQ22), KQ22)):
    for sh in book:
        for row in sh.iter_rows():
            for c in row:
                if isinstance(c.value, (int, float)) and round(c.value) in old:
                    print("  o con so cu:", path.name[:5], sh.title, c.coordinate, old[round(c.value)])
wb.save(KQ21)
for x in fixed:
    print("  ", x["so"], x["mst"], f"{x['gt']:,.0f}")
