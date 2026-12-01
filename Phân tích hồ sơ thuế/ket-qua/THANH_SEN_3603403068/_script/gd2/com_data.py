"""Chuẩn bị dữ liệu cho com_kq21.ps1 (tiêu đề Phần II GTGT và các ô TNCN)."""
import json
from pathlib import Path
import build_books as m
import tncn_data as t

SCR = Path(__file__).parent
data = t.collect()
cells = []


def put(ref, value, fmt=None, formula=False):
    cells.append(dict(ref=ref, value=value, fmt=fmt, formula=formula))


salary = {y: m.parse_so_cai(m.find_file(m.F21, y, "s03b"), y).get("334") for y in (2024, 2025)}
for i, y in enumerate((2024, 2025)):
    d, r = data[y], 8 + i
    a, c = d["a"], d["c"]
    ids = [x["cccd"] for x in a + c if x["cccd"]]
    put(f"A{r}", y, "0")
    put(f"B{r}", len(a) + len(c), "#,##0")
    put(f"C{r}", len(c), "#,##0")
    put(f"D{r}", sum(x["tnct"] for x in a + c), "#,##0")
    put(f"E{r}", sum(x["thue"] for x in a + c), "#,##0")
    put(f"F{r}", sum(1 for x in c if not x["thue"]), "#,##0")
    put(f"G{r}", len(ids) - len(set(ids)), "#,##0")

put("A21", "Nguồn: tờ khai 05/QTT-TNCN và phụ lục 05-1, 05-2 của bản nộp sau cùng (dữ liệu cơ quan thuế). "
           "B = số người trên 05-1 và 05-2. Phần II trống vì hồ sơ không có tệp tra cứu đa nguồn (thư mục 3.3).")

people = {}
for y in (2024, 2025):
    for x in data[y]["a"] + data[y]["c"]:
        key = x["cccd"] or x["mst"] or x["ten"]
        p = people.setdefault(key, dict(ten=x["ten"], mst=x["mst"], cccd=x["cccd"], years=[], tnct=0.0, bh=0.0, thue=0.0, bk=[]))
        p["years"].append(y)
        p["tnct"] += x["tnct"]
        p["bh"] += x["bh"]
        p["thue"] += x["thue"]
        p["bk"].append(f"{y}: {x['bk']}")
persons = sorted(people.values(), key=lambda p: -p["tnct"])
for i, p in enumerate(persons):
    r = 52 + i
    put(f"A{r}", i + 1, "0")
    put(f"B{r}", p["ten"])
    put(f"C{r}", p["mst"], "@")
    put(f"D{r}", p["cccd"], "@")
    put(f"E{r}", len(set(p["years"])), "0")
    put(f"F{r}", ", ".join(str(y) for y in sorted(set(p["years"]))), "@")
    put(f"G{r}", p["tnct"], "#,##0")
    put(f"I{r}", p["bh"], "#,##0")
    put(f"J{r}", p["thue"], "#,##0")
    put(f"L{r}", "Chưa xét")
    note = "Phụ lục " + "; ".join(p["bk"])
    if any("05-2" in b for b in p["bk"]) and not p["thue"]:
        note += ". 05-2 không khấu trừ 10%, cần cam kết 02/CK-TNCN"
    put(f"N{r}", note)

# Phần IV: chưa có tờ khai quý; ghi chi phí lương theo sổ để tham khảo, không đưa vào cột BCTC
extra = max(0, len(persons) - 25)
for i, y in enumerate((2024, 2025)):
    r = 105 + i
    cs = salary[y]["cs"][1] if salary[y] else None
    put(f"A{r}", f"Năm {y}: chưa có tờ khai quý. Phát sinh Có TK 334 trên sổ cái: {cs:,.0f} (BCTC không tách chi phí lương)".replace(",", "."))

payload = dict(
    gtgt=dict(group1="Chênh lệch doanh thu giữa các nguồn", group2="Chênh lệch thuế đầu ra giữa các nguồn", group3="TNDN / BCTC so tờ khai (năm)",
              heads=["CL HĐĐT - Bảng kê", "CL HĐĐT - TK [34]", "CL Bảng kê - TK [34]", "CL thuế HĐĐT - BK", "CL thuế HĐĐT - TK",
                     "CL thuế BK - TK", "CL DT TNDN - TK [34]", "CL DT BCTC - TK [34]"]),
    tncn=dict(persons=[p["cccd"] for p in persons], cells=cells),
)
(SCR / "com.json").write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
for y in (2024, 2025):
    d = data[y]
    print(y, "05-1:", len(d["a"]), "05-2:", len(d["c"]), "TNCT", f"{sum(x['tnct'] for x in d['a'] + d['c']):,.0f}",
          "ct23", f"{d['main'].get('ct23', 0):,.0f}", "ct16", d["main"].get("ct16"))
print("nguoi:", len(persons), "| chen them dong:", extra)
