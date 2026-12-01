"""Trích bảng tỷ suất ngành (số tổng hợp, không có dữ liệu từng doanh nghiệp) từ hai tệp nguồn ra references/ty-suat-nganh.csv.

    python trich_bang.py "<TY SUAT LOI NHUAN 2017-2023.xls>" "<Ty suat tu nam 2014 den nam 2022.xlsx>"

Nguồn CCT  = bảng của Chi cục Thuế KV Biên Hòa - Vĩnh Cửu (tệp .xls).
Nguồn VPC  = sheet 'Ty suat VP Cuc' của Văn phòng Cục Thuế tỉnh Đồng Nai (tệp .xlsx).
"""
import csv
import sys
from pathlib import Path

import openpyxl
import xlrd


def so(v):
    """Ô số là phần trăm dạng thập phân (0.0125 = 1,25%); ô chữ kiểu '1,54%' đã là phần trăm."""
    if v in (None, ""):
        return None
    if isinstance(v, str) and "%" in v:
        return round(float(v.replace("%", "").replace(",", ".").strip()), 3)
    return round(float(v) * 100, 3)


def doc_cct(p):
    s = xlrd.open_workbook(p).sheet_by_index(0)
    h = next(i for i in range(15) if "STT" in [str(x).strip() for x in s.row_values(i)])
    head = s.row_values(h)
    j_stt = [str(x).strip() for x in head].index("STT")
    nam = {j: int(v) for j, v in enumerate(head) if isinstance(v, float) and 2000 < v < 2100}
    for i in range(h + 1, s.nrows):
        r = s.row_values(i)
        if isinstance(r[j_stt], float):
            for j, y in nam.items():
                v = so(r[j])
                if v is not None:
                    yield ("CCT", int(r[j_stt]), str(r[j_stt + 1]).strip(), y, v)


def doc_vpc(p):
    ws = openpyxl.load_workbook(p, read_only=True, data_only=True)["Ty suat VP Cuc"]
    rows = list(ws.iter_rows(values_only=True))
    h = next(i for i, r in enumerate(rows) if any(str(x).startswith("Năm 20") for x in r if x))
    nam = {j: int(str(v).split()[-1]) for j, v in enumerate(rows[h]) if v and str(v).startswith("Năm 20")}
    j_stt = min(nam) - 2
    for r in rows[h + 1:]:
        if r and str(r[j_stt]).replace(".0", "").isdigit():
            for j, y in nam.items():
                v = so(r[j])
                if v is not None:
                    yield ("VPC", int(float(r[j_stt])), str(r[j_stt + 1]).strip(), y, v)


def main(cct, vpc):
    rows = list(doc_cct(cct)) + list(doc_vpc(vpc))
    out = Path(__file__).resolve().parents[1] / "references" / "ty-suat-nganh.csv"
    out.parent.mkdir(exist_ok=True)
    with out.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["nguon", "stt", "nhom_nganh", "nam", "ty_suat_pct"])
        w.writerows(rows)
    for n in ("CCT", "VPC"):
        r = [x for x in rows if x[0] == n]
        print(n, "dong", len(r), "| nhom", len({x[1] for x in r}), "| nam", min(x[3] for x in r), max(x[3] for x in r))
    a = {(x[1], x[3]): x[4] for x in rows if x[0] == "CCT"}
    b = {(x[1], x[3]): x[4] for x in rows if x[0] == "VPC"}
    chung = set(a) & set(b)
    khac = [k for k in chung if abs(a[k] - b[k]) > 0.05]
    print("hai nguon: o chung", len(chung), "| khac nhau tren 0,05 diem", len(khac))
    from collections import Counter
    print("  khac theo nam", sorted(Counter(k[1] for k in khac).items()))
    print("ghi", out)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main(*sys.argv[1:3])
