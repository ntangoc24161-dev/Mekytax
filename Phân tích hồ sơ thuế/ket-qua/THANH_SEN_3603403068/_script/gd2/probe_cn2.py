import pathlib
import re
import xml.etree.ElementTree as ET
import openpyxl
import xlrd
import build_kq22 as k

F = k.m.F21
for p in sorted(F.glob("*cong_no*")) + sorted(F.glob("*CONG_NO*")) + sorted(F.glob("*Bang_can_doi*")):
    print("=====", p.name)
    try:
        if p.suffix == ".xlsx":
            wb = openpyxl.load_workbook(p, data_only=True)
            sheets = [(s.title, [list(r) for r in s.iter_rows(values_only=True)]) for s in wb]
        else:
            wb = xlrd.open_workbook(p)
            sheets = [(s.name, [s.row_values(i) for i in range(s.nrows)]) for s in wb.sheets()]
    except Exception as e:
        print("  LOI", type(e).__name__, str(e)[:120])
        continue
    for name, rows in sheets:
        rows = [[x for x in r] for r in rows if any(x not in (None, "") for x in r)]
        print("--", name, len(rows))
        if "can_doi" in p.name:
            rows = [r for r in rows[:6]] + [r for r in rows if str(r[0]).split(".")[0] in ("131", "331")]
        for r in rows:
            print("  ", [x if not isinstance(x, float) else int(round(x)) for x in r if x not in (None, "")])

print("===== BCTC XML ban cong ty")
for p in sorted(F.glob("*BCTC*.xml")):
    root = ET.parse(p).getroot()
    got = {}

    def walk(e, path):
        tag = e.tag.split("}")[-1]
        path = path + [tag]
        if len(e) == 0:
            m = re.fullmatch(r"ct(131|132|311|312)", tag)
            if m:
                got.setdefault(m.group(1), []).append(("/".join(path[-3:-1]), e.text))
        for c in e:
            walk(c, path)

    walk(root, [])
    dates = [e.text for e in root.iter() if e.tag.split("}")[-1] in ("ngayKy", "ngayLapTKhai")]
    print(p.name, dates, got)
wb = openpyxl.load_workbook(k.K11, read_only=True)
rows = list(wb["IN04_BCTC_TNDN"].iter_rows(min_row=2, values_only=True))
head = rows[0]
files = {}
for r in rows[1:]:
    x = dict(zip(head, r))
    if x["Bao_cao"] == "CDKT" and str(x["Ma_so"]) in ("131", "132", "311", "312") and str(x["Nam"]) == "2025":
        files.setdefault(str(x["File_nguon"])[-70:], {})[str(x["Ma_so"])] = (x["So_nam_nay"], x.get("So_nam_truoc"))
print("IN04 2025:", files)
