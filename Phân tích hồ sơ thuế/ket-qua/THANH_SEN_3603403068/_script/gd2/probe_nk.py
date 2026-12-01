import openpyxl
import xlrd
import build_kq22 as k

F = k.m.F21
for p in sorted(F.glob("*mua_hang*")) + sorted(F.glob("*MUA_HANG*")):
    if p.suffix == ".xls":
        b = xlrd.open_workbook(p)
        sheets = [(s.name, s.nrows, [s.row_values(i) for i in range(s.nrows)]) for s in b.sheets()]
    else:
        w = openpyxl.load_workbook(p, data_only=True)
        sheets = [(s.title, s.max_row, [list(r) for r in s.iter_rows(values_only=True)]) for s in w]
    seen = set()
    for name, n, rows in sheets:
        if p.name.lower() in seen:
            continue
        print("=====", p.name, name, n)
        for r in rows[:12] + rows[-4:]:
            v = [x for x in r if x not in (None, "")]
            if v:
                print("  ", v[:16])
w = openpyxl.load_workbook(k.K11, read_only=True)["IN01_HDDT"]
rows = list(w.iter_rows(min_row=2, values_only=True))
h = rows[0]
for c in ("Mat_hang", "So_luong", "Don_gia"):
    print(c, sum(r[h.index(c)] not in (None, "") for r in rows[1:]), "/", len(rows) - 1)
d = k.m.F21.parents[1]
for p in sorted(d.rglob("*")):
    if p.is_file() and any(t in p.name.upper() for t in ("HDDT", "CHI TIET", "CHITIET", "CHI_TIET")) and "2.1" not in str(p.parent):
        print("  ", p.relative_to(d), p.stat().st_size)
