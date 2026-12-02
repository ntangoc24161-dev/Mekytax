import openpyxl
import build_kq22 as k

for f in sorted(k.OUT.glob("KQ3_*_v6.xlsx")):
    a = openpyxl.load_workbook(str(f).replace("_v6.", "_v5."))
    b = openpyxl.load_workbook(f)
    print("###", f.name[:30], "| sheet khac:", set(a.sheetnames) ^ set(b.sheetnames))
    for s in b.sheetnames:
        if s not in a.sheetnames:
            continue
        x, y = a[s], b[s]
        diff = []
        for r in range(1, max(x.max_row, y.max_row) + 1):
            for c in range(1, max(x.max_column, y.max_column) + 1):
                if s == "KQ3" and c == 31:
                    continue
                p, q = x.cell(r, c).value, y.cell(r, c).value
                if p != q:
                    diff.append((x.cell(r, c).coordinate, p, q))
        if diff:
            print("--", s, "so o khac:", len(diff), "| dong", x.max_row, "->", y.max_row)
            if s != "7_Lech_HDDT_BangKe":
                for ref, p, q in diff[:14]:
                    print("    ", ref, str(p)[:70], "=>", str(q)[:70])
    if "7_Lech_HDDT_BangKe" in b.sheetnames:
        w = b["7_Lech_HDDT_BangKe"]
        for row in w.iter_rows():
            v = [c.value for c in row]
            if str(v[0]).startswith("Q") and "/" in str(v[0]) or (len(v) > 8 and v[8]):
                print("  ", v[0], v[6], v[7], v[8])
