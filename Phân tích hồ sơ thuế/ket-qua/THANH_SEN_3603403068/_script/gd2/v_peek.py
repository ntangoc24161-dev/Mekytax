import openpyxl
import build_gd1 as b
for p in sorted(b.RAW.rglob("*")):
    rel = str(p.relative_to(b.RAW))
    if "1.2." in rel and p.is_file():
        print("FILE", p.name, p.stat().st_size)
        if p.suffix.lower() in (".xlsx", ".xlsm"):
            wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
            for ws in wb.worksheets:
                rows = list(ws.iter_rows(values_only=True))
                print("  sheet", ws.title, len(rows))
                shown = 0
                for i, r in enumerate(rows, 1):
                    v = [str(x)[:16] for x in r if x not in (None, "")]
                    if v:
                        print("    ", i, v[:22]); shown += 1
                    if shown >= 6:
                        break
