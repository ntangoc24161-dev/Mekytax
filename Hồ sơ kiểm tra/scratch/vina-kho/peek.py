import sys, openpyxl
for p in sys.argv[1:]:
    wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
    print("="*80); print(p.split("\\")[-1])
    for ws in wb.worksheets:
        print(f"-- sheet: {ws.title}  dims={ws.calculate_dimension()}")
        for i, row in enumerate(ws.iter_rows(min_row=1, max_row=12, values_only=True), 1):
            cells = [str(c)[:28] for c in row[:14] if c is not None]
            if cells: print(f"  r{i}:", " | ".join(cells))
    wb.close()
