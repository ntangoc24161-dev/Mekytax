import openpyxl
B = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\2. HO SO NNT CUNG CAP\2.1. So ke toan tong hop va chi tiet"
for y in ("2024","2025"):
    p = rf"{B}\{y}_So_chi_tiet_TK642.xlsx"
    wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
    for ws in wb.worksheets:
        print("="*78); print(f"{y} TK642  sheet={ws.title}")
        for i,r in enumerate(ws.iter_rows(values_only=True),1):
            cells=[str(c)[:40] for c in r if c is not None]
            if cells: print(f" r{i}:"," | ".join(cells))
    wb.close()
