import openpyxl
import build_kq22 as k

SO = {"846", "863", "94", "1880", "1921", "1366", "829", "515"}
MST = {"2200729805", "3800889993", "8840308186001", "8103420709", "6400301806", "3002166133"}
src = k.RAW if hasattr(k, "RAW") else None
print("K11", k.K11)
wb = openpyxl.load_workbook(k.K11, read_only=True)
ws = wb["IN01_HDDT"]
hdr = [c.value for c in next(ws.iter_rows(min_row=2, max_row=2))]
files = set()
for i, r in enumerate(ws.iter_rows(min_row=3, values_only=True), 3):
    x = dict(zip(hdr, r))
    if x["Chieu"] == "MUA" and str(x["So_HD"]) in SO and str(x["MST_NB"]).replace("-", "") in MST:
        print("IN01 row", i, x["So_HD"], x["MST_NB"], "GT", x["GT_chua_thue"], "Thue", x["Thue_GTGT"], "TT", x["Tong_TT"], x["Trang_thai_HD"])
        files.add(x["File_nguon"])
import pathlib
root = next(p for p in pathlib.Path(r"G:\Other computers\My Laptop").rglob("3603403068*") if p.is_dir()) if False else None
print(files)

# nơi KQ2 chứa số tĩnh / công thức liên quan
for f in sorted(k.OUT.glob("KQ2.*_v2.xlsx")):
    wb = openpyxl.load_workbook(f)
    print("##", f.name)
    for s in wb:
        hits = []
        n_f = sum(1 for row in s.iter_rows() for c in row if str(c.value).startswith("="))
        for row in s.iter_rows():
            for c in row:
                v = str(c.value or "")
                if v.replace("-", "") in MST:
                    hits.append(c.coordinate)
        print("  ", s.title, s.max_row, "cong thuc", n_f, "| MST o:", hits[:10], len(hits))
