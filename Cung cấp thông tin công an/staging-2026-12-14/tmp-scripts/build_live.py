import openpyxl, shutil, os, tempfile, json, re, csv
src = "I:/My Drive/HS CONG AN-2025-2026/HS CUNG CAP CA 2026/Bao_cao_cong_van.xlsx"
d = tempfile.mkdtemp(prefix="bcv_read_")
dst = os.path.join(d, "live_copy.xlsx")
shutil.copy2(src, dst)
wb = openpyxl.load_workbook(dst, read_only=True, data_only=True)
ws = wb["NHAP_HO_SO"]
rows = list(ws.iter_rows(min_row=1, max_row=960, values_only=True))
for i in range(2,6):
    print("HDR", i+1, [str(x)[:18] for x in rows[i][:27]])
out = {}
for i in range(861, 951):
    r = rows[i]
    out[i+1] = [("" if v is None else str(v)) for v in r[:27]]
json.dump(out, open("live_rows_862_950.json","w",encoding="utf-8"), ensure_ascii=False, indent=0)
print("saved", len(out), "rows; copy at", dst)
