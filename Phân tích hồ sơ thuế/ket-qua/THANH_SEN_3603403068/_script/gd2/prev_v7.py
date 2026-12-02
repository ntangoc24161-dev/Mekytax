import kq3_data as K
d = K.collect()
s = lambda l: f"{sum(K.f(x['GT_chua_thue']) for x in l):,.0f}"
print("only_bk", len(d["only_bk"]), s(d["only_bk"]), "| only_hd", len(d["only_hd"]), s(d["only_hd"]))
print("renum", [(a["So_HD"], b["So_HD"], f"{K.f(a['GT_chua_thue']):,.0f}") for a, b in d["renum"]])
print("top5", d["top5_ratio"], d["n_sup"])
import openpyxl, build_kq22 as k
w = openpyxl.load_workbook(r"" + str(k.OUT / "KQ3_Ket_luan_danh_gia_3603403068_2024-2025_v6.xlsx"), read_only=True, data_only=True)["KQ3"]
rows = list(w.iter_rows(values_only=True))
print([f"{i}:{v}" for i, v in enumerate(rows[8]) if v])
for r in rows[9:]:
    if r[3] and r[3] in ("GT04","GT07","GT08","GT09","TT03","TT05","TN06","TN17","TN18","KH01","KH04","HD04","DQ04","KH02"):
        print(r[3], "|", str(r[4])[:90], "|", r[14], "|", r[18], r[19], r[20], "|", r[21])
print("--- ten quy tac nhom KH/TT/TN/LS/DT")
for r in rows[9:]:
    if r[3] and r[3][:2] in ("KH", "TT", "DT", "LS"):
        print("  ", r[3], str(r[4])[:100], "|", r[14])
