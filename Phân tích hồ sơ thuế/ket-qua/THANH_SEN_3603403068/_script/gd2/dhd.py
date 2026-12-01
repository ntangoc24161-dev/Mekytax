import openpyxl, build_kq22 as k
ws = openpyxl.load_workbook(k.K11, read_only=True)["IN01_HDDT"]
rows = list(ws.iter_rows(min_row=2, values_only=True)); h = rows[0]
d = [dict(zip(h, r)) for r in rows[1:]]
dhd = [x for x in d if x["Chieu"] == "MUA" and "3701623008" in str(x["MST_NB"])]
hit = [x for x in d if str(x["So_HD"]).lstrip("0") == "3955"]
near = [x for x in d if abs(float(x["GT_chua_thue"] or 0) - 491879677) < 5 or str(x["Ngay_HD"])[:10] == "2025-11-25" and x in dhd]
print("so HD 3955:", [(x["Chieu"], x["MST_NB"], x["Ten_NB"][:30], str(x["Ngay_HD"])[:10], x["GT_chua_thue"], x["Trang_thai_HD"], x["Tinh_vao_tong"]) for x in hit])
print("cung tien / cung ngay:", [(x["So_HD"], str(x["Ngay_HD"])[:10], x["GT_chua_thue"], x["Trang_thai_HD"], x["Tinh_vao_tong"]) for x in near])
print("DHD HDDT 11/2025:", [(x["So_HD"], str(x["Ngay_HD"])[:10], x["GT_chua_thue"], x["Trang_thai_HD"], x["Tinh_vao_tong"]) for x in dhd if "2025-10-15" < str(x["Ngay_HD"])[:10] <= "2025-12-31"])
bk = k.load(k.K12, "IN02_BangKe")
print("bang ke:", [(x["Nam"], x["Ky_hieu_HD"] if "Ky_hieu_HD" in x else None, x["So_HD"], str(x["Ngay_HD"])[:10], x["GT_chua_thue"], x["Thue_GTGT"]) for x in bk if str(x["So_HD"]).lstrip("0") == "3955"])
