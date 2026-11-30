import json, os, re, shutil, datetime
import openpyxl
from openpyxl.styles import Font

BR = r"D:/SECOND BRAIN/javis-os/brains/Phân tích hồ sơ thuế"
TPL = BR + "/thu-muc-mau-ho-so-doanh-nghiep/MAU_FILE_TONG_HOP"
OUT = BR + "/ket-qua"
MST = "3603698904"
NAME = "Phúc Nguyên Tiến"
KY = "2020-2025"
VER = "v1"
TNR = Font(name="Times New Roman")
m = json.load(open(BR + "/.work/gd1/manifest.json", encoding="utf-8"))

def ma_in(rel):
    r = rel.lower()
    top = rel.split("\\")[0]
    if top.startswith("1. "):
        if "gtgt" in r: return "IN03"
        if "tndn" in r or "bctc" in r: return "IN04"
        if "tncn" in r or "qtt" in r: return "IN05"
        if "1.2." in rel: return "IN01"
        if "1.3." in rel: return "IN14"
        if "1.4." in rel: return "IN05"
        return "Khác"
    if top.startswith("2. "):
        if "2.5" in rel: return "IN02"
        if "2.1" in rel: return "IN08"
        if "2.2" in rel: return "IN09"
        if "2.3" in rel: return "IN11"
        if "cty gui" in r and "bang ke" in r.replace("ả","a"): return "IN02"
        return "Khác"
    if top.startswith("3. "):
        if "ncc" in r or "cvcbrr" in r: return "IN07"
        return "Khác"
    return "Khác (kết quả cũ)"

def loai(rel):
    top = rel.split("\\")[0]
    if top.startswith("1. ") or top.startswith("3. "): return "CQT"
    if top.startswith("2. "): return "DN"
    return "Kết quả cũ, không phải nguồn"

# ---------- KQ1.1 ----------
dst11 = f"{OUT}/KQ1.1_Kiem_ke_CQT_{MST}_{KY}_{VER}.xlsx"
shutil.copy(f"{TPL}/KQ1.1_Kiem_ke_CQT.xlsx", dst11)
wb = openpyxl.load_workbook(dst11)
ws = wb["IN00_Manifest"]
ws["A1"] = ws["A1"].value.replace("[MST]", MST).replace("[KY]", KY).replace("[NGAY]", datetime.date.today().strftime("%d/%m/%Y"))
ws.delete_rows(3, 1)  # bỏ dòng ví dụ (Q18)
for i, x in enumerate(m, 1):
    rel = x["rel"]
    row = [f"N{i:03d}", ma_in(rel), loai(rel), os.path.splitext(rel)[1].lstrip(".").lower() or "không",
           datetime.datetime.strptime(x["mtime"], "%Y-%m-%d"), None, None, x["sha256"],
           "Có" if re.search(r"bo sung|bổ sung", rel, re.I) else "Không", None, None, None,
           "Chưa nạp", "Chưa đọc nội dung; chỉ ghi nhận file", rel]
    for j, v in enumerate(row, 1):
        c = ws.cell(row=2 + i, column=j, value=v)
        c.font = TNR
        if j == 5: c.number_format = "dd/mm/yyyy"
wb.save(dst11)

# ---------- KQ1.2 (IN00 only; other IN sheets not yet loaded) ----------
dst12 = f"{OUT}/KQ1.2_Kiem_ke_ho_so_NNT_{MST}_{KY}_{VER}.xlsx"
shutil.copy(f"{TPL}/KQ1.2_Kiem_ke_ho_so_NNT.xlsx", dst12)
wb = openpyxl.load_workbook(dst12)
ws = wb["IN00_Manifest"]
ws["A1"] = ws["A1"].value.replace("[MST]", MST).replace("[KY]", KY).replace("[NGAY]", datetime.date.today().strftime("%d/%m/%Y"))
ws.delete_rows(3, 1)
dn = [x for x in m if x["rel"].startswith("2. ")]
for i, x in enumerate(dn, 1):
    rel = x["rel"]
    row = [f"N{i:03d}", ma_in(rel), "DN", os.path.splitext(rel)[1].lstrip(".").lower() or "không",
           datetime.datetime.strptime(x["mtime"], "%Y-%m-%d"), None, None, x["sha256"],
           "Có" if re.search(r"bo sung|bổ sung", rel, re.I) else "Không", None, None, None,
           "Chưa nạp", "Chưa đọc nội dung; chỉ ghi nhận file", rel]
    for j, v in enumerate(row, 1):
        c = ws.cell(row=2 + i, column=j, value=v); c.font = TNR
        if j == 5: c.number_format = "dd/mm/yyyy"
wb.save(dst12)

# ---------- KQ1.3 ----------
from collections import Counter
cnt = Counter(ma_in(x["rel"]) for x in m)
dst13 = f"{OUT}/KQ1.3_Danh_gia_ho_so_{MST}_{KY}_{VER}.xlsx"
shutil.copy(f"{TPL}/KQ1.3_Danh_gia_ho_so.xlsx", dst13)
wb = openpyxl.load_workbook(dst13)
ws = wb["KQ1_Kiem_ke"]
today = datetime.date.today().strftime("%d/%m/%Y")
vals = {("C", 2): MST, ("J", 2): NAME,
        ("C", 3): KY, ("J", 3): "B (tạm). C chưa đạt: không thấy TK 632 và GDLK (IN12)",
        ("C", 4): "IN đủ: 01,03,05,07,14 | Mỏng: 02,04,08,09,10,11,13 | Chưa nhận: 12",
        ("J", 4): "Mới nhất: file TMS 24/05/2026 (manifest)",
        ("C", 5): VER, ("J", 5): "1.4",
        ("C", 6): today, ("J", 6): "Một phần",
        ("C", 7): "Có, theo bảng khả năng (không gồm IN12 và TK 632)",
        ("J", 7): "F0/F1/CA: 0 dòng MST 3603698904 trên sheet F0, F1 (CVCBRR) và sổ Công an. Năm BCTC 2025 không có trong thư mục 1.1."}
for (col, r), v in vals.items():
    ws[f"{col}{r}"] = v
    ws[f"{col}{r}"].font = TNR
wb.save(dst13)
print("OUT files written")
print("IN counts:", dict(cnt))
