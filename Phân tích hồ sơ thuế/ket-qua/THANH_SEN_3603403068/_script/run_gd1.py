"""Chạy GĐ1 v1.4 cho THANH_SEN: ghi KQ1.1, KQ1.2, KQ1.3 v2 vào brain ket-qua\\THANH_SEN_3603403068\\."""
import re, datetime as dt
from collections import Counter
import openpyxl
import build_gd1 as b
import build_gd1b as p

OUT, MST, KY, VER = b.OUT, b.MST, b.KY, b.VER
TAG = f"{MST}_{KY}_{VER}"
TODAY = dt.date.today()

manifest, cqt_man, dn_man = b.main()

gtgt, bctc, tndn, tncn = p.load_xml()
rows_in03 = p.in03_rows(gtgt)
rows_in04 = p.in04_rows(bctc, tndn)
rows_in05 = p.in05_rows(tncn)
rows_in01 = p.in01_rows()
rows_in02 = p.in02_rows()
rows_in14 = p.in14_rows()
print("IN01", len(rows_in01), "IN02", len(rows_in02), "IN03", len(rows_in03),
      "IN04", len(rows_in04), "IN05", len(rows_in05), "IN14", len(rows_in14))

PARSED = {
    "IN01": len(rows_in01), "IN02": len(rows_in02), "IN03": len(rows_in03),
    "IN04": len(rows_in04), "IN05": len(rows_in05), "IN14": len(rows_in14),
}
PRESENT_NOT_PARSED = {"IN08", "IN09", "IN10", "IN11", "IN13"}
MISSING = {"IN12"}  # GDLK: không có file nào
PARTIAL_NOTE = {
    "IN05": "chỉ có QTT, thiếu NLD 05-1/05-2",
    "IN13": "có sổ chi tiết bán hàng (511), thiếu TK 632",
    "IN07": "chỉ có danh bạ ĐKKD, thiếu CVCBRR và Công an",
}

# ---------- file 1: KQ1.1 ----------
f11 = p.copy_template("KQ1.1_Kiem_ke_CQT.xlsx", f"KQ1.1_Kiem_ke_CQT_{MST}_{KY}_{VER}.xlsx")
wb = openpyxl.load_workbook(f11)
b.fill_placeholders(wb["IN00_Manifest"], {"[MST]": MST, "[KY]": KY, "[NGAY]": TODAY.isoformat(), "v1": VER})
b.write_table(wb["IN00_Manifest"], 2, cqt_man)
b.write_table(wb["IN01_HDDT"], 2, rows_in01)
b.write_table(wb["IN03_ToKhai_GTGT"], 2, rows_in03)
b.write_table(wb["IN04_BCTC_TNDN"], 2, rows_in04)
b.write_table(wb["IN05_NLD_TNCN"], 2, rows_in05)
b.write_table(wb["IN14_TMS_Nghia_vu"], 2, rows_in14)
wb.save(f11)
print("saved", f11.name)

# ---------- file 2: KQ1.2 ----------
f12 = p.copy_template("KQ1.2_Kiem_ke_ho_so_NNT.xlsx", f"KQ1.2_Kiem_ke_ho_so_NNT_{MST}_{KY}_{VER}.xlsx")
wb = openpyxl.load_workbook(f12)
b.fill_placeholders(wb["IN00_Manifest"], {"[MST]": MST, "[KY]": KY, "[NGAY]": TODAY.isoformat(), "v1": VER})
b.write_table(wb["IN00_Manifest"], 2, dn_man)
b.write_table(wb["IN02_BangKe"], 2, rows_in02)
for sh in ["IN08_So_KeToan", "IN09_Kho_GiaThanh", "IN10_Chi_tien_mat", "IN11_Sao_ke_NH", "IN12_GDLK", "IN13_So_511_632"]:
    # chưa bóc chi tiết: giữ tiêu đề, không để dòng ví dụ giả
    ws = wb[sh]
    if ws.max_row > 2:
        ws.delete_rows(3, ws.max_row - 2)
wb.save(f12)
print("saved", f12.name)

# ---------- file 3: KQ1.3 ----------
f13 = p.copy_template("KQ1.3_Danh_gia_ho_so.xlsx", f"KQ1.3_Danh_gia_ho_so_{MST}_{KY}_{VER}.xlsx")
wb = openpyxl.load_workbook(f13)
ws = wb["KQ1_Kiem_ke"]
p.fill_label_values(ws, {"Mã số thuế": MST, "Tên người nộp thuế": b.TEN,
                         "Kỳ kiểm tra": KY, "Phiên bản kết quả": VER,
                         "Phiên bản biểu mẫu": "1.4", "Ngày chạy": TODAY.isoformat()})
# mức hồ sơ A-E (theo GĐ1 skill): A = chỉ CQT; B = CQT + bảng kê DN; C cần IN08 + IN13 đầy đủ
muc = "B"
ly_muc = ("B: có HĐĐT, tờ khai, BCTC, bảng kê DN (IN02). Chưa đạt C: IN08 đã nhận nhưng chưa bóc, "
          "IN13 chỉ có TK 511, thiếu TK 632")
p.fill_label_values(ws, {"Mức hồ sơ": muc})

# Trạng thái từng nguồn
def status_for(in_code):
    if in_code in PARSED and PARSED[in_code] > 0:
        n = PARSED[in_code]
        if in_code in PARTIAL_NOTE:
            return "Mỏng", PARTIAL_NOTE[in_code]
        return ("Đủ" if n >= 12 else "Mỏng"), f"{n} dòng đã nạp"
    if in_code in PRESENT_NOT_PARSED:
        return "Mỏng", "đã nhận file, chưa bóc chi tiết"
    if in_code == "IN07":
        return "Mỏng", PARTIAL_NOTE["IN07"]
    return "Chưa nhận", "không có file trong thư mục hồ sơ"

in_list = [f"IN{str(i).zfill(2)}" for i in range(1, 15)]
kiem_ke = []
for i, code in enumerate(in_list, 1):
    st, note = status_for(code)
    kq = "CQT" if code in ("IN01", "IN03", "IN04", "IN05", "IN14") else ("DN" if code in ("IN02", "IN08", "IN09", "IN10", "IN11", "IN12", "IN13") else "CQT")
    kiem_ke.append({"STT": i, "Mã IN": code, "Loại hồ sơ": code, "Tệp nguồn": "; ".join(sorted({m["File_nguon"].split("/")[-1][:60] for m in manifest if m["Ma_IN"]==code and not m["Xu_ly_nguon"].startswith(("Bỏ","Kết"))})[:4]),
                    "Nguồn gốc": kq, "Định dạng": "", "Kỳ phủ": "2022-2026 (theo tờ khai)" if code in ("IN03", "IN04", "IN05") else "2024-2025",
                    "Kỳ còn thiếu": "" if st == "Đủ" else "cần bổ sung hoặc bóc chi tiết",
                    "Số dòng thực": PARSED.get(code, 0),
                    "Số dòng thiếu MST/ký hiệu": "", "Có bản bổ sung": "Có" if code == "IN03" else "Không",
                    "Mức": st, "Lý do mức": note, "Trạng thái chuẩn hóa": "Đã chuẩn hóa" if code in PARSED and PARSED[code] else "Chưa chuẩn hóa",
                    "Việc chuẩn hóa": "" if code in PARSED and PARSED[code] else "bóc chi tiết hoặc yêu cầu DN gửi"})
# ghi bảng kiểm kê, không xóa dòng ngoài bảng
hdr_row = None
for r in range(1, ws.max_row + 1):
    if ws.cell(r, 1).value == "STT":
        hdr_row = r
        break
b.write_table(ws, hdr_row, kiem_ke)

# Khả năng chạy 80 quy tắc (dòng 10-89 của sheet KQ1_Kha_nang_phan_tich)
usable = {k for k, v in PARSED.items() if v > 0 and k not in PARTIAL_NOTE}
partial_in = set(PARTIAL_NOTE.keys())
ws2 = wb["KQ1_Kha_nang_phan_tich"]
cnt = Counter()
unlock = Counter()  # IN thiếu -> số quy tắc bị chặn/một phần vì IN đó
for r in range(10, ws2.max_row + 1):
    rid = ws2.cell(r, 1).value
    dneed = ws2.cell(r, 4).value
    if not rid or not dneed:
        continue
    codes = set()
    for m in re.finditer(r"IN(\d{2})\s*[–-]\s*IN(\d{2})", str(dneed)):
        codes |= {f"IN{i:02d}" for i in range(int(m.group(1)), int(m.group(2)) + 1)}
    codes |= {f"IN{m}" for m in re.findall(r"IN(\d{2})", str(dneed))}
    if not codes:
        codes = set()
    ok = {c for c in codes if c in usable}
    if codes and ok == codes:
        status = "Chạy được ngay"
    elif codes and ok:
        status = "Chạy một phần"
    elif codes:
        status = "Bị chặn"
    else:
        status = "Chạy được ngay"  # quy tắc không cần IN riêng (ví dụ DQ nội bộ)
    cnt[status] += 1
    missing = sorted(codes - ok)
    for c in missing:
        unlock[c] += 1
    ws2.cell(r, 8, status).font = b.FONT
    ws2.cell(r, 9, "; ".join(missing) if missing else "").font = b.FONT
    ws2.cell(r, 10, ", ".join(missing) if missing else "").font = b.FONT
    ws2.cell(r, 11, ("Bổ sung " + ", ".join(missing) + " để mở khóa") if missing else "").font = b.FONT
p.fill_label_values(ws2, {"Số quy tắc: Chạy ngay": str(cnt.get("Chạy được ngay", 0)),
                          "Chạy một phần": f"{cnt.get('Chạy một phần',0)} | {cnt.get('Bị chặn',0)}",
                          "Bị chặn": "",
                          "Mã số thuế": MST, "Kỳ kiểm tra": KY,
                          "Phiên bản kết quả": VER, "Ngày chạy": TODAY.isoformat()})

# Đề nghị bổ sung (xếp theo số quy tắc mở khóa)
de_nghi = []
lookup = {
    "IN11": ("Sao kê ngân hàng gốc (Excel theo từng TK 1121, và UNC)", "2.3 (chưa có thư mục)"),
    "IN13": ("Sổ chi tiết TK 632 (giá vốn) 2024-2025", "2.1"),
    "IN12": ("Phụ lục giao dịch liên kết (mẫu 01, 02, 03 NĐ 132/2020)", "2.x (chưa có)"),
    "IN05": ("Phụ lục 05-1/05-2 BK-TNCN (danh sách người lao động)", "1.1 hoặc 3.3"),
    "IN07": ("Sổ CVCBRR (F0, F1) và công văn Công an (nguồn nội bộ, không phải DN)", "3.1 (nội bộ)"),
    "IN08": ("Sổ kế toán chi tiết đã bóc (NKC, sổ cái) - file đã có, cần bóc", "2.1 (nội bộ, đã có file)"),
    "IN09": ("Sổ XNT kho và bảng giá thành - file đã có, cần bóc", "2.2 (nội bộ, đã có file)"),
    "IN10": ("Sổ quỹ tiền mặt TK 1111 - file đã có, cần bóc", "2.1 (nội bộ, đã có file)"),
    "IN11": ("Sổ tiền gửi TK 1121 - file đã có, cần bóc đối chiếu", "2.1 (nội bộ, đã có file)"),
}
order = sorted(unlock.items(), key=lambda kv: -kv[1])
for c, n in order:
    if c in lookup:
        ten, nguon = lookup[c]
        de_nghi.append({"Ưu tiên": len(de_nghi) + 1, "Tên tài liệu / hồ sơ cần bổ sung": ten,
                        "Mã IN": c, "Tệp nguồn": nguon, "Hướng bổ sung": "xem cột tên",
                        "Số quy tắc mở khóa": n, "Danh sách quy tắc được mở khóa": "",
                        "Căn cứ yêu cầu": "tự tính từ Khả năng chạy"})
ws3 = wb["KQ1_De_nghi_bo_sung"]
hdr3 = None
for r in range(1, ws3.max_row + 1):
    if ws3.cell(r, 1).value == "Ưu tiên":
        hdr3 = r
        break
if hdr3 is None:
    hdr3 = 9
b.write_table(ws3, hdr3, de_nghi)
p.fill_label_values(ws3, {"Mã số thuế": MST, "Kỳ kiểm tra": KY, "Phiên bản kết quả": VER})
wb.save(f13)
print("saved", f13.name, "rules:", dict(cnt), "unlock:", dict(unlock))
