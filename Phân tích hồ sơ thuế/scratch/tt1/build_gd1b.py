# -*- coding: utf-8 -*-
"""GD1 Thanh Sen MST 3603403068 ky 2024-2025: KQ1.1 (qua build_gd1), KQ1.2, KQ1.3."""
import os, re, datetime, collections, openpyxl
from openpyxl.cell.cell import MergedCell
import build_gd1 as G

CASE, OUT, TPL = G.CASE, G.OUT, G.TPL
MST, TODAY, KYTXT, VER, NAMS = G.MST, G.TODAY, G.KYTXT, G.VER, G.NAMS
INV, XML = G.INV, G.XML
norm, pdate, num, grid, base = G.norm, G.pdate, G.num, G.grid, G.base
write_sheet, header_names = G.write_sheet, G.header_names
BRAIN_BK = r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\ket-qua\cau-thanh\Tong_hop_HDDT_BangKe_3603403068_2024-2025.xlsx"
RULES_XL = r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\thu-muc-mau-ho-so-doanh-nghiep\MAU_FILE_TONG_HOP\Bo_bieu_mau_chuan_phan_tich_ho_so_thue.xlsx"
TPL12 = os.path.join(TPL, "KQ1.2_Kiem_ke_ho_so_NNT.xlsx")
TPL13 = os.path.join(TPL, "KQ1.3_Danh_gia_ho_so.xlsx")


def tk_of(v):
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, int):
        return str(v)
    return str(v or "").strip()


def files_like(sub):
    seen, out = set(), []
    for r in INV:
        rel = norm(r["rel"])
        if sub in rel.lower() and rel.lower().endswith((".xls", ".xlsx")) and r["sha256"] not in seen:
            seen.add(r["sha256"])
            out.append((os.path.join(CASE, rel), rel))
    return out


def co_code(rel):
    n = norm(rel).lower()
    for k, v in [("2.5", "IN02"), ("so_nhat_ky_chung", "IN08"), ("so_cai", "IN08"), ("can_doi", "IN08"),
                 ("cong_no", "IN08"), ("so_chi_tiet", "IN08"), ("ton_kho", "IN09"), ("chi_phi", "IN09"),
                 ("gia_thanh", "IN09"), ("tien_mat", "IN10"), ("tien_gui", "IN11"), ("gdlk", "IN12"),
                 ("lien_ket", "IN12"), ("511", "IN13"), ("632", "IN13")]:
        if k in n:
            return v
    return "Chưa gán IN"


# ---------- doc nguon ----------
def read_nkc():
    lines = []
    skipped = 0
    for p, rel in files_like("so_nhat_ky_chung"):
        g = grid(p)
        for r in g[8:]:
            d = pdate(r[0]) if r else None
            if d is None or d.year not in NAMS:
                if r and len(r) > 5 and tk_of(r[5]):
                    skipped += 1
                continue
            lines.append({"d": d, "so": tk_of(r[2]), "dg": str(r[3] or "").strip(), "tk": tk_of(r[5]),
                          "tkdu": tk_of(r[8]), "no": num(r[11]) or 0.0, "co": num(r[12]) or 0.0,
                          "file": base(rel)})
    return lines, skipped


def read_s08():
    rows = []
    for p, rel in files_like("tien_gui_ngan_hang"):
        for r in grid(p)[8:]:
            d = pdate(r[0]) if r else None
            if d is None or d.year not in NAMS:
                continue
            rows.append({"d": d, "dg": str(r[3] or "").strip(), "thu": num(r[6]) or 0.0,
                         "chi": num(r[7]) or 0.0, "file": base(rel)})
    return rows


def read_stock():
    rows = []
    for p, rel in files_like("ton_kho"):
        m = re.search(r"(2024|2025)", base(rel))
        if not m:
            continue
        found = None
        for r in grid(p):
            lab = " ".join(str(x) for x in r if isinstance(x, str))
            if "tên kho" in lab.lower() and "công ty" in lab.lower():
                found = [x for x in r if isinstance(x, (int, float))]
                break
        if found and len(found) >= 8:
            rows.append({"Nam": int(m.group(1)), "Nhom_hang": "Tổng công ty (dòng Tên kho: Công ty)",
                         "Ton_DK_SL": found[0], "Ton_DK_TT": found[1], "Nhap_SL": found[2], "Nhap_TT": found[3],
                         "Xuat_SL": found[4], "Xuat_TT": found[5], "Ton_CK_SL": found[6], "Ton_CK_TT": found[7],
                         "File_nguon": base(rel)})
    return rows


def read_bk_brain():
    wb = openpyxl.load_workbook(BRAIN_BK, read_only=True, data_only=True)
    out = []
    for sheet, chieu in [("Bang_ke_Mua_vao", "MUA"), ("Bang_ke_Ban_ra", "BAN")]:
        rows = list(wb[sheet].iter_rows(values_only=True))
        for r in rows[7:]:
            if r[0] is None or not re.match(r"^\d+$", str(r[0]).strip()):
                continue
            d = pdate(r[2])
            if d is None or d.year not in NAMS:
                continue
            out.append({"Chieu": chieu, "Nam": d.year, "Quy": (d.month - 1) // 3 + 1, "Thang": d.month,
                        "So_HD": tk_of(r[1]), "Ngay_HD": d, "MST_goc": tk_of(r[3]), "MST_chuan": tk_of(r[4]),
                        "Ten": str(r[5] or "").strip(), "Mat_hang": str(r[6] or "").strip() or None,
                        "GT": num(r[7]), "Thue_suat": r[8], "Thue": num(r[9])})
    return out


def manifest_co():
    rows, n = [], 0
    for r in INV:
        rel = norm(r["rel"])
        if not rel.startswith("2. HO SO NNT CUNG CAP"):
            continue
        n += 1
        ext = os.path.splitext(rel)[1].lower().lstrip(".")
        code = co_code(rel)
        bs = "Có" if re.search(r"bo sung|bổ sung|\bBS\b", rel, re.I) else "Không"
        rows.append({"Ma_nguon": f"D{n:03d}", "Ma_IN": code, "Loai_nguon": "DN", "Dinh_dang": ext.upper(),
                     "Ma_bam": r["sha256"], "Ban_bo_sung": bs,
                     "Xu_ly_nguon": (f"Đã nạp ({code})" if code != "Chưa gán IN" else "Chưa gán IN, cần cán bộ xem"),
                     "File_nguon": rel})
    return rows


def put(ws, label, value, fmt=None):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.strip().startswith(label):
                col = c.column + 1
                while col <= ws.max_column + 2:
                    cell = ws.cell(c.row, col)
                    if isinstance(cell, MergedCell):
                        col += 1
                        continue
                    if cell.value in (None, ""):
                        cell.value = value
                        if fmt:
                            cell.number_format = fmt
                        return True
                    break
                print("KHONG GHI DUOC", label)
                return False
    print("KHONG TIM THAY NHAN", label)
    return False


def parse_in(s):
    s = str(s or "")
    req = set(re.findall(r"IN\d{2}", s))
    for a, b in re.findall(r"IN(\d{2})\s*[–-]\s*IN(\d{2})", s):
        req |= {f"IN{i:02d}" for i in range(int(a), int(b) + 1)}
    return req


def load_rules():
    wb = openpyxl.load_workbook(RULES_XL, read_only=True, data_only=True)
    rules = []
    for r in wb["04_Quy_tac_rui_ro"].iter_rows(values_only=True):
        if r and r[0] and re.match(r"^[A-Z]{2}\d{2}$", str(r[0]).strip()):
            rules.append({"id": str(r[0]).strip(), "nhom": r[1], "ten": r[2], "req_txt": r[6],
                          "goi_y": r[8], "req": parse_in(r[6])})
    return rules


def main():
    # ---- KQ1.1 (dung lai de co du lieu IN01/IN03/IN04/IN05/IN14) ----
    path11, o11 = G.build_kq11()
    in01 = o11["_in01_rows"]
    in14 = o11["_in14_rows"]

    bk = read_bk_brain()
    keys_in01 = {(r["So_HD"].lstrip("0"), (r["MST_DoiTac_chuan"] or "").lstrip("0"), r["Chieu"]) for r in in01}
    keys_bk = set()
    for r in bk:
        key = (r["So_HD"].lstrip("0"), r["MST_chuan"].lstrip("0"), r["Chieu"])
        keys_bk.add(key)
        r["Trang_thai"] = "KHOP" if key in keys_in01 else "CHI_CO_BK"
    chi_co_hddt = [k for k in keys_in01 if k not in keys_bk]

    nkc, nkc_skip = read_nkc()
    s08 = read_s08()
    stock = read_stock()
    tot_no = sum(l["no"] for l in nkc)
    tot_co = sum(l["co"] for l in nkc)
    lech = round(tot_no - tot_co, 2)

    # ---- KQ1.2 ----
    wb = openpyxl.load_workbook(TPL12)
    write_sheet(wb["IN00_Manifest"], manifest_co())

    agg = collections.defaultdict(lambda: [0.0, 0.0])
    for l in nkc:
        a = agg[(l["d"].year, l["d"].month, l["tk"])]
        a[0] += l["no"]
        a[1] += l["co"]
    in08 = [{"Nam": y, "Thang": m, "TK": tk, "PS_No": round(v[0], 2), "PS_Co": round(v[1], 2),
             "Nguon_so": "NKC S03a", "File_nguon": "2024/2025 So nhat ky chung"}
            for (y, m, tk), v in sorted(agg.items())]
    write_sheet(wb["IN08_So_KeToan"], in08)

    write_sheet(wb["IN02_BangKe"], [{
        "Chieu": r["Chieu"], "Nam": r["Nam"], "Quy": r["Quy"], "Thang": r["Thang"], "So_HD": r["So_HD"],
        "Ngay_HD": r["Ngay_HD"], "MST_goc": r["MST_goc"], "MST_chuan": r["MST_chuan"], "Ten_DoiTac": r["Ten"],
        "Mat_hang": r["Mat_hang"], "GT_chua_thue": r["GT"], "Thue_suat": r["Thue_suat"], "Thue_GTGT": r["Thue"],
        "Da_loc_tong_cong": "Có", "Tinh_vao_tong": "Có", "Trang_thai_DC": r["Trang_thai"],
        "File_nguon": "Tong_hop_HDDT_BangKe_3603403068_2024-2025.xlsx (bản đã xử lý)"} for r in bk])

    stock_rows = stock
    write_sheet(wb["IN09_Kho_GiaThanh"], stock_rows)

    cash = [{"Ngay_CT": l["d"], "Nam": l["d"].year, "So_phieu_chi": l["so"], "TK_doi_ung": l["tkdu"],
             "Dien_giai": l["dg"], "So_tien": l["co"], "File_nguon": l["file"]}
            for l in nkc if l["tk"].startswith("1111") and l["co"] > 0]
    write_sheet(wb["IN10_Chi_tien_mat"], cash)

    bank = [{"Ngay": r["d"], "Nam": r["d"].year, "Dien_giai": r["dg"], "Ghi_no": r["thu"], "Ghi_co": r["chi"],
             "Dinh_dang_goc": "Sổ S08-DN (không phải sao kê NH)", "Do_tin_cay_trich": "Chưa đối chiếu sao kê",
             "File_nguon": r["file"]} for r in s08]
    write_sheet(wb["IN11_Sao_ke_NH"], bank)

    write_sheet(wb["IN12_GDLK"], [])

    l511 = [{"Nam": l["d"].year, "Thang": l["d"].month, "Ngay_CT": l["d"], "So_CT": l["so"], "TK": l["tk"],
             "TK_doi_ung": l["tkdu"], "Dien_giai": l["dg"], "PS_Co": l["co"], "PS_No": l["no"],
             "File_nguon": l["file"]} for l in nkc if l["tk"].startswith(("511", "632"))]
    write_sheet(wb["IN13_So_511_632"], l511)

    path12 = os.path.join(OUT, f"KQ1.2_Kiem_ke_ho_so_NNT_{MST}_{KYTXT}_{VER}.xlsx")
    wb.save(path12)

    # ---- thong ke de dung cho KQ1.3 ----
    fy = [r["Nam"] for r in []]
    dates = [r["Ngay_HD"] for r in bk] + [r["Ngay_HD"] for r in in01]
    ky_phu = f"{min(dates):%m/%Y} – {max(dates):%m/%Y}" if dates else "Không có"
    gtgt_keys = set(G.GTGT.keys())
    gtgt_thieu = [f"Q{q}/{y}" for y in NAMS for q in range(1, 5) if (y, q) not in gtgt_keys]
    bctc_thieu = [str(y) for y in NAMS if (y, 0) not in G.BCTC and (y, 0) not in G.TNDN]
    n_bctc_rows = sum(1 for _ in [0])  # placeholder
    nld = G.nld_rows()
    n51 = sum(1 for r in nld if r["Nguon_BK"] == "05-1")
    n52 = sum(1 for r in nld if r["Nguon_BK"] == "05-2")
    cnt = {
        "IN00": 1, "IN01": len(in01), "IN02": len(bk), "IN03": len(G.GTGT),
        "IN04": len(G.BCTC) + len(G.TNDN), "IN05": len(nld), "IN06": len(G.TNCN),
        "IN07": 0, "IN08": len(in08), "IN09": len(stock_rows), "IN10": len(cash), "IN11": len(bank),
        "IN12": 0, "IN13": len(l511), "IN14": len(in14),
    }

    # ---- status kha nang ----
    rules = load_rules()

    def avail(i):
        return cnt.get(i, 0) > 0

    def status(req):
        miss = {i for i in req if not avail(i)}
        part = set()
        if miss and (req - miss):
            st = "Chạy một phần"
        elif miss:
            st = "Bị chặn"
        elif part:
            st = "Chạy một phần"
        else:
            st = "Chạy được ngay"
        return st, miss, part

    for r in rules:
        r["st"], r["miss"], r["part"] = status(r["req"])
    n_ngay = sum(1 for r in rules if r["st"] == "Chạy được ngay")
    n_part = sum(1 for r in rules if r["st"] == "Chạy một phần")
    n_block = sum(1 for r in rules if r["st"] == "Bị chặn")

    # ---- KQ1.3 ----
    wb3 = openpyxl.load_workbook(TPL13)
    ws = wb3["KQ1_Kiem_ke"]
    put(ws, "Mã số thuế", MST)
    put(ws, "Tên người nộp thuế", "CÔNG TY TNHH MÔI TRƯỜNG ĐÔ THỊ THÀNH SEN")
    put(ws, "Kỳ kiểm tra", KYTXT)
    put(ws, "Mức hồ sơ", "D (tạm: có sổ NKC, kho, 511/632, sổ tiền mặt; thiếu sao kê gốc và GDLK)")
    put(ws, "Tiến độ", "Đủ: 6 (IN01, IN02, IN03, IN04, IN08, IN14) | Mỏng: 5 (IN05, IN09, IN10, IN11, IN13) | Thiếu: 2 (IN07, IN12)")
    put(ws, "Tệp được phép phân tích tiếp", "GĐ2 chạy được; GĐ3 chạy một phần (thiếu sao kê gốc NH, GDLK)")
    put(ws, "Phiên bản kết quả", VER)
    put(ws, "Phiên bản biểu mẫu", "Quy trình 1.4 (mẫu KQ1.3)")
    put(ws, "Ngày chạy", TODAY, "dd/mm/yyyy")
    put(ws, "Dữ liệu công ty", "Có (IN02, IN08-IN11, IN13); thiếu IN12")
    put(ws, "Ghi chú", "F0/F1/CA của NNT: không thuộc (âm, theo GĐ1 mục 4); IN07 Phần 1 lập ở GĐ2")

    details = {
        "IN01": ("XLSX (portal CQT)", ky_phu, "Không", "Đủ", "Đã nạp 2 file MUA/BÁN, lọc 2024-2025",
                 "Đã nạp, chưa chuẩn hóa BT6 đầy đủ", "Lọc theo năm ngày lập", f"{len(in01)} dòng HĐ"),
        "IN02": ("XLSX (bảng kê đã xử lý)", "2024–2025", "Không rõ", "Đủ",
                 "Lấy từ bản bảng kê đã xử lý trong brain; chưa đối chiếu với file 2.5 gốc",
                 "Khớp HĐ theo Số HĐ + MST (chưa dùng ký hiệu)", "Trạng thái_DC: KHOP/CHI_CO_BK",
                 f"CHI_CO_HDDT: {len(chi_co_hddt)} HĐ"),
        "IN03": ("XML (tờ khai 842)", "Q1/2024 – Q4/2025", "Không" if not gtgt_thieu else ", ".join(gtgt_thieu),
                 "Đủ" if not gtgt_thieu else "Mỏng", "Lấy bản mới nhất theo ngày lập từng kỳ",
                 "Đã nạp", "Chọn bản hiệu lực", "Chỉ bản CQT (Q3)"),
        "IN04": ("XML (BCTC 402, QTT 892)", "2024 – 2025", "Không" if not bctc_thieu else ", ".join(bctc_thieu),
                 "Đủ", "BCTC/TNDN chọn bản mới nhất mỗi năm; 2024 có 3 bản",
                 "TT200 (B01-DN, [141]) theo cán bộ", "Cần xác nhận bản BCTC 2024 hiệu lực (3 bản)", "Chỉ bản CQT (Q3)"),
        "IN05": ("XML (QTT 953, PL 05-1/05-2)", "2024 – 2025", "Không", "Mỏng",
                 f"NLD 05-1: {n51} dòng; 05-2: {n52} dòng; QTT: 2 năm",
                 "Đã nạp NLD từ XML", "Ánh xạ ct12/ct19 tạm, chưa đối chiếu mẫu TT80",
                 "05-2 chưa có số liệu khấu trừ trong bản ghi"),
        "IN07": ("Chưa nạp (thuộc GĐ2)", "-", "-", "Chưa nhận", "Thuộc GĐ2; kiểm F0/F1/CA của NNT đã chạy: không có",
                 "-", "-", "Kết quả âm: F0 (17.132 dòng), F1 (14.030 dòng), CA (không thấy MST/tên)"),
        "IN08": ("XLSX (S03a NKC)", "2024 – 2025", "Không", "Đủ" if cnt["IN08"] else "Thiếu",
                 f"Tổng PS Nợ {tot_no:,.0f} ; PS Có {tot_co:,.0f} ; lệch {lech:,.2f}",
                 "Đã gộp theo năm/tháng/TK", "Σ Nợ − Σ Có", f"Dòng đọc được {len(nkc)}; bỏ {nkc_skip} dòng không đọc ngày"),
        "IN09": ("XLS (tồn kho tổng)", "2024 – 2025", "Chi phí 621/622/627 tách",
                 "Mỏng" if stock_rows else "Thiếu", "Chỉ có dòng tổng Tên kho: Công ty",
                 "Đã nạp", "Không tách CP", "Thiếu chi tiết giá thành"),
        "IN10": ("XLS (NKC TK 111)", "2024 – 2025", "Không", "Mỏng" if cash else "Thiếu",
                 "Lấy phiếu chi từ NKC; sổ S07a có sẵn nhưng chưa trích",
                 "Chưa phân loại nghiệp vụ", "-", f"{len(cash)} dòng chi"),
        "IN11": ("XLS (S08-DN TK 112)", "2024 – 2025", "Sao kê ngân hàng gốc", "Mỏng" if bank else "Thiếu",
                 "Đây là sổ kế toán, không phải sao kê", "Chưa đối chiếu sao kê", "-", f"{len(bank)} dòng"),
        "IN12": ("Không có file", "-", "2024 – 2025", "Thiếu", "Không có file GDLK trong hồ sơ",
                 "-", "-", "KHÔNG_ĐỦ_DỮ_LIỆU"),
        "IN13": ("XLSX (NKC TK 511/632)", "2024 – 2025", "Không", "Mỏng" if l511 else "Thiếu",
                 "Lấy từ NKC; không có cột HĐ liên quan", "Chưa ghép HĐ", "-", f"{len(l511)} dòng"),
    }
    for row in range(10, 22):
        code = ws.cell(row, 2).value
        if code not in details:
            continue
        fmt, kp, kt, muc, lydo, chuanhoa, viec, ghichu = details[code]
        ws.cell(row, 6).value = fmt
        ws.cell(row, 7).value = kp
        ws.cell(row, 8).value = kt
        ws.cell(row, 9).value = cnt.get(code) if cnt.get(code) else None
        ws.cell(row, 12).value = muc
        ws.cell(row, 13).value = lydo
        ws.cell(row, 14).value = chuanhoa
        ws.cell(row, 15).value = viec
        ws.cell(row, 17).value = ghichu

    # kha nang phan tich
    ws = wb3["KQ1_Kha_nang_phan_tich"]
    put(ws, "Mã số thuế", MST)
    put(ws, "Kỳ kiểm tra", KYTXT)
    put(ws, "Số quy tắc: Chạy ngay", n_ngay)
    put(ws, "Chạy một phần | Bị chặn", f"{n_part} | {n_block}")
    put(ws, "Phiên bản kết quả", VER)
    put(ws, "Phiên bản biểu mẫu", "Quy trình 1.4 (mẫu KQ1.3)")
    put(ws, "Ngày chạy", TODAY, "dd/mm/yyyy")
    put(ws, "Ghi chú", "Chỉ đánh giá khả năng chạy theo nguồn có trong GĐ1; không tính rủi ro")
    rmap = {r["id"]: r for r in rules}
    for row in range(10, 90):
        rid = ws.cell(row, 1).value
        if rid not in rmap:
            continue
        r = rmap[rid]
        ws.cell(row, 8).value = r["st"]
        ws.cell(row, 9).value = ("; ".join(f"{i} (chưa có)" for i in sorted(r["miss"])) or None)
        ws.cell(row, 10).value = ", ".join(sorted(r["miss"])) or None
        ws.cell(row, 11).value = r["goi_y"]

    # de nghi bo sung
    ws = wb3["KQ1_De_nghi_bo_sung"]
    put(ws, "Mã số thuế", MST)
    put(ws, "Kỳ kiểm tra", KYTXT)
    put(ws, "Phiên bản kết quả", VER)
    put(ws, "Phiên bản biểu mẫu", "Quy trình 1.4 (mẫu KQ1.3)")
    put(ws, "Ngày chạy", TODAY, "dd/mm/yyyy")

    def unlock(code):
        return [r["id"] for r in rules if code in r["req"] and r["st"] != "Chạy được ngay"]

    items = [
        ("Giao dịch liên kết (phụ lục GDLK, nếu có)", "IN12", "Không có file GDLK trong hồ sơ",
         "Hướng: công ty cung cấp phụ lục GDLK nếu có quan hệ liên kết; nếu không có thì ghi xác nhận", unlock("IN12"),
         "Q1 (thiếu nguồn ghi KHÔNG_ĐỦ_DỮ_LIỆU)"),
        ("Sao kê ngân hàng gốc TK 112 (kèm UNC)", "IN11", "2.1 có sổ S08 (không phải sao kê)",
         "Hướng: bổ sung sao kê gốc để đối chiếu sổ S08", [r["id"] for r in rules if "IN11" in r["req"]],
         "Kết luận Chắc cho TT01, TT06"),
        ("Xác nhận bản BCTC 2024 hiệu lực (3 bản)", "IN04", "BCTC 2024 có 3 bản",
         "Hướng: cán bộ xác nhận bản dùng đối chiếu; công ty xác nhận mẫu TT200 (B01-DN)", [],
         "Không mở quy tắc; cần cho chỉ tiêu [141] và K6"),
    ]
    for idx, (ten, code, hien, huong, unl, can) in enumerate(items, start=1):
        row = 9 + idx
        ws.cell(row, 1).value = idx
        ws.cell(row, 2).value = ten
        ws.cell(row, 3).value = code
        ws.cell(row, 4).value = hien
        ws.cell(row, 5).value = huong
        ws.cell(row, 6).value = len(unl) if unl else None
        ws.cell(row, 7).value = ", ".join(unl) if unl else None
        ws.cell(row, 8).value = can

    path13 = os.path.join(OUT, f"KQ1.3_Danh_gia_ho_so_{MST}_{KYTXT}_{VER}.xlsx")
    wb3.save(path13)

    print("KQ1.1", path11)
    print("KQ1.2", path12)
    print("KQ1.3", path13)
    print("cnt", cnt)
    print("tot_no", tot_no, "tot_co", tot_co, "lech", lech, "skip", nkc_skip)
    print("gtgt_thieu", gtgt_thieu, "bctc_thieu", bctc_thieu)
    print("bk", len(bk), "chi_co_hddt", len(chi_co_hddt), "in01", len(in01))
    print("rules ngay/part/block", n_ngay, n_part, n_block)


if __name__ == "__main__":
    main()
