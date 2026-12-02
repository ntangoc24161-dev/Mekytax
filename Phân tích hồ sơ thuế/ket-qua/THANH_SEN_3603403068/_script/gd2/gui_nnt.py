"""Bản gửi công ty: danh mục câu hỏi + phụ lục chứng từ, không chứa thông tin nội bộ.

python gui_nnt.py data.pkl <thư mục kết quả> <tệp xuất>
"""
import datetime as dt
import pickle
import re
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

sys.dont_write_bytecode = True
G = r"C:\Users\NGOC\AppData\Local\Temp\claude\a2b4d22cdbbab54f\7ea293f8-02f5-4283-908d-3f219a02ab52\scratchpad\thanhsen\gd2"
sys.path.insert(0, G)
import build_books as m  # noqa: E402

TEN = "CÔNG TY TNHH MÔI TRƯỜNG ĐÔ THỊ THÀNH SEN"
MST = "3603403068"
F = "Times New Roman"
VIEN = Side(style="thin", color="A6A6A6")
KHUNG = Border(left=VIEN, right=VIEN, top=VIEN, bottom=VIEN)


def ngay(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return v
    x = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})", str(v or ""))
    return dt.date(int(x[3]), int(x[2]), int(x[1])) if x else v


def o(ws, r, c, v, dam=False, nen=None, mau="000000", co=10, nghieng=False, giua=False, vien=True):
    x = ws.cell(r, c, v)
    x.font = Font(name=F, size=co, bold=dam, color=mau, italic=nghieng)
    x.alignment = Alignment(wrap_text=True, vertical="center" if giua else "top", horizontal="center" if giua else None)
    if vien:
        x.border = KHUNG
    if nen:
        x.fill = PatternFill("solid", fgColor=nen)
    if isinstance(v, (int, float)) and not isinstance(v, bool) and abs(v) >= 1000:
        x.number_format = "#,##0;-#,##0"
    if isinstance(v, (dt.datetime, dt.date)):
        x.number_format = "dd/mm/yyyy"
    return x


def gop(ws, r, text, cot, cao=None, **kw):
    o(ws, r, 1, text, vien=False, **kw)
    if cot > 1:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cot)
    if cao:
        ws.row_dimensions[r].height = cao


NHOM_SHEET = {"Thuế GTGT, hóa đơn": ("A_Thue_GTGT_Hoa_don", "THUẾ GIÁ TRỊ GIA TĂNG VÀ HÓA ĐƠN"),
              "Doanh thu, hợp đồng": ("B_Doanh_thu_Cong_no", "DOANH THU, HỢP ĐỒNG, CÔNG NỢ VÀ TIỀN ỨNG TRƯỚC"),
              "Công nợ, tiền ứng trước": ("B_Doanh_thu_Cong_no", "DOANH THU, HỢP ĐỒNG, CÔNG NỢ VÀ TIỀN ỨNG TRƯỚC"),
              "Giá vốn, báo cáo tài chính": ("C_Gia_von_Chi_phi", "GIÁ VỐN, CHI PHÍ, TỒN KHO VÀ BÁO CÁO TÀI CHÍNH"),
              "Thanh toán, người bán": ("D_Thanh_toan_Nguoi_ban", "THANH TOÁN VÀ NGƯỜI BÁN"),
              "Lao động, tiền lương": ("E_Lao_dong_TNCN", "LAO ĐỘNG, TIỀN LƯƠNG VÀ THUẾ THU NHẬP CÁ NHÂN"),
              "Lãi vay, tài sản": ("F_Lai_vay_Tai_san", "LÃI VAY VÀ TÀI SẢN")}


class PhuLuc:
    """Một phần của sheet nhóm, ứng với một câu hỏi; mỗi dòng có mã <câu>.<số>."""

    def __init__(self, so, nhom, ten):
        self.so, self.nhom, self.ten, self.cac_bang = so, nhom, ten, []
        self.sheet, self.dong_dau, self.so_dong = NHOM_SHEET[nhom][0], 1, 0

    def bang(self, cot, dong, rong=None, ghi_chu=None, tong=()):
        self.cac_bang.append((tuple(cot), [tuple(r) for r in dong], tuple(rong or ()), ghi_chu, tuple(tong)))


def ghi_nhom(wb, ten_sheet, tieu_de, cac_phan):
    """Mọi bảng trong sheet có hai cột giải trình ở cùng vị trí; bảng ít cột thì cột cuối được gộp cho đủ rộng."""
    ws = wb.create_sheet(ten_sheet)
    K = max(len(b[0]) for p in cac_phan for b in p.cac_bang)
    rong = [9] + [0] * K
    for p in cac_phan:
        for cot, _, w, _, _ in p.cac_bang:
            for c, x in enumerate(w):
                # cột cuối của bảng ngắn được gộp sang phải nên không ép cột đó rộng
                if len(cot) == K or c < len(cot) - 1:
                    rong[c + 1] = max(rong[c + 1], x)
    rong = [w or 16 for w in rong]
    c_gt, c_ct = K + 2, K + 3
    for c, w in enumerate(rong + [34, 20], 1):
        ws.column_dimensions[L(c)].width = w
    gop(ws, 1, tieu_de, c_ct, 24, dam=True, co=13, mau="1F4E78")
    r = 3
    for so_phan, p in enumerate(cac_phan, 1):
        p.dong_dau, n = r, 0
        gop(ws, r, f"PHẦN {so_phan} - CÂU {p.so}. {p.ten}", c_ct, 15 * (1 + len(p.ten) // 120) + 6, dam=True, mau="FFFFFF")
        ws.cell(r, 1).fill = PatternFill("solid", fgColor="1F4E78")
        r += 1
        for cot, dong, w, ghi_chu, tong in p.cac_bang:
            k = len(cot)
            if ghi_chu:
                gop(ws, r, ghi_chu, c_ct, 15 * (1 + len(ghi_chu) // 130) + 3, nghieng=True)
                r += 1

            def hang(gia_tri, **kw):
                for c in range(1, c_ct + 1):
                    if c <= k + 1:
                        v = gia_tri[c - 1]
                    elif c <= K + 1:
                        v = None
                    else:
                        v = gia_tri[k + 1 + (c - c_gt)]
                    o(ws, r, c, v, **kw)
                if k < K:
                    ws.merge_cells(start_row=r, start_column=k + 1, end_row=r, end_column=K + 1)

            hang(("Mã dòng",) + cot + ("Giải trình của công ty", "Chứng từ kèm theo"), dam=True, nen="D9E1F2", giua=True)
            r += 1
            d0 = r
            for row in dong:
                n += 1
                hang((f"{p.so}.{n}",) + row + (None, None))
                dai = max((len(str(v)) / max(rong[c + 1] * 1.1, 8) for c, v in enumerate(row) if isinstance(v, str)), default=0)
                if dai > 1:
                    ws.row_dimensions[r].height = 14 * min(6, int(dai) + 1)
                r += 1
            if tong and r > d0:
                hang(("Cộng",) + tuple(f"=SUM({L(c + 2)}{d0}:{L(c + 2)}{r-1})" if c in tong else None for c in range(k)) + (None, None), dam=True)
                for c in tong:
                    ws.cell(r, c + 2).number_format = "#,##0;-#,##0"
                r += 1
            r += 1
        p.so_dong = n
        r += 1
    return ws


def bang_sheet(ws, bat_dau, so_cot):
    """Đọc bảng ngay sau dòng tiêu đề có ô đầu = bat_dau[0] (sau dòng nhãn chứa bat_dau[1])."""
    rows = list(ws.iter_rows(values_only=True))
    i = 0
    if bat_dau[1]:
        i = next(k for k, r in enumerate(rows) if bat_dau[1] in str(r[0] or ""))
    h = next(k for k in range(i, len(rows)) if rows[k][0] == bat_dau[0])
    out = []
    for r in rows[h + 1:]:
        v = list(r[:so_cot])
        if all(x in (None, "") for x in v) or (v[0] in (None, "") and all(x in (None, "") for x in v[2:])):
            break
        if sum(x not in (None, "") for x in v) < 2:
            break
        out.append(v)
    return out


def main(pkl, thu_muc, xuat):
    d = pickle.load(open(pkl, "rb"))
    T = Path(thu_muc)
    gt = openpyxl.load_workbook(next(T.glob("KQ3_NNT_Giai_trinh*_v9.xlsx")), data_only=True)
    k21 = openpyxl.load_workbook(next(T.glob("KQ2.1_*v2.xlsx")), data_only=True)
    k22 = openpyxl.load_workbook(next(T.glob("KQ2.2_*v2.xlsx")), data_only=True)
    wb = openpyxl.Workbook()
    hd = wb.active
    hd.title = "Huong_dan"
    ch = wb.create_sheet("Danh_muc_cau_hoi")
    cau = []

    def them(nhom, noi_dung, ky, so_tien, thue, chung_tu):
        so = len(cau) + 1
        p = PhuLuc(so, nhom, noi_dung)
        cau.append((so, nhom, noi_dung, ky, so_tien, thue, chung_tu, p))
        return p

    chua, gom, kad = "Chưa gồm thuế GTGT", "Gồm thuế GTGT", "Không phân biệt thuế"

    # ---------------- A. Hóa đơn, thuế GTGT
    s7 = gt["7_Lech_HDDT_BangKe"]
    quy = [r[:10] for r in s7.iter_rows(min_row=5, max_row=13, values_only=True) if str(r[0] or "").startswith("Q")]
    p = them("Thuế GTGT, hóa đơn", "Giải trình chênh lệch giữa hóa đơn điện tử mua vào và tờ khai thuế GTGT chỉ tiêu [23], [24] theo quý. Nêu rõ hóa đơn chưa kê khai và việc hạch toán vào chi phí",
             "2024-2025", 525_703_645, chua, "Bảng kê hóa đơn chưa kê khai theo quý, sổ chi tiết tài khoản liên quan")
    p.bang(("Quý", "Tờ khai [23]", "Hóa đơn điện tử mua vào", "Bảng kê mua vào", "Hóa đơn điện tử trừ [23]"),
           [(r[0], r[5], r[6], r[7], r[8]) for r in quy], (10, 18, 18, 18, 18))
    p.bang(("Số hóa đơn", "Ngày hóa đơn", "MST người bán", "Tên người bán", "Theo hóa đơn điện tử", "Theo bảng kê", "Chênh lệch"),
           [(r[0], ngay(r[1]), r[3], r[4], r[5], r[6], r[7]) for r in bang_sheet(s7, ("Số HĐ", "HĐ cùng số"), 8)], (12, 18, 18, 46, 18, 16, 14),
           "Hóa đơn cùng số, cùng mã số thuế nhưng khác giá trị giữa hóa đơn điện tử và bảng kê (giá trị chưa thuế).")
    p.bang(("Số hóa đơn", "Ngày", "MST người bán", "Tên người bán", "Giá trị", "Thuế GTGT"),
           [(None if x["So_HD"] in (None, "None") else x["So_HD"], x["Ngay_HD"], x["MST_chuan"], x["Ten_DoiTac"], x["GT_chua_thue"], x["Thue_GTGT"]) for x in d["only_bk"]],
           (12, 18, 18, 46, 18, 16), "Dòng có trên bảng kê mua vào nhưng không thấy trên hóa đơn điện tử.")

    p = them("Thuế GTGT, hóa đơn", "Giải trình thuế GTGT đầu ra quý 3/2024: tổng thuế trên hóa đơn điện tử thấp hơn tờ khai",
             "Quý 3/2024", 15_188_600, kad, "Hóa đơn bán ra quý 3/2024, bảng kê, sổ tài khoản 3331, 131")
    p.bang(("Quý", "Thuế trên hóa đơn điện tử", "Thuế trên tờ khai", "Chênh lệch"), [("Quý 3/2024", 118_146_400, 133_335_000, -15_188_600)], (14, 24, 20, 18))

    p = them("Thuế GTGT, hóa đơn", "Giải trình thuế GTGT đầu vào còn được khấu trừ liên tục nhiều quý và chênh lệch giữa báo cáo tài chính với tờ khai quý 4/2024",
             "2024-2025", 138_976_704, kad, "Bảng đối chiếu tài khoản 133 với tờ khai, biên bản kiểm kê hàng tồn kho")
    p.bang(("Chỉ tiêu", "Cuối 2024", "Cuối 2025"), [("Thuế còn được khấu trừ trên báo cáo tài chính [152]", 650_128_857, 440_524_831),
                                                   ("Thuế còn được khấu trừ trên tờ khai quý 4, chỉ tiêu [43]", 511_152_153, 440_524_831)], (56, 18, 18))

    # ---------------- B. Doanh thu, hợp đồng, công nợ
    s511 = [r for r in k22["KQ2_511_632"].iter_rows(min_row=20, values_only=True) if r[0] in (2024, 2025)]
    p = them("Doanh thu, hợp đồng", "Giải trình hợp đồng có giá vốn lớn hơn doanh thu, doanh thu chưa ghép được giá vốn và giá vốn chưa gắn hợp đồng; xác nhận các mã hợp đồng ghi khác nhau",
             "2024-2025", None, kad, "Hợp đồng, phụ lục, biên bản nghiệm thu, bảng tập hợp chi phí theo hợp đồng")
    p.bang(("Năm", "Mã hợp đồng", "Khách hàng", "Doanh thu", "Giá vốn", "Chênh lệch"),
           [(r[0], r[1], r[2], r[3], r[4], (r[3] or 0) - (r[4] or 0)) for r in s511 if r[6] != "KHỚP_HĐ" or (r[3] or 0) <= (r[4] or 0)], (8, 30, 46, 18, 18, 16))
    p.bang(("Mã ghi trên sổ", "Đề nghị xác nhận"), [("HD12 và 12/HĐKT/TS/2021", "Có phải cùng một hợp đồng không"), ("04/2025/HĐKT/DHNSD-TS và 04/2025/KĐKT/DHNSD-TS", "Có phải cùng một hợp đồng không"),
                                                  ("24/2024/DHNĐL-TS, 24/2024/DHNGL-TS, 24/2024/DHMDL-TS", "Xác nhận từng mã"), ("PL02, PL04/704 và 704/HĐKT/TS-IPL/2023", "Có phải cùng một hợp đồng không")], (52, 36))

    cn = k22["KQ2_CongNo_DoiTuong"]
    rows = list(cn.iter_rows(values_only=True))
    ib = next(i for i, r in enumerate(rows) if str(r[0] or "").startswith("B. "))
    ic = next(i for i, r in enumerate(rows) if str(r[0] or "").startswith("C. "))
    idd = next(i for i, r in enumerate(rows) if str(r[0] or "").startswith("D. "))
    kh = [r for r in rows[ib:ic] if r[0] in (2024, 2025) and (r[8] or 0) > 0]
    ncc_no = [r for r in rows[ic:idd] if r[0] == 2025 and (r[8] or 0) > 0]
    p = them("Công nợ, tiền ứng trước", "Giải trình số dư người mua trả tiền trước: tiến độ thực hiện, khối lượng đã hoàn thành nhưng chưa xuất hóa đơn, thời điểm ghi nhận doanh thu",
             "2024-2025", 8_773_169_584, "Số tiền khách hàng trả trước (theo hợp đồng)", "Hợp đồng, biên bản nghiệm thu, bàn giao, xác nhận công nợ, sao kê tiền nhận")
    p.bang(("Năm", "Mã đối tượng", "Khách hàng", "Dư Có đầu năm", "Phát sinh Có", "Dư Có cuối năm"), [(r[0], r[1], r[2], r[4], r[6], r[8]) for r in kh],
           (8, 16, 56, 18, 18, 18), "Khách hàng còn số dư trả trước cuối từng năm (dư Có tài khoản 131).")

    s8 = gt["8_Cong_no_TK131_TK331"]
    p = them("Công nợ, tiền ứng trước", "Giải trình các khoản chi tiền mặt trả lại khách hàng và các khoản người bán trả lại tiền cho công ty",
             "2024-2025", None, "Số tiền theo phiếu", "Biên bản thanh lý, hoàn cọc, xác nhận của người nhận hoặc người trả, chứng từ tiền nhận hoặc chuyển ban đầu")
    p.bang(("Số phiếu", "Ngày", "TK đối ứng", "Số tiền", "Nội dung trên sổ", "Đối tượng"), [(r[0], ngay(r[1]), r[2], r[3], r[4], r[5]) for r in bang_sheet(s8, ("Số phiếu", "trả lại cho khách"), 6)],
           (14, 13, 12, 18, 40, 46), "Chi tiền mặt trả lại khách hàng.", tong=(3,))
    p.bang(("Số chứng từ", "Ngày", "TK đối ứng", "Số tiền", "Nội dung trên sổ"), [(r[0], ngay(r[1]), r[2], r[3], r[4]) for r in bang_sheet(s8, ("Số chứng từ", "hoàn tiền"), 5)],
           (14, 13, 12, 18, 60), "Người bán trả lại tiền (khoản từ 10 triệu đồng).", tong=(3,))

    p = them("Công nợ, tiền ứng trước", "Cung cấp chi tiết số dư phải trả người bán cuối năm 2025 và tuổi nợ", "2025", 2_939_404_288, "Số dư công nợ",
             "Hợp đồng, biên bản đối chiếu công nợ, chứng từ thanh toán sau ngày 31/12/2025")
    p.bang(("Mã đối tượng", "Người bán", "Dư Có cuối năm 2025"), [(r[1], r[2], r[8]) for r in sorted(ncc_no, key=lambda r: -r[8])], (16, 70, 22), tong=(2,))

    # ---------------- C. Giá vốn, kho, chi phí
    p = them("Giá vốn, báo cáo tài chính", "Giải trình tỷ lệ giá vốn trên doanh thu tăng, kết quả lỗ năm 2025 và sự khác nhau giữa hai bản báo cáo tài chính năm 2025",
             "2024-2025", 403_892_313, "Số lỗ trên tờ khai quyết toán 2025", "Báo cáo tài chính bổ sung hoặc văn bản giải trình, bảng tính giá thành, định mức")
    p.bang(("Chỉ tiêu", "Năm 2024", "Năm 2025 (bản ký 15/09/2026)", "Năm 2025 (bản đã nộp cơ quan thuế, ký 31/03/2026)"),
           [("Doanh thu thuần [01]", 8_151_694_235, 21_161_811_599, 21_161_811_599), ("Giá vốn [11]", 6_596_728_622, 18_452_940_363, 20_115_352_946),
            ("Lợi nhuận gộp [20]", 1_554_965_613, 2_708_871_236, 1_046_458_653)], (30, 18, 24, 28))

    cp = m.rows_of(m.find_file(m.F22, 2025, "chi ph"))
    h = next(i for i, r in enumerate(cp) if m.norm(r[0]) == "số hợp đồng")
    H = cp[h]
    c_kh, c_cl = m.col_of(H, "Khách hàng"), m.col_of(H, "Số chưa nghiệm thu")
    dd = [(str(r[0]), m.txt(r[c_kh]), m.num(r[c_cl])) for r in cp[h + 1:] if r[0] not in (None, "") and m.isnum(r[c_cl]) and m.num(r[c_cl]) > 0 and "." not in str(r[0])[:4]]
    dd = list({x[0]: x for x in dd}.values())
    p = them("Giá vốn, báo cáo tài chính", "Giải trình chi phí sản xuất kinh doanh dở dang cuối năm 2025 theo từng hợp đồng và thời điểm nghiệm thu",
             "2025", 12_270_250_807, chua, "Biên bản kiểm kê, bảng chi phí dở dang theo hợp đồng, biên bản nghiệm thu, hóa đơn xuất sau năm 2025")
    p.bang(("Mã hợp đồng", "Khách hàng", "Chi phí chưa nghiệm thu"), sorted(dd, key=lambda x: -x[2]), (30, 60, 24),
           "Theo bảng tổng hợp chi phí của công ty. Số dư tài khoản 154 trên sổ cái là 12.270.250.807; đề nghị giải thích phần không thuộc bảng này.", tong=(2,))

    p = them("Giá vốn, báo cáo tài chính", "Đối chiếu chi phí nguyên vật liệu trực tiếp (tài khoản 621) với giá trị xuất kho nguyên vật liệu (tài khoản 152)",
             "2024-2025", 4_883_078_087, chua, "Bảng đối chiếu theo nguồn: xuất kho, mua đưa thẳng công trình, khác; phiếu xuất kho")
    p.bang(("Năm", "Phát sinh Nợ TK 621", "Giá trị xuất kho TK 152", "Chênh lệch"),
           [(2024, 9_514_162_270, 9_425_200_270, 88_962_000), (2025, 23_610_303_582, 18_727_225_495, 4_883_078_087)], (10, 24, 24, 20),
           "Chênh lệch gồm cả các khoản mua đưa thẳng, không qua kho (xem câu tiếp theo).")

    b = []
    bat = False
    for r in k22["KQ2_NhapKho_HoaDon"].iter_rows(values_only=True):
        a = str(r[0] or "")
        if a.startswith("B. "):
            bat = True
        elif a.startswith("C. "):
            break
        elif bat and isinstance(r[0], (int, float)):
            b.append((ngay(r[1]), r[2], r[3], r[4], r[5], r[6], r[7], r[9]))
    p = them("Giá vốn, báo cáo tài chính", "Giải trình vật tư mua ghi thẳng chi phí, giá vốn, xây dựng cơ bản, không qua nhập kho", "2025", 2_944_444_944, chua,
             "Biên bản giao nhận, chứng từ vận chuyển, hợp đồng hoặc công trình sử dụng, người nhận hàng")
    p.bang(("Ngày ghi", "Chứng từ", "Số hóa đơn", "MST người bán", "Người bán", "TK ghi Nợ", "Giá trị", "Mặt hàng"), b, (12, 11, 11, 15, 40, 9, 16, 50), tong=(6,))

    truoc = bang_sheet(gt["3_Ty_le_gia_von"], ("Chứng từ", "ghi nhập kho trước"), 6)
    p = them("Giá vốn, báo cáo tài chính", "Giải trình các lần ghi nhập kho trước ngày lập hóa đơn", "2024-2025", None, chua,
             "Phiếu nhập kho, biên bản giao nhận, chứng từ vận chuyển")
    p.bang(("Chứng từ", "Số hóa đơn", "Ngày ghi nhập", "Ngày hóa đơn", "Người bán", "Giá trị"), [(r[0], r[1], ngay(r[2]), ngay(r[3]), r[4], r[5]) for r in truoc],
           (12, 12, 14, 14, 50, 18), "Khoản từ 10 triệu đồng.", tong=(5,))

    ghi_thang = [(l["y"], ngay(l["ngay"]), l["so"], l["tk"], l["no"], l["nd"]) for l in d["nkc"] if l["no"] and
                 ((l["tk"].startswith("154") and l["du"][:3] not in ("621", "622", "627")) or (l["tk"].startswith("632") and not l["du"].startswith("154")))]
    p = them("Giá vốn, báo cáo tài chính", "Giải trình các khoản ghi thẳng vào chi phí dở dang (154) hoặc giá vốn (632), không qua tập hợp chi phí theo hợp đồng",
             "2024-2025", round(sum(x[4] for x in ghi_thang)), chua, "Hóa đơn, hợp đồng dịch vụ, nghiệm thu, hợp đồng bán tương ứng")
    p.bang(("Năm", "Ngày", "Chứng từ", "TK ghi Nợ", "Số tiền", "Nội dung trên sổ"), sorted(ghi_thang, key=lambda x: (x[0], str(x[2]))), (8, 12, 13, 10, 18, 70), tong=(4,))

    # ---------------- D. Thanh toán, người bán
    them_cash = [c for c in d["cash"] if c["so"] in ("PC0298", "PC0190", "NVK00031")]
    tien = sorted(d["cash_buy"] + them_cash, key=lambda c: c["ngay"])
    p = them("Thanh toán, người bán", "Giải trình các khoản chi bằng tiền mặt giá trị lớn (mua hàng, dịch vụ, tiền lương, lệ phí)", "2024-2025",
             round(sum(c["tien"] for c in tien)), "Số tiền trên phiếu (gồm thuế nếu có)", "Phiếu chi, hóa đơn, chứng từ chuyển khoản (nếu có), bảng lương, tờ khai lệ phí")
    p.bang(("Số phiếu", "Ngày", "TK đối ứng", "Số tiền", "Nội dung", "Đối tượng"), [(c["so"], c["ngay"], c["tk"], c["tien"], c["nd"], c["doi"]) for c in tien],
           (13, 13, 14, 18, 56, 40), tong=(3,))

    cum = sorted(d["clusters"], key=lambda c: (c["ngay"], c["mst"]))
    p = them("Thanh toán, người bán", "Cung cấp chứng từ thanh toán không dùng tiền mặt cho các trường hợp mua nhiều hóa đơn cùng ngày của một người bán", "2024-2025",
             round(sum(c["gt"] + c["thue"] for c in cum)), gom, "Ủy nhiệm chi, giấy báo nợ, sao kê có xác nhận ngân hàng")
    p.bang(("Ngày mua", "MST người bán", "Người bán", "Số hóa đơn trong ngày", "Giá trị chưa thuế", "Thuế GTGT", "Tổng thanh toán"),
           [(c["ngay"], c["mst"], c["ten"], c["n"], c["gt"], c["thue"], c["gt"] + c["thue"]) for c in cum], (12, 15, 56, 12, 18, 15, 18), tong=(4, 5, 6))

    ncc = [s for s in d["status"].values() if s["status"] and s["status"] != "NNT đang hoạt động"
           and ("chưa hoàn thành" in s["status"] or "hoàn thành thủ tục chấm dứt" not in s["status"])]
    ncc.sort(key=lambda s: -s["gt"])
    p = them("Thanh toán, người bán", "Chứng minh giao dịch mua hàng với các người bán hiện không còn ở trạng thái đang hoạt động bình thường theo thông tin đăng ký thuế",
             "2024-2025", round(sum(s["gt"] for s in ncc)), chua, "Hợp đồng, biên bản giao nhận, chứng từ vận chuyển, chứng từ thanh toán qua ngân hàng")
    p.bang(("MST", "Người bán", "Trạng thái đăng ký thuế", "Ngày đổi trạng thái", "Giá trị chưa thuế", "Thuế GTGT"),
           [(s["mst"], s["ten"], s["status"], s["eff"], s["gt"], s["thue"]) for s in ncc], (15, 52, 44, 14, 18, 15),
           "Trạng thái ghi theo thông tin tra cứu tại thời điểm lập phụ lục, không phải tại ngày lập hóa đơn.", tong=(4, 5))
    p.bang(("MST", "Người bán", "Số hóa đơn", "Ngày hóa đơn", "Giá trị chưa thuế", "Thuế GTGT"),
           [(s["mst"], s["ten"], x["so"], x["ngay"], x["gt"], x["thue"]) for s in ncc for x in sorted(s["lines"], key=lambda x: str(x["ngay"]))],
           (15, 52, 14, 14, 18, 15), "Chi tiết từng hóa đơn.", tong=(4, 5))

    top = bang_sheet(gt["6_Top5_NCC"], ("Hạng", None), 5)
    p = them("Thanh toán, người bán", "Trình bày quan hệ với 5 người bán lớn nhất: cơ sở lựa chọn, giá mua, giao nhận, quan hệ liên kết (nếu có)", "2024-2025",
             round(sum(r[3] for r in top)), chua, "Hợp đồng nguyên tắc, báo giá, biên bản giao nhận, xác nhận công nợ")
    p.bang(("Hạng", "MST", "Người bán", "Giá trị mua chưa thuế", "Tỷ trọng (%)"), [(r[0], r[1], r[2], r[3], round(r[4] * 100, 2)) for r in top], (8, 16, 64, 22, 14), tong=(3,))

    p = them("Thanh toán, người bán", "Cung cấp sao kê toàn bộ tài khoản ngân hàng có xác nhận của ngân hàng", "2024-2025", None, kad, "Sao kê 2024, 2025 của từng tài khoản (bản có xác nhận và tệp điện tử)")
    p.bang(("Ngân hàng", "Số tài khoản"), [(r[1], str(r[2])) for r in k22["KQ2_Cong_no_Tien_mat"].iter_rows(values_only=True) if r[0] in (1, 2, 3) and "Ngân hàng" in str(r[1])], (60, 24))

    # ---------------- E. Lao động, TNCN
    s9 = gt["9_TNCN_NLD"]
    l52 = bang_sheet(s9, ("Năm", "05-2 không bị khấu trừ"), 5)
    l51 = bang_sheet(s9, ("Năm", "05-1 không có bảo hiểm"), 5)
    tt = bang_sheet(s9, ("Năm", "định danh không thống nhất"), 6)
    p = them("Lao động, tiền lương", "Cung cấp cam kết 02/CK-TNCN và hồ sơ lao động của người trên phụ lục 05-2 không bị khấu trừ thuế TNCN", "2024",
             round(sum(r[4] for r in l52)), "Thu nhập chịu thuế", "Cam kết 02/CK-TNCN, hợp đồng, bảng chấm công, bảng lương có chữ ký, chứng từ chi trả")
    p.bang(("Năm", "Họ và tên", "MST cá nhân", "Số CCCD", "Thu nhập chịu thuế"), [tuple(r) for r in l52], (8, 30, 18, 18, 20), tong=(4,))
    p = them("Lao động, tiền lương", "Cung cấp hồ sơ của người lao động trên phụ lục 05-1 không có khoản bảo hiểm được trừ; lý do không tham gia bảo hiểm", "2025",
             round(sum(r[4] for r in l51)), "Thu nhập chịu thuế", "Hợp đồng lao động, chấm công, bảng lương, chứng từ chi trả, hồ sơ bảo hiểm xã hội")
    p.bang(("Năm", "Họ và tên", "MST", "Số CCCD", "Thu nhập chịu thuế"), [tuple(r) for r in l51], (8, 30, 18, 18, 20), tong=(4,))
    p = them("Lao động, tiền lương", "Xác nhận lại thông tin định danh của người lao động chưa thống nhất giữa quyết toán và dữ liệu đăng ký thuế", "2024-2025", None, kad,
             "Bản sao căn cước, thông tin đăng ký mã số thuế, hợp đồng lao động")
    p.bang(("Năm", "Họ và tên trên quyết toán", "MST trên quyết toán", "Số CCCD trên quyết toán", "Thu nhập chịu thuế"), [tuple(r[:5]) for r in tt], (8, 30, 20, 24, 20))
    p = them("Lao động, tiền lương", "Giải trình phiếu chi PC0298 ghi chi lương vào thẳng tài khoản 6421 và chênh lệch giữa phát sinh tài khoản 334 với quyết toán thuế TNCN",
             "2024-2025", 900_000_000, "Số tiền trên phiếu", "Bảng lương, danh sách và chữ ký người nhận, quy chế chi lương, thưởng, tờ khai TNCN các quý")
    p.bang(("Năm", "Phát sinh Có TK 334", "Thu nhập chịu thuế trên quyết toán", "Chênh lệch", "Ghi chú"),
           [(2024, 2_592_262_775, 2_379_692_762, 212_570_013, None), (2025, 2_275_910_000, 2_230_400_000, 45_510_000, "Chưa gồm PC0298 ngày 30/09/2025: 900.000.000 (ghi Nợ 6421)")],
           (8, 22, 30, 18, 50))

    # ---------------- F. Lãi vay, tài sản
    lai = [(l["y"], ngay(l["ngay"]), l["so"], l["no"] if l["tk"].startswith("635") and l["no"] else -l["co"], l["nd"]) for l in d["nkc"]
           if l["tk"].startswith("635") and (l["no"] or (l["co"] and not l["du"].startswith("911"))) and not str(l["du"]).startswith("911")]
    lai.sort(key=lambda x: (x[0], str(x[1]), x[2]))
    rong = {y: round(sum(x[3] for x in lai if x[0] == y)) for y in (2024, 2025)}
    p = them("Lãi vay, tài sản", "Cung cấp hồ sơ vay và giải trình chi phí tài chính: mục đích vay, lãi suất, tiến độ góp vốn điều lệ", "2024-2025",
             rong[2024] + rong[2025], "Chi phí tài chính thuần trên tài khoản 635", "Hợp đồng vay, khế ước, sao kê, chứng từ góp vốn điều lệ")
    p.bang(("Năm", "Ngày", "Chứng từ", "Số tiền (số âm là ghi giảm)", "Nội dung trên sổ"), lai, (8, 12, 15, 22, 70),
           f"Chi phí thuần: 2024 {rong[2024]:,.0f}; 2025 {rong[2025]:,.0f}.".replace(",", "."), tong=(3,))
    p = them("Lãi vay, tài sản", "Giải trình việc ghi nhận tài sản và mục đích sử dụng", "2024-2025", None, chua, "Hóa đơn, biên bản bàn giao, đăng ký xe, quyết định giao tài sản")
    p.bang(("Tài sản", "Giá trị", "Đề nghị giải trình"),
           [("Điện thoại (mã DT01, mua 07/2025)", 33_892_444, "Từ 30 triệu đồng nhưng ghi công cụ dụng cụ: có phải một tài sản đơn lẻ không"),
            ("Máy tính (mã MT01, mua 09/2025)", 41_194_444, "Từ 30 triệu đồng nhưng ghi công cụ dụng cụ: có phải một tài sản đơn lẻ không"),
            ("Xe Toyota Hilux ghi là ô tô 5 chỗ", 943_816_364, "Loại phương tiện theo đăng ký, mục đích và đơn vị sử dụng")], (44, 18, 70))

    theo_sheet = {}
    for c_ in cau:
        theo_sheet.setdefault(NHOM_SHEET[c_[1]], []).append(c_[7])
    for (ten_sheet, tieu_de), cac_phan in theo_sheet.items():
        ghi_nhom(wb, ten_sheet, tieu_de, cac_phan)

    # ---------------- Danh mục câu hỏi
    for i, w in enumerate((6, 22, 74, 12, 18, 26, 40, 14, 40, 22), 1):
        ch.column_dimensions[L(i)].width = w
    gop(ch, 1, f"DANH MỤC NỘI DUNG ĐỀ NGHỊ GIẢI TRÌNH - {TEN} - MST {MST} - kỳ 2024-2025", 10, 30, dam=True, co=12)
    for c, t in enumerate(("Câu", "Nhóm", "Nội dung đề nghị giải trình", "Kỳ", "Số tiền liên quan (đồng)", "Cách hiểu số tiền", "Chứng từ đề nghị cung cấp",
                           "Xem tại", "Giải trình của công ty", "Chứng từ kèm theo"), 1):
        o(ch, 3, c, t, True, "1F4E78", mau="FFFFFF", giua=True)
    for i, (so, nhom, nd, ky, tien_, thue, ct, p) in enumerate(cau):
        r, pl = 4 + i, p.sheet
        for c, v in enumerate((so, nhom, nd, ky, tien_ if tien_ is not None else "Xem phụ lục", thue, ct, f"Sheet {pl[0]}, câu {so}", None, None), 1):
            o(ch, r, c, v)
        ch.cell(r, 8).hyperlink = f"#'{pl}'!A{p.dong_dau}"
        ch.cell(r, 8).font = Font(name=F, size=10, color="0563C1", underline="single")
        ch.row_dimensions[r].height = 15 * max(2, 1 + len(nd) // 80, 1 + len(ct) // 42) + 4

    # ---------------- Hướng dẫn
    hd.column_dimensions["A"].width = 110
    r = 1
    for text, kw in (("PHỤ LỤC NỘI DUNG ĐỀ NGHỊ GIẢI TRÌNH", dict(dam=True, co=14)), (f"{TEN} - Mã số thuế {MST} - Kỳ 2024-2025", dict(dam=True, co=12)), ("", {}),
                     ("Cách trả lời", dict(dam=True)),
                     ("1. Sheet Danh_muc_cau_hoi: trả lời tóm tắt ở cột \"Giải trình của công ty\" cho từng câu.", {}),
                     ("2. Chi tiết nằm ở sáu sheet theo nội dung (A đến F), mỗi sheet chia thành từng phần theo câu hỏi: giải trình theo từng dòng, giữ nguyên cột \"Mã dòng\".", {}),
                     ("3. Đặt tên tệp chứng từ theo mã dòng (ví dụ 3.1_hoa_don) và ghi vào cột \"Chứng từ kèm theo\".", {}),
                     ("4. Nếu số liệu của công ty khác phụ lục, ghi số của công ty và chứng từ chứng minh; không sửa số trong bảng.", {}),
                     ("5. Một chứng từ có thể xuất hiện ở nhiều câu; số tiền giữa các câu không cộng lại với nhau.", {}),
                     ("", {}),
                     ("Về số liệu", dict(dam=True)),
                     ("Số liệu lấy từ hóa đơn điện tử, hồ sơ khai thuế, báo cáo tài chính và sổ kế toán công ty đã cung cấp. Cột \"Cách hiểu số tiền\" cho biết số đó gồm hay chưa gồm thuế GTGT.", {}),
                     ("Phụ lục dùng để đề nghị làm rõ, chưa phải kết luận về nghĩa vụ thuế.", {}),
                     ("Phụ lục có thông tin cá nhân của người lao động: chỉ người được công ty phân công mới được sử dụng.", {})):
        o(hd, r, 1, text or None, vien=False, **kw)
        r += 1

    for ws in wb.worksheets:
        ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 9
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_margins.left = ws.page_margins.right = 0.4
        if ws.title[1:2] == "_":
            ws.freeze_panes = "B2"
            ws.oddFooter.center.text = f"MST {MST} - &A - trang &P/&N"
    ch.freeze_panes, ch.print_title_rows = "A4", "3:3"
    wb.save(xuat)
    print("so cau", len(cau), "| sheet", len(wb.sheetnames))
    for so, nhom, nd, ky, tien_, thue, ct, p in cau:
        print(f"{so:2d} {p.sheet:24s} dong {p.so_dong:3d} | {tien_ if tien_ is None else format(tien_, ',')}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main(*sys.argv[1:4])
