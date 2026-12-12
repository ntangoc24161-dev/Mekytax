"""Bảng đối chiếu (NỘI BỘ) giữa danh mục nội dung chuẩn và bản gửi công ty: đã hỏi ở câu nào, hoặc bỏ qua vì sao.

    python doi_chieu_cau_hoi.py <cau_hinh_ho_so.json>

Chạy sau cùng, trước khi giao. Xuất Doi_chieu_cau_hoi_<MST>_<kỳ>.xlsx. Dòng "BỎ QUA - cần người xem" phải được cán bộ xác nhận.
"""
import json
import re
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

# (nội dung, biểu thức tìm trong câu hỏi, các khóa nguồn bắt buộc trong cấu hình)
CHUAN = [
    ("Hóa đơn mua đã hủy hoặc bị thay thế", r"đã hủy hoặc đã bị thay thế", ("hddt_mua",)),
    ("HĐĐT mua vào chưa có trên bảng kê", r"chưa thấy trên bảng kê mua vào", ("hddt_mua", "bang_ke")),
    ("Bảng kê mua vào không có trên HĐĐT", r"bảng kê mua vào nhưng không thấy", ("hddt_mua", "bang_ke")),
    ("HĐĐT mua vào so tờ khai [23]", r"mua vào và chỉ tiêu \[23\]", ("hddt_mua", "to_khai_xml")),
    ("HĐĐT bán ra chưa có trên bảng kê", r"chưa thấy trên bảng kê bán ra", ("hddt_ban", "bang_ke")),
    ("Doanh thu: BCTC, HĐĐT bán ra so tờ khai [34]", r"chênh lệch doanh thu giữa", ("hddt_ban", "to_khai_xml", "bctc")),
    ("Hóa đơn cùng số khác giá trị", r"khác giá trị giữa", ("bang_ke",)),
    ("Thuế được khấu trừ: BCTC so tờ khai [43]", r"\[43\]", ("bctc", "to_khai_xml")),
    ("Doanh thu ghi trước ngày hóa đơn", r"doanh thu ghi sổ trước", ("nkc",)),
    ("Hợp đồng giá vốn lớn hơn doanh thu", r"hợp đồng có giá vốn", ("chi_phi",)),
    ("Chứng từ bán giá vốn không thấp hơn doanh thu", r"giá vốn không thấp hơn", ("nkc",)),
    ("Số dư công nợ và tuổi nợ", r"tuổi nợ", ("so_cai",)),
    ("Tiền trả lại khách hàng, người bán trả lại", r"trả lại khách hàng", ("nkc",)),
    ("Giá vốn sổ so BCTC", r"chênh lệch giá vốn giữa sổ", ("nkc", "bctc")),
    ("Chi phí dở dang theo hợp đồng", r"dở dang cuối kỳ", ("chi_phi",)),
    ("TK 621 so xuất kho TK 152", r"TK 621", ("so_cai",)),
    ("Vật tư không qua nhập kho", r"không qua nhập kho", ("so_mua",)),
    ("Ghi thẳng 154, 632", r"ghi thẳng vào chi phí", ("nkc",)),
    ("Ghi nhập trước ngày hóa đơn", r"trước ngày lập hóa đơn \(khoản", ("nkc",)),
    ("Tồn kho lâu không xuất", r"tồn kho lâu", ("ton_kho",)),
    ("Tồn quỹ lớn khi đang vay", r"số dư tiền mặt lớn", ("nkc", "bctc")),
    ("Chi tiền mặt giá trị lớn", r"chi bằng tiền mặt giá trị lớn", ("nkc",)),
    ("Hóa đơn cùng ngày cùng người bán", r"nhiều hóa đơn cùng ngày", ("hddt_mua",)),
    ("Người bán bất thường (F0, không hoạt động, tạm ngừng)", r"theo từng hóa đơn của", ("danh_ba",)),
    ("5 người bán lớn nhất", r"5 người bán lớn nhất", ("hddt_mua",)),
    ("Sao kê ngân hàng", r"sao kê toàn bộ", ()),
    ("Lương sổ so quyết toán TNCN", r"tiền lương hạch toán", ("nkc", "to_khai_xml")),
    ("Định danh người lao động", r"định danh của người lao động", ("to_khai_xml",)),
    ("05-1 không có bảo hiểm", r"không có khoản bảo hiểm", ("to_khai_xml",)),
    ("05-2 không khấu trừ thuế (cam kết 02)", r"05-2", ("to_khai_xml",)),
    ("Ủy quyền quyết toán TNCN", r"ủy quyền quyết toán", ("tncn_da_nguon",)),
    ("Bảng lương so quyết toán TNCN theo người", r"theo từng người giữa bảng lương", ()),
    ("Bảng lương so sổ TK 334", r"phát sinh Có TK 334", ("nkc",)),
    ("Chứng từ chi lương tiền mặt", r"chi trả lương bằng tiền mặt", ("nkc",)),
    ("Ngày công, làm thêm giờ", r"làm thêm trên 40 giờ", ()),
    ("Khoản ghi miễn trên bảng lương", r"khoản thu nhập ghi miễn", ()),
    ("Hồ sơ vay, góp vốn", r"hồ sơ khoản vay|hồ sơ vay", ("bctc",)),
    ("Tài sản cố định, khấu hao", r"tài sản cố định|ghi nhận tài sản", ("nkc",)),
    ("Tờ khai, BCTC nộp lại", r"nộp lại", ("to_khai_xml",)),
]


def main(argv=None):
    cau_hinh = Path((argv or sys.argv[1:])[0])
    cfg = json.loads(cau_hinh.read_text(encoding="utf-8-sig"))
    kq = cau_hinh.parent
    wb = openpyxl.load_workbook(kq / cfg["tep_ket_qua"]["kq3_ban_gui"], read_only=True, data_only=True)
    cau = [(r[0], str(r[2])) for r in wb["Danh_muc_cau_hoi"].iter_rows(min_row=4, values_only=True) if str(r[0] or "").isdigit()]
    ra = openpyxl.Workbook()
    ws = ra.active
    ws.title = "Doi_chieu_cau_hoi"
    ws.append(["STT", "Nội dung chuẩn", "Đã hỏi ở câu", "Tình trạng", "Lý do / việc cần làm"])
    dem = dict.fromkeys(("ĐÃ HỎI", "BỎ QUA - thiếu nguồn", "BỎ QUA - cần người xem"), 0)
    for i, (ten, rx, khoa) in enumerate(CHUAN, 1):
        co = [str(so) for so, nd in cau if re.search(rx, nd, re.I)]
        thieu = [k for k in khoa if k not in cfg["nguon"]]
        if co:
            tt, ly_do = "ĐÃ HỎI", ""
        elif thieu:
            tt, ly_do = "BỎ QUA - thiếu nguồn", "Chưa khai trong cấu hình: " + ", ".join(thieu)
        else:
            tt, ly_do = "BỎ QUA - cần người xem", "Có nguồn nhưng không sinh câu: xác nhận không có dòng đạt điều kiện, hoặc bộ đọc chưa lấy được"
        dem[tt] += 1
        ws.append([i, ten, ", ".join(co), tt, ly_do])
    for c, w in zip("ABCDE", (6, 52, 16, 26, 90)):
        ws.column_dimensions[c].width = w
    for row in ws.iter_rows():
        for x in row:
            x.font = Font(name="Times New Roman", size=10, bold=x.row == 1)
            x.alignment = Alignment(wrap_text=True, vertical="top")
        if str(row[3].value).startswith("BỎ QUA"):
            for x in row:
                x.fill = PatternFill("solid", fgColor="FFF2CC")
    ky = f"{cfg['ky'][0]}-{cfg['ky'][-1]}"
    dich = kq / f"Doi_chieu_cau_hoi_{cfg['mst']}_{ky}.xlsx"
    ra.save(dich)
    print(dich.name, dem)
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r[3] != "ĐÃ HỎI":
            print("  ", r[1], "|", r[3], "|", r[4][:80])


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
