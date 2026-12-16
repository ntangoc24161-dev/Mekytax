import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).parent))
import thu_vien as tv  # noqa: E402


def tep(d, ten, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for s, rows in sheets.items():
        ws = wb.create_sheet(s)
        for r in rows:
            ws.append(r)
    p = Path(d) / ten
    wb.save(p)
    return p


H = ["Ngày hạch toán", "Ngày chứng từ", "Số chứng từ", "Diễn giải", "Tài khoản", "TK đối ứng", "Phát sinh Nợ", "Phát sinh Có", "Dư Nợ", "Dư Có"]


class BoCucBa(unittest.TestCase):
    def test_so_tai_khoan_nhieu_trang_doi_cot(self):
        with tempfile.TemporaryDirectory() as d:
            p = tep(d, "a.xlsx", {"Page 1": [["Tài khoản: 131; Năm 2024"], H, [None, None, None, "Số dư đầu kỳ", "131", None, 0, 0, 100, 0],
                                             ["02/01/2024", "02/01/2024", "A1", "x", "131", "1121", 0, 40, 60, 0], ["MISA"],
                                             H[:7] + [None, "Phát sinh Có", "Dư Nợ", "Dư Có"],
                                             ["03/01/2024", "03/01/2024", "A2", "y", "131", "5112", 15, None, 0, 75, 0], [None, None, None, "Cộng", None, None, 15, None, 40]]})
            self.assertEqual(tv.doc_so_chi_tiet(p, "131")["131"]["cs"], (15, 40))

    def test_so_mat_dong_phai_bao(self):
        with tempfile.TemporaryDirectory() as d:
            p = tep(d, "c.xlsx", {"Page 1": [["Tài khoản: 131; Năm 2024"], H, [None, None, None, "Số dư đầu kỳ", "131", None, 0, 0, 100, 0],
                                             ["02/01/2024", "02/01/2024", "A1", "x", "131", "5112", 10, 0, 110, 0], [None, None, None, "Cộng", None, None, 30, 0],
                                             ["31/01/2024", "31/01/2024", "A3", "z", "131", "5112", 0, 0, 130, 0]]})
            r = tv.doc_so_chi_tiet(p, "131")["131"]
            self.assertEqual((r["cs"], r["thieu_dong"]), ((30, 0), (20, 0)))

    def test_hddt_cot_tong_tien_thue_va_hai_sheet(self):
        H = ["Ký hiệu hóa đơn", "Số hóa đơn", "Ngày lập", "MST người bán/MST người xuất hàng", "MST người mua/MST người nhận hàng", "Tổng tiền chưa thuế", "Tổng tiền thuế",
             "Tổng tiền thanh toán", "Trạng thái hóa đơn"]
        with tempfile.TemporaryDirectory() as d:
            p = tep(d, "h.xlsx", {"Mua vao": [H, ["K", "1", "05/01/2024", "0000000000", "1111111111", 100, 8, 108, "Hóa đơn mới"]],
                                  "Ban ra": [H, ["K", "2", "05/01/2024", "1111111111", "0000000000", 200, 16, 216, "Hóa đơn mới"]]})
            r, _ = tv.doc_hddt(p, [2024], True)
            self.assertEqual((r[0]["so"], r[0]["gt"], r[0]["thue"]), ("2", 200, 16))

    def test_to_khai_tncn_khong_de_len_gtgt(self):
        with tempfile.TemporaryDirectory() as d:
            ds = []
            for i, (ma, lan, ct) in enumerate((("01", 0, 500), ("394", 1, 0))):
                p = Path(d) / f"{i}.xml"
                p.write_text(f"<a><maTKhai>{ma}</maTKhai><soLan>{lan}</soLan><kyKKhai>2/2021</kyKKhai><ct23>{ct}</ct23><ct34>{ct}</ct34></a>", encoding="utf-8")
                ds.append(p)
            self.assertEqual(tv.doc_to_khai_gtgt(ds)[(2021, 2)]["ct23"], "500")

    def test_so_chi_tiet_s03b_ma_hieu_bo_sheet_cuoi(self):
        """Sổ S03b-DNN: sheet đầu là trang ký, dữ liệu ở sheet có 'Mã hiệu : {tk}'."""
        with tempfile.TemporaryDirectory() as d:
            p = tep(d, "511.xlsx", {
                "SHN": [["CỘNG PHÁT SINH"], ["Người lập"]],
                "SHVND": [
                    ["Mẫu số S03b-DNN"],
                    ["Mã hiệu :511 - Doanh thu"],
                    ["Ngày", "Chứng từ", "", "Diễn giải", "Nhật ký chung", "", "TK", "Số tiền VND", ""],
                    ["Ghi sổ", "Số", "Ngày", "", "Trang", "STT", "DU", "Nợ", "Có"],
                    ["", "", "", "SỐ DƯ ĐẦU KỲ", "", "0", "0", 0, 0],
                    ["02/01/2024", "HD.1", "02/01/2024", "Bán hàng", "", "", "131", 0, 100],
                    ["31/12/2024", "KC.1", "31/12/2024", "Kết chuyển", "", "", "911", 100, 0],
                    ["", "", "", "CỘNG PHÁT SINH", "", "", "", 100, 100],
                    ["", "", "", "SỐ DƯ CUỐI KỲ", "", "", "", 0, 0],
                ],
            })
            s = tv.doc_so_chi_tiet(p, "511")["511"]
            self.assertEqual((s["dk"], s["cs"], s["ck"]), ((0.0, 0.0), (100.0, 100.0), (0.0, 0.0)))
            with self.assertRaises(ValueError):
                tv.doc_so_chi_tiet(p, "632")

    def test_so_chi_tiet_nhan_tk_con(self):
        """Tệp tên 642 nhưng mã hiệu 6422 vẫn đọc khi hỏi TK 642."""
        with tempfile.TemporaryDirectory() as d:
            p = tep(d, "25.642.xlsx", {"IN": [
                ["SỔ CHI TIẾT TÀI KHOẢN"],
                ["Mã hiệu : 6422-Chi phí quản lý"],
                ["Ngày", "Chứng từ", "", "Diễn giải", "TK", "Số tiền VND", ""],
                ["ghi sổ", "Số", "Ngày", "", "ĐU", "Nợ", "Có"],
                ["", "", "", "Số dư đầu kỳ", "", 0, 0],
                ["02/01/2024", "PC.1", "02/01/2024", "Chi phí", "331", 50, 0],
                ["31/12/2024", "KC.1", "31/12/2024", "Kết chuyển", "911", 0, 50],
                ["", "", "", "Cộng phát sinh", "", 50, 50],
                ["", "", "", "Số dư cuối kỳ", "", 0, 0],
            ]})
            s = tv.doc_so_chi_tiet(p, "642")["642"]
            self.assertEqual(s["cs"], (50.0, 50.0))

    def test_cong_no_tong_hop_theo_doi_tuong(self):
        """Sổ tổng hợp công nợ theo đối tượng: TT | Mã | Tên | Đầu kỳ | Phát sinh | Cuối kỳ."""
        with tempfile.TemporaryDirectory() as d:
            p = tep(d, "131 TONG.xlsx", {"IN": [
                ["SỔ TỔNG HỢP CÔNG NỢ THEO ĐỐI TƯỢNG"],
                ["Tài khoản : 131 - Phải thu"],
                ["TT", "Mã", "Tên đối tượng", "Số dư đầu kỳ (Vnd)", "", "Phát sinh trong kỳ (Vnd)", "", "Số dư cuối kỳ (Vnd)", ""],
                ["", "", "", "Nợ", "Có", "Nợ", "Có", "Nợ", "Có"],
                ["1", "A01", "Khách A", 10, 0, 20, 5, 25, 0],
                ["2", "B02", "Khách B", 0, 0, 8, 8, 0, 0],
            ]})
            o, tc = tv.doc_cong_no(p, "131")
            self.assertEqual(len(o), 2)
            self.assertEqual(o[0]["ma"], "A01")
            self.assertEqual(o[0]["so"], [10, 0, 20, 5, 25, 0])
            self.assertEqual(tc[2], 28)
            with self.assertRaises(ValueError):
                tv.doc_cong_no(p, "331")

    def test_cong_no_ct_roi_th(self):
        """SMART PHAI THU/TRA: sheet CT đứng trước sheet TH; lấy TH, không ghép CT."""
        with tempfile.TemporaryDirectory() as d:
            ct = [
                ["SỔ CHI TIẾT CÔNG NỢ THEO ĐỐI TƯỢNG"],
                ["Tài khoản : 131 - Phải thu của khách hàng"],
                ["Từ ngày 01/01/2022 đến 31/12/2022"],
                [],
                ["Ngày", "Chứng từ", "", "Diễn giải", "TK", "Phát sinh", ""],
                ["ghi sổ", "Số", "Ngày", "", "ĐU", "Nợ", "Có"],
            ]
            ct += [["01/01/2022", "PT.1", "01/01/2022", "Thu", "111", 1, 0]] * 20
            th = [
                ["SỔ TỔNG HỢP CÔNG NỢ THEO ĐỐI TƯỢNG"],
                ["Tài khoản : 131 - Phải thu"],
                ["TT", "Mã", "Tên đối tượng", "Số dư đầu kỳ (Vnd)", "", "Phát sinh trong kỳ (Vnd)", "", "Số dư cuối kỳ (Vnd)", ""],
                ["", "", "", "Nợ", "Có", "Nợ", "Có", "Nợ", "Có"],
                ["1", "A01", "Khách A", 10, 0, 20, 5, 25, 0],
                ["", "", "Tổng cộng", 10, 0, 20, 5, 25, 0],
            ]
            p = tep(d, "PHAI THU.xlsx", {"CT": ct, "TH": th})
            o, tc = tv.doc_cong_no(p, "131")
            self.assertEqual(len(o), 1)
            self.assertEqual(o[0]["ma"], "A01")
            self.assertEqual(o[0]["so"], [10, 0, 20, 5, 25, 0])
            self.assertEqual(tc, [10, 0, 20, 5, 25, 0])

    def test_bang_ke_chuan_hoa_bo_sheet_hoa_don(self):
        with tempfile.TemporaryDirectory() as d:
            p = tep(d, "b.xlsx", {"HDDT_Mua_vao": [["x"]], "Bang_ke_Mua_vao": [["t"], ["So_HD", "Ngay_HD", "MST_goc", "GT_chua_thue", "Thue_GTGT", "Ten_DoiTac", "Mat_hang"],
                                  ["Số dòng = 1", None, None, 10], ["0001", "05/01/2024", "0000000000", 10, 1, "A", "B"]]})
            r = tv.doc_bang_ke([p], [2024])
            self.assertEqual((len(r), r[0]["so"], r[0]["gt"]), (1, "1", 10))


if __name__ == "__main__":
    unittest.main()
