"""Kiểm bộ chuẩn hóa bảng kê với số liệu giả."""
import datetime as dt
import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).parent))
import chuan_hoa_bang_ke as C  # noqa: E402


class TestChuanHoa(unittest.TestCase):
    def test_chieu(self):
        self.assertEqual(C.chieu_sheet("PL 01-1_GTGT", "x.xls"), C.BAN)
        self.assertEqual(C.chieu_sheet("PL 01-2_GTGT", "x.xls"), C.MUA)
        self.assertIsNone(C.chieu_sheet("PL 01-2_TĐ-GTGT", "x.xls"))
        self.assertEqual(C.chieu_sheet("VAT vao", "VAT 2023.xlsx"), C.MUA)
        self.assertEqual(C.chieu_sheet("T1", "BANG KE VAT RA 2022.xlsx"), C.BAN)

    def test_dong_tong(self):
        self.assertTrue(C.la_dong_tong(["", "Tổng", 100]))
        self.assertTrue(C.la_dong_tong(["Tổng cộng:", 100]))
        self.assertFalse(C.la_dong_tong(["1", "CÔNG TY TNHH A", 100]))
        self.assertFalse(C.la_dong_tong(["1", "TỔNG CÔNG TY B", 100]))

    def test_htkk_hai_dong_tieu_de(self):
        rows = [["", "BẢNG KÊ HOÁ ĐƠN BÁN RA"],
                ["", "STT", "Hoá đơn", "", "", "", "Tên người mua", "Mã số thuế người mua", "", "Doanh thu chưa có thuế GTGT", "Thuế suất (%)", "Thuế GTGT", "Ghi chú"],
                ["", "", "Mã hóa đơn", "", "", "Số hoá đơn", "Ngày, tháng, năm lập hóa đơn"],
                ["", "(1)"]]
        h, c = C.tim_tieu_de(rows)
        self.assertEqual(h, 2)
        self.assertEqual((c["so"], c["ngay"], c["mst"], c["gt"], c["thue"]), (5, 6, 7, 9, 11))

    def test_doc_tep_thang(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "BANG KE VAT RA 2022.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "T1"
            ws.append(["BẢNG KÊ BÁN RA"])
            ws.append(["Số hóa đơn", "Ngày hóa đơn", "Tên người mua", "Mã số thuế người mua", "Mặt hàng", "Doanh số bán chưa có thuế GTGT", "Thuế GTGT", "TK thuế"])
            ws.append(["0000001", dt.datetime(2022, 1, 4), "CÔNG TY A", "0100000001", "Hàng", 1000, 100, ""])
            ws.append(["0000002", dt.datetime(2022, 1, 5), "CÔNG TY A", "0100000001", "Hàng", 0, 0, "HỦY BỎ"])
            ws.append(["Tổng cộng", "", "", "", "", 1000, 100])
            ws2 = wb.create_sheet("T2")
            ws2.append(["Ngày chứng từ", "Số hóa đơn", "Khách hàng", "MST", "Diễn giải", "Tổng tiền hàng", "Tiền thuế GTGT"])
            ws2.append([dt.datetime(2022, 2, 1), 3, "TỔNG CÔNG TY B", 200000002, "Hàng", 500, 50])
            wb.save(p)
            dong, nk = C.doc_tep(p, {2022})
        self.assertEqual([(x["So_HD"], x["GT_chua_thue"], x["chieu"]) for x in dong], [("1", 1000, C.BAN), ("3", 500, C.BAN)])
        self.assertEqual(nk[0][5], 1)  # một dòng hủy bỏ qua

    def test_nhom_hhdv_khong_len_cot_thue(self):
        rows = [
            ["BẢNG KÊ HÓA ĐƠN, CHỨNG TỪ HÀNG HÓA, DỊCH VỤ MUA VÀO"],
            ["Quý 1 năm 2024"],
            ["", "Số hóa đơn", "Ngày hóa đơn", "Tên người bán", "Mã số thuế người bán", "Mặt hàng",
             "Giá trị HHDV mua vào chưa có thuế", "Thuế suất", "Thuế GTGT", "TK thuế"],
            ["Nhóm HHDV mua vào : 1. Hàng hoá, dịch vụ dùng riêng cho SXKD chịu thuế GTGT", "", "", "", "", "", 3889815037, "", 376508590],
            ["", "168", dt.datetime(2024, 1, 3), "NGÂN HÀNG A", "0100150619-043", "Thuế giá trị gia tăng", 10000, "10 %", 1000],
        ]
        h, c = C.tim_tieu_de(rows)
        self.assertEqual(h, 2)
        self.assertEqual((c["so"], c["ngay"], c["mst"], c["gt"], c["thue"]), (1, 2, 4, 6, 8))

    def test_bo_trung(self):
        x = dict(chieu=C.MUA, Ky_hieu="C22T", So_HD="5", MST_goc="1", Ngay_HD=dt.date(2022, 1, 1), GT_chua_thue=10, Thue_GTGT=1)
        ra, n = C.bo_trung([x, dict(x), dict(x, So_HD="6")])
        self.assertEqual((len(ra), n), (2, 1))


if __name__ == "__main__":
    unittest.main()
