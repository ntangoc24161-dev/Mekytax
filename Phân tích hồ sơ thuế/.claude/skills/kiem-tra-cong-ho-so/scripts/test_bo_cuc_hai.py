"""Bộ đọc cho bố cục sổ thứ hai (dữ liệu giả). Chạy: python -m unittest test_bo_cuc_hai"""
import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl

import thu_vien as tv

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "nhat-ky-chung-chuan-hoa" / "scripts"))
from nkc import doc_nkc  # noqa: E402


def tep(thu_muc, sheets, ten="t.xlsx"):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for tieu_de, rows in sheets.items():
        ws = wb.create_sheet(tieu_de)
        for r in rows:
            ws.append(r)
    p = Path(thu_muc) / ten
    wb.save(p)
    return p


BANGKE = [["Số", "Ngày", "Tên", "Mst", "Tên vt", "Tiền", "Thuế"], ["7", "02/01/2024", "A", "0101010101", "Thép", 100, 10],
          ["Tổng cộng 1 hóa đơn", None, None, None, None, 100, 10]]


class BoCucHai(unittest.TestCase):
    def test_bang_ke_phang_va_khong_nhan_ra_thi_bao_loi(self):
        with tempfile.TemporaryDirectory() as t:
            p = tep(t, {"Vatvao": [["tờ khai"]], "Bangke": BANGKE})
            self.assertEqual([(x["so"], x["gt"]) for x in tv.doc_bang_ke([p], [2024])], [("7", 100)])
            with self.assertRaises(ValueError):
                tv.doc_bang_ke([p], [2024], ban_ra=True)
            with self.assertRaises(ValueError):
                tv.doc_bang_ke([tep(t, {"Sheet1": [["x"]]}, "u.xlsx")], [2024])

    def test_bang_ke_lech_dong_tong_thi_bao_loi(self):
        with tempfile.TemporaryDirectory() as t:
            sai = BANGKE[:2] + [["Tổng cộng", None, None, None, None, 999, 10]]
            with self.assertRaises(ValueError):
                tv.doc_bang_ke([tep(t, {"Vatvao": [["x"]], "Bangke": sai})], [2024])

    def test_nhat_ky_tieu_de_hai_tang(self):
        rows = [["Ngày ghi sổ", "Chứng từ", None, "Diễn giải", "Tài Khoản", "TK đối ứng", "Phát sinh", None],
                [None, "Ngày", "Số", None, None, None, "Nợ", "Có"],
                ["02/01/2024", "02/01/2024", "7", "Mua hàng"], [None, None, None, "Hàng", "156", "331", 100, None],
                [None, None, None, "Phải trả", "331", "156", None, 100]]
        with tempfile.TemporaryDirectory() as t:
            k = doc_nkc(tep(t, {"Nkc": rows}))
        self.assertEqual([(x["ct"], x["tk"], x["no"], x["co"]) for x in k], [("7", "156", 100, 0), ("7", "331", 0, 100)])

    def test_ton_kho_va_cong_no_va_so_chi_tiet(self):
        xnt = [["Mã vt", "Tên vật tư", "Đvt", "Đầu kỳ", None, "Nhập", None, "Xuất", None, "Cuối kỳ", None],
               [None, None, None, "SL", "Tiền", "SL", "Tiền", "SL", "Tiền", "SL", "Tiền"],
               ["HH", "Hàng hóa", None, 1, 10, 0, 0, 0, 0, 1, 10], ["A1", "Thép", "kg", 1, 10, 0, 0, 0, 0, 1, 10], ["Tổng cộng", None, None, 1, 10, 0, 0, 0, 0, 1, 10]]
        cn = [["Tài khoản 131 - Phải thu"], ["Mã đt", "Tên đối tượng", "Đầu kỳ", None, "Phát sinh", None, "Cuối kỳ", None],
              [None, None, "Nợ", "Có", "Nợ", "Có", "Nợ", "Có"], ["K1", "Khách", None, None, 5, 5, None, None], [None, "Tổng cộng", 0, 0, 5, 5, 0, 0]]
        so = [["Tài khoản 156 - Hàng hóa"], ["Số chứng từ", None, "Diễn giải", "TK", "Phát sinh", None, "Số dư", None], ["Ngày", "Số", None, None, "Nợ", "Có", "Nợ", "Có"],
              [None, None, "Số dư đầu kỳ", None, 50, None, 50, None], [None, None, "Cộng phát sinh", None, 30, 20, None, None], [None, None, "Số dư cuối kỳ", None, 60, None, None, None]]
        with tempfile.TemporaryDirectory() as t:
            items, tong = tv.doc_ton_kho(tep(t, {"N": xnt}, "a.xlsx"))
            self.assertEqual((len(items), tong[1]), (1, 10))
            o, tc = tv.doc_cong_no(tep(t, {"C": cn}, "b.xlsx"), "131")
            self.assertEqual((o[0]["so"][2], tc[3]), (5, 5))
            s = tv.doc_so_chi_tiet(tep(t, {"S": so}, "c.xlsx"), "156")["156"]
            self.assertEqual((s["dk"], s["cs"]), ((50, 0), (30, 20)))
            with self.assertRaises(ValueError):
                tv.doc_so_chi_tiet(Path(t) / "c.xlsx", "152")


if __name__ == "__main__":
    unittest.main()
