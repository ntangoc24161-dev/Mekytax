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

    def test_bang_ke_chuan_hoa_bo_sheet_hoa_don(self):
        with tempfile.TemporaryDirectory() as d:
            p = tep(d, "b.xlsx", {"HDDT_Mua_vao": [["x"]], "Bang_ke_Mua_vao": [["t"], ["So_HD", "Ngay_HD", "MST_goc", "GT_chua_thue", "Thue_GTGT", "Ten_DoiTac", "Mat_hang"],
                                  ["Số dòng = 1", None, None, 10], ["0001", "05/01/2024", "0000000000", 10, 1, "A", "B"]]})
            r = tv.doc_bang_ke([p], [2024])
            self.assertEqual((len(r), r[0]["so"], r[0]["gt"]), (1, "1", 10))


if __name__ == "__main__":
    unittest.main()
