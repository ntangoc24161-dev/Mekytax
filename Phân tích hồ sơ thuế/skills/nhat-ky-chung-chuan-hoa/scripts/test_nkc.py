"""Chạy: python -m unittest test_nkc -v. Dữ liệu giả."""
import tempfile
from pathlib import Path
import datetime as dt
import unittest

import nkc

D = dt.date(2025, 1, 6)


def dong(ct, tk, du, no=0, co=0, gs=D):
    return dict(gs=gs, ct=ct, tk=tk, du=du, no=no, co=co, dg="", dong=0)


class CanTheoCap(unittest.TestCase):
    def test_doi_ung_o_chung_tu_khac(self):
        d = [dong("NK1", "152", "1111", no=100), dong("PC1", "1111", "152", co=100)]
        self.assertEqual(nkc.can_theo_cap(d), [])

    def test_mot_dong_co_gom_nhieu_dong_no(self):
        d = [dong("A", "152", "331", no=60), dong("B", "152", "331", no=40), dong("C", "331", "152", co=100)]
        self.assertEqual(nkc.can_theo_cap(d), [])

    def test_thieu_mot_ben_thi_lo_ra(self):
        d = [dong("NK1", "152", "1111", no=100), dong("PC1", "1111", "152", co=90)]
        self.assertEqual(len(nkc.can_theo_cap(d)), 2)

    def test_khac_ngay_khong_ghep(self):
        d = [dong("NK1", "152", "1111", no=100), dong("PC1", "1111", "152", co=100, gs=dt.date(2025, 1, 7))]
        self.assertEqual(len(nkc.can_theo_cap(d)), 2)


class SoCai(unittest.TestCase):
    def test_cong_ca_tai_khoan_con(self):
        d = [dong("A", "1111", "152", no=100), dong("A", "152", "1111", co=100)]
        rows, thieu = nkc.doi_chieu_so_cai(d, {"111": dict(cs=(100, 0)), "152": dict(cs=(0, 90))})
        self.assertEqual({r[0]: (r[3], r[6]) for r in rows}, {"111": (0, 0), "152": (0, 10)})
        self.assertEqual(thieu, [])



class MauS03a(unittest.TestCase):
    def test_doc_va_gan_doi_ung(self):
        import tempfile
        from pathlib import Path
        import openpyxl
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "NKC 2024.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["NHẬT KÝ CHUNG"])
            ws.append(["Ngày tháng ghi sổ", "Chứng từ", "", "Diễn giải", "Đã ghi sổ cái", "STT dòng", "Số hiệu Tk Đối ứng", "Số phát sinh", ""])
            ws.append(["", "Số hiệu", "Ngày tháng", "", "", "", "", "Nợ", "Có"])
            ws.append(["02/01/2024", "PT01", "02/01/2024", "Bán hàng lẻ", "", "", "", 110, 110])
            ws.append(["", "", "", "Tiền mặt", "", "", "1111", 110, 0])
            ws.append(["", "", "", "Doanh thu", "", "", "5111", 0, 100])
            ws.append(["", "", "", "Thuế GTGT", "", "", "33311", 0, 10])
            ws.append(["03/01/2024", "PC01", "03/01/2024", "Mua hàng", "", "", "", 50, 50])
            ws.append(["", "", "", "Hàng hóa", "", "", "1561", 50, 0])
            ws.append(["", "", "", "Tiền mặt", "", "", "1111", 0, 50])
            wb.save(p)
            d = nkc.doc_nkc(p)
        self.assertEqual([(x["tk"], x["du"], x["no"], x["co"]) for x in d],
                         [("1111", "5111", 110, 0), ("5111", "1111", 0, 100), ("33311", "1111", 0, 10), ("1561", "1111", 50, 0), ("1111", "1561", 0, 50)])
        self.assertEqual(d[0]["dg"], "Bán hàng lẻ")
        self.assertEqual(d[0]["ct"], "PT01")

    def test_s03a_dnn_tieu_de_xuong_dong(self):
        """S03A-DNN: 'Ngày Ghi Sổ', 'Số hiệu TK ĐƯ', 'Phát sinh trong kỳ' (tiêu đề xuống dòng)."""
        import tempfile
        from pathlib import Path
        import openpyxl
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "NKC 2021.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["SỔ NHẬT KÝ CHUNG"])
            ws.append(["Ngày\nGhi\nSổ", "Chứng từ", "", "Diễn giải", "Đã\nGhi\nSổ\nCái", "STT", "Số hiệu\nTK\nĐƯ", "Phát sinh trong kỳ (Vnd)", ""])
            ws.append(["", "Số hiệu", "Ngày", "", "", "Dòng", "", "Nợ", "Có"])
            ws.append(["02/01/2021", "HDBR.1", "02/01/2021", "Bán hàng", "", "1", "", 110, 110])
            ws.append(["", "", "", "Phải thu", "", "2", "131", 110, 0])
            ws.append(["", "", "", "Doanh thu", "", "3", "5111", 0, 100])
            ws.append(["", "", "", "Thuế GTGT", "", "4", "33311", 0, 10])
            wb.save(p)
            dong = nkc.doc_nkc(p)
        self.assertEqual([(x["tk"], x["du"], x["no"], x["co"]) for x in dong],
                         [("131", "5111", 110, 0), ("5111", "131", 0, 100), ("33311", "131", 0, 10)])
        self.assertEqual(dong[0]["ct"], "HDBR.1")


class MauSmartThanhTien(unittest.TestCase):
    def test_doc_cap_no_co_thanh_tien(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "SO NHAT KY CHUNG 2023.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "NKC"
            ws.append(["SỔ NHẬT KÝ CHUNG"])
            ws.append(["Từ ngày 01/01/23 đến ngày 31/12/23"])
            ws.append([""] * 9)
            ws.append(["Ngày", "Chứng từ", "", "Hóa đơn", "", "Diễn giải", "Tài khoản", "", "Thành tiền"])
            ws.append(["ghi sổ", "Loại", "Số", "Số", "Ngày", "", "Nợ", "Có", ""])
            ws.append([dt.date(2023, 1, 9), "CTNH", "001/01", "Q01", dt.date(2023, 1, 9), "Nộp tiền mặt", "11214", "1111", 5000000])
            ws.append([dt.date(2023, 2, 1), "HDBR", "0001", "1", dt.date(2023, 2, 1), "Bán hàng", "131", "5111", 100])
            wb.save(p)
            dong = nkc.doc_nkc(p)
        self.assertEqual([(x["tk"], x["du"], x["no"], x["co"]) for x in dong],
                         [("11214", "1111", 5000000, 0), ("1111", "11214", 0, 5000000),
                          ("131", "5111", 100, 0), ("5111", "131", 0, 100)])
        self.assertEqual(dong[0]["ct"], "001/01")
        self.assertEqual(dong[0]["dg"], "Nộp tiền mặt")


class SoCaiGoNhamNamTest(unittest.TestCase):
    def test_dong_go_nham_nam_dua_ve_nam_cua_so(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "SC 2023.xlsx"
            wb = openpyxl.Workbook()
            wb.remove(wb.active)
            for tk, du in (("111", "131"), ("131", "111"), ("154", "331"), ("331", "154"), ("642", "111")):
                ws = wb.create_sheet(tk)
                ws.append(["Chứng từ", "", "Diễn giải", "TKĐU", "Số tiền", ""])
                ws.append(["Số", "Ngày", "", "", "Nợ", "Có"])
                ws.append(["PT1", "31/05/2022" if tk == "111" else "31/05/2023", "x", du, 10, ""])
            wb.save(p)
            dong = nkc.doc_nkc(p)
        self.assertEqual({x["gs"].year for x in dong}, {2023})
        self.assertEqual([x["ngay_goc"].year for x in dong if "ngay_goc" in x], [2022])


if __name__ == "__main__":
    unittest.main()


class MauMaTkTach(unittest.TestCase):
    """Sổ phần mềm mới (Pie Rich 2021-2025): mỗi dòng chỉ điền TK Nợ (cột 'Mã TK') hoặc TK Có (cột không tiêu đề
    ngay sau). Tiêu đề 'Mã TK' và 'NỢ/CÓ' nằm cùng hàng (2021) hoặc hai hàng khác nhau (2024)."""

    BIEN_THE = {
        "mã tk và nợ/có trên hai hàng khác nhau": (
            ["", "", "", "Diễn giải", "Mã TK", "", "", ""],
            ["", "Ngày", "Số chứng từ", "", "", "", "NỢ", "CÓ"]),
        "mã tk và nợ/có cùng hàng phụ": (
            ["Ngày, tháng ghi sổ", "Chứng từ", "", "Diễn giải", "", "", "Số phát sinh", ""],
            ["", "Ngày", "Số chứng từ", "", "Mã TK", "", "NỢ", "CÓ"]),
    }

    def test_doc_va_gan_doi_ung(self):
        import tempfile
        import openpyxl
        for ten, (h1, h2) in self.BIEN_THE.items():
            with self.subTest(ten), tempfile.TemporaryDirectory() as d:
                p = Path(d) / "NKC 2025.xlsx"
                wb = openpyxl.Workbook()
                ws = wb.active
                for r in [["SỔ NHẬT KÝ CHUNG"], h1, h2,
                          ["05/01/2025", "05/01/2025", "PC-01", "Mua vật tư", "1561", "", 500, 0],
                          ["", "05/01/2025", "PC-01", "Trả NCC", "", "331", 0, 500],
                          ["06/01/2025", "06/01/2025", "PC-02", "Tạm ứng", "1411", "", 80, 0],
                          ["", "06/01/2025", "PC-02", "Chi tiền", "", "1111", 0, 80]]:
                    ws.append(r)
                wb.save(p)
                out = nkc.doc_nkc(p)
                self.assertEqual([(x["tk"], x["du"], x["no"], x["co"]) for x in out],
                                 [("1561", "331", 500, 0), ("331", "1561", 0, 500),
                                  ("1411", "1111", 80, 0), ("1111", "1411", 0, 80)])
                self.assertEqual(out[0]["ct"], "PC-01")
