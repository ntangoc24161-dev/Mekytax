"""Chạy: python -m unittest test_bo_dung (dữ liệu giả)."""
import datetime as dt
import json
import tempfile
import unittest
from pathlib import Path

import openpyxl

import boc_tach as b
import nguon as n


def ho_so(tam, mst="0101010101", mst_to_khai="0101010101", ten_kq="KQ3_0101010101.xlsx"):
    goc = Path(tam)
    (goc / "tk").mkdir(exist_ok=True)
    (goc / "tk" / "a.xml").write_text(f"<r><mst>{mst_to_khai}</mst></r>", encoding="utf-8")
    openpyxl.Workbook().save(goc / ten_kq)
    cfg = goc / "cau_hinh_ho_so.json"
    cfg.write_text(json.dumps(dict(mst=mst, ten="CÔNG TY GIẢ", ky=[2024, 2025], thu_muc_ho_so=str(goc), nguon=dict(to_khai_xml="tk/*.xml"),
                                   tep_ket_qua=dict(kq3=ten_kq))), encoding="utf-8")
    return n.HoSo(cfg)


class ChanLanHoSo(unittest.TestCase):
    def test_to_khai_cong_ty_khac_thi_dung(self):
        with tempfile.TemporaryDirectory() as t:
            ho_so(t).kiem_dung_ho_so()
            with self.assertRaises(n.SaiHoSo):
                ho_so(t, mst_to_khai="0202020202").kiem_dung_ho_so()

    def test_tep_ket_qua_khac_mst_thi_dung(self):
        with tempfile.TemporaryDirectory() as t:
            self.assertTrue(ho_so(t).tep_kq("kq3"))
            with self.assertRaises(n.SaiHoSo):
                ho_so(t, ten_kq="KQ3_0999999999.xlsx").tep_kq("kq3")

    def test_cau_hinh_mau_chua_dien_thi_dung(self):
        with tempfile.TemporaryDirectory() as t:
            with self.assertRaises(n.SaiHoSo):
                ho_so(t, mst="<MST>")

    def test_nguon_thieu_duoc_ghi_lai(self):
        with tempfile.TemporaryDirectory() as t:
            h = ho_so(t)
            self.assertIsNone(h.tep("so_mua", 2024))
            self.assertEqual(h.thieu, ["so_mua 2024"])


class TinhToan(unittest.TestCase):
    def test_nguong_va_cum(self):
        self.assertEqual(n.nguong_ngay({}, dt.date(2025, 6, 30)), 20_000_000)
        self.assertEqual(n.nguong_ngay({}, dt.date(2025, 7, 1)), 5_000_000)
        hd = [dict(mst="1", ngay=dt.date(2024, 1, 1), gt=11e6, thue=0), dict(mst="1", ngay=dt.date(2024, 1, 1), gt=10e6, thue=0),
              dict(mst="2", ngay=dt.date(2024, 1, 1), gt=50e6, thue=0)]
        self.assertEqual([(c["mst"], c["n"]) for c in n.cum_cung_ngay(hd, {})], [("1", 2)])

    def test_he_so_vao_chi_phi(self):
        ky, s, w = [2024, 2025], {2024: "0.5", 2025: "1"}, {2024: "0.4", 2025: "0.5"}
        tinh = lambda kieu, nam: {y: round(eval(f), 6) for y, f in b.he_so(ky, nam, kieu, s, w).items()}
        self.assertEqual(tinh("tt", 2025), {2024: 0, 2025: 1})
        self.assertEqual(tinh("dd", 2024), {2024: 0.4, 2025: 0.3})
        self.assertEqual(tinh("152", 2024), {2024: 0.2, 2025: 0.4})
        self.assertEqual(tinh("", 2024), {2024: 0, 2025: 0})

    def test_thuong_mai_thong_tu_133(self):
        self.assertEqual(b.muc_tk("6422", "TT133"), (b.QLKD, "tt"))
        self.assertEqual(b.muc_tk("1561", "TT133"), (b.GV, "156"))
        self.assertEqual(b.muc_chi_phi("TT133"), (b.GV, b.QLKD, b.TC, b.CX))
        ky, g = [2024, 2025], {2024: "0.8", 2025: "0.5"}
        hs = {y: round(eval(f), 6) for y, f in b.he_so(ky, 2024, "156", {}, {}, g).items()}
        self.assertEqual(hs, {2024: 0.8, 2025: 0.1})

    def test_muc_tai_khoan(self):
        self.assertEqual(b.muc_tk("6422")[0], b.QL)
        self.assertEqual(b.muc_tk("1521"), (b.GV, "152"))
        self.assertEqual(b.muc_tk("2412")[0], b.XD)


if __name__ == "__main__":
    unittest.main()
