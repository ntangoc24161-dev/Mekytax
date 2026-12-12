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


class PhieuLapTest(unittest.TestCase):
    def test_so_phieu_danh_lai_moi_thang(self):
        import datetime as dt
        import nguon
        d = [dict(ct="PC01", gs=dt.date(2020, 1, 7)), dict(ct="PC01", gs=dt.date(2020, 2, 3)), dict(ct="PC02", gs=dt.date(2020, 1, 8)),
             dict(ct="0002273", gs=dt.date(2020, 1, 9)), dict(ct="0002273", gs=dt.date(2020, 3, 9))]
        self.assertEqual([l["ct"] for l in nguon.tach_phieu_lap(d)], ["PC01 (07/01)", "PC01 (03/02)", "PC02", "0002273", "0002273"])


class DoiUngTest(unittest.TestCase):
    def test_doi_ung_trung_tai_khoan_lay_tu_so_ben_kia(self):
        import nguon
        d = [dict(ct="13", gs=1, tk="154", du="154", no=100, co=0), dict(ct="13", gs=1, tk="331", du="154", no=0, co=100),
             dict(ct="14", gs=1, tk="154", du="154", no=5, co=0)]
        nguon.sua_doi_ung(d)
        self.assertEqual([l["du"] for l in d], ["331", "154", "154"])


class PhieuGopLuongTest(unittest.TestCase):
    def test_phieu_chi_gop_luong_khong_tinh_phan_luong(self):
        import datetime as dt
        import nguon
        goc = dict(y=2023, ct="PC1", gs=dt.date(2023, 2, 28), tk="111", no=0)
        d = [dict(goc, du="334", co=119_000_000, dg="Thanh toán lương"), dict(goc, du="154", co=10_800_000, dg="Thuê vp")]
        self.assertEqual(nguon.chi_tien_mat(d, {}), [])
        p = nguon.chi_tien_mat(d + [dict(goc, du="154", co=30_000_000, dg="Mua")], {})[0]
        self.assertEqual((p["tong"], p["nd"], dict(p["du"])), (40_800_000, "Thuê vp", {"154": 40_800_000}))


if __name__ == "__main__":
    unittest.main()
