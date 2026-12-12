"""Kiểm thử phần ánh xạ BCTC Thông tư 200 của quy_tac.py (số giả)."""
import sys
import unittest
from pathlib import Path

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).parent))
sys.path.insert(0, str(Path(__file__).parents[2] / "giai-doan-2-phan-tich-du-lieu-co-quan-thue" / "scripts"))
import quy_tac as Q  # noqa: E402


class DoiTT200(unittest.TestCase):
    def test_doi_ma(self):
        cdkt = {"110": 5.0, "140": 7.0, "220": 30.0, "242": 4.0, "152": 2.0, "137": -1.0, "149": -3.0, "320": 10.0, "338": 6.0, "411": 100.0}
        kqkd = {"01": 50.0, "25": 3.0, "26": 8.0}
        b, l_ = Q.doi_tt200(cdkt, kqkd)
        self.assertEqual((b["150"], b["170"], b["181"], b["136"], b["142"], b["316"]), (30.0, 4.0, 2.0, -1.0, -3.0, 16.0))
        self.assertEqual((b["110"], b["140"], b["411"], b["220"]), (5.0, 7.0, 100.0, 30.0))  # mã cùng nghĩa giữ nguyên, mã gốc vẫn còn
        self.assertEqual((l_["24"], l_["01"]), (11.0, 50.0))
        self.assertNotIn("24", kqkd)  # không sửa dict gốc

    def test_thieu_ma_bang_0(self):
        b, l_ = Q.doi_tt200({}, {})
        self.assertEqual((b["316"], l_["24"]), (0, 0))


class GiaVonTheoKy(unittest.TestCase):
    @staticmethod
    def ct(y, dt_, gv):
        return dict(y=y, dt=dt_, gv=gv)

    def test_ket_chuyen_thang(self):
        ds = [self.ct(2024, 100, 0) for _ in range(40)] + [self.ct(2024, 0, 90) for _ in range(12)]
        self.assertEqual(Q.gv_theo_ky(ds), {2024: 12})

    def test_theo_tung_chung_tu(self):
        ds = [self.ct(2024, 100, 90) for _ in range(40)] + [self.ct(2024, 100, 0), self.ct(2024, 0, 50)]
        self.assertEqual(Q.gv_theo_ky(ds), {})

    def test_qua_nhieu_chung_tu_chi_632(self):
        ds = [self.ct(2024, 100, 0) for _ in range(40)] + [self.ct(2024, 0, 90) for _ in range(30)]
        self.assertEqual(Q.gv_theo_ky(ds), {})


class QuyCoBangKe(unittest.TestCase):
    def test_nam_thieu_va_dong_lac_khong_duoc_so(self):
        import datetime as dt
        bk = [dict(chieu="BAN", nam=y, ngay=dt.date(y, m, 5)) for y, m in ((2018, 1), (2018, 4), (2019, 2))]
        self.assertEqual(Q.quy_co_bang_ke(bk, "BAN"), {(2018, 1), (2018, 2)})
        self.assertEqual(Q.quy_co_bang_ke(bk, "MUA"), set())


if __name__ == "__main__":
    unittest.main()
