"""Chạy: python -m unittest test_nkc -v. Dữ liệu giả."""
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


if __name__ == "__main__":
    unittest.main()
