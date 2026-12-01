"""Chạy: python -m unittest test_kiem_khau_hao -v (dữ liệu giả)."""
import datetime as dt
import unittest

import kiem_khau_hao as k


def tai_san(**kw):
    d = {"ma tscd": "A1", "ten tscd": "Máy thử", "nguyen gia": 120_000_000, "thoi gian sd (thang)": 120,
         "ngay bat dau tinh kh": dt.date(2024, 1, 1), "hao mon trong ky": 12_000_000}
    d.update(kw)
    return d


class KhauHao(unittest.TestCase):
    def test_tron_nam_va_theo_ngay(self):
        self.assertAlmostEqual(k.khau_hao_nam(120e6, 120, dt.date(2024, 1, 1), 2025), 12e6)
        self.assertAlmostEqual(k.khau_hao_nam(120e6, 120, dt.date(2024, 11, 16), 2024), 1e6 * 15 / 30 + 1e6)

    def test_khong_vuot_gia_tri(self):
        self.assertAlmostEqual(k.khau_hao_nam(24e6, 24, dt.date(2023, 1, 1), 2025), 0.0)
        self.assertAlmostEqual(k.khau_hao_nam(24e6, 24, dt.date(2024, 1, 1), 2025), 12e6)

    def test_khop_thi_khong_bao(self):
        self.assertEqual(k.kiem_tscd([tai_san()], 2025)[0], [])

    def test_cac_dau_hieu(self):
        ds = [tai_san(**{"hao mon trong ky": 24_000_000}),
              tai_san(**{"ma tscd": "A2", "nguyen gia": 20_000_000, "hao mon trong ky": 2_000_000}),
              tai_san(**{"ma tscd": "X", "ten tscd": "Xe ô tô 5 chỗ", "nguyen gia": 2_000_000_000, "hao mon trong ky": 200_000_000})]
        kq = k.kiem_tscd(ds, 2025, {"A1": "D1"}, {"D1": (6, 8, "đường bộ")})[0]
        self.assertEqual([(m, t) for m, t, _ in kq], [("KH01", "A1"), ("KH06", "A1"), ("KH02", "A2"), ("KH05", "X")])
        self.assertIn("40,000,000", kq[-1][2])

    def test_ccdc_va_ten_xe(self):
        ds = [{"ma ccdc": "C1", "gia tri ccdc": 40e6, "sl ghi tang": 1, "so ky phan bo": 48},
              {"ma ccdc": "C2", "gia tri ccdc": 40e6, "sl ghi tang": 4, "so ky phan bo": 36}]
        self.assertEqual([m for m, _, _ in k.kiem_ccdc(ds)], ["KH03", "KH04"])
        self.assertFalse(k.la_oto_den_9_cho("Xe ô tô khách 29 chỗ"))
        self.assertFalse(k.la_oto_den_9_cho("Xe nâng tay"))

    def test_doc_bang_va_khung(self):
        rows = [["Tiêu đề"], ["Mã TSCĐ", "Nguyên giá"], ["A1", 5], ["Tổng cộng", 5], ["Người lập biểu", None], [None, None]]
        self.assertEqual(len(k.doc_bang(rows, "Mã TSCĐ", "Nguyên giá")), 1)
        self.assertEqual(k.doc_khung()["D1"][:2], (6, 10))


if __name__ == "__main__":
    unittest.main()
