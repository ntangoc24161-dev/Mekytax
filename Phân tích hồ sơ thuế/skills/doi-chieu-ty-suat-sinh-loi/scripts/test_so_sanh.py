"""Chạy: python -m unittest test_so_sanh -v"""
import unittest

import so_sanh as s

BANG = [dict(nguon="CCT", stt=1, nam=2022, ty_suat=2.0, nhom_nganh="A"), dict(nguon="CCT", stt=1, nam=2023, ty_suat=1.5, nhom_nganh="A"),
        dict(nguon="VPC", stt=1, nam=2019, ty_suat=4.0, nhom_nganh="A")]


class TyLe(unittest.TestCase):
    def test_cong_thuc(self):
        self.assertAlmostEqual(s.ty_suat(100, 80, 5, 5), 10.0)
        self.assertIsNone(s.ty_suat(0, 0))

    def test_thieu_nam_thi_lay_nam_gan_nhat_truoc_do(self):
        self.assertEqual(s.chuan(BANG, 1, 2025), {"CCT": (2023, 1.5), "VPC": (2019, 4.0)})
        self.assertEqual(s.chuan(BANG, 1, 2022), {"CCT": (2022, 2.0), "VPC": (2019, 4.0)})
        self.assertEqual(s.chuan(BANG, 1, 2018), {})

    def test_nhan(self):
        self.assertIn("Lỗ", s.danh_gia(-1, 2))
        self.assertIn("trên 50%", s.danh_gia(0.9, 2))
        self.assertIn("20-50%", s.danh_gia(1.4, 2))
        self.assertIn("Trong khoảng", s.danh_gia(2.2, 2))
        self.assertIn("Cao hơn", s.danh_gia(3, 2))


if __name__ == "__main__":
    unittest.main()
