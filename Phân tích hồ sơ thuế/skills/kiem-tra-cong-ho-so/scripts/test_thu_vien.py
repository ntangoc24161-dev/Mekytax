"""Chạy: python -m unittest test_thu_vien -v   (trong thư mục scripts). Dữ liệu giả, không dùng hồ sơ thật."""
import datetime as dt
import unittest

import thu_vien as tv


def hd(so, mst, gt, ngay="2025-01-10", ten="CÔNG TY A"):
    return dict(so=so, mst=mst, gt=float(gt), ngay=dt.date.fromisoformat(ngay), ten=ten)


class SoTien(unittest.TestCase):
    def test_hai_kieu_dau(self):
        self.assertEqual(tv.so_tien("1.234.567,5"), 1234567.5)
        self.assertEqual(tv.so_tien("1,234,567.5"), 1234567.5)
        self.assertEqual(tv.so_tien("(2.000)"), -2000)
        self.assertEqual(tv.so_tien(None), 0)


class HoaDon(unittest.TestCase):
    def test_chi_loai_thay_the_va_huy(self):
        for ma in ("4", "6", "Hóa đơn đã bị thay thế", "Hóa đơn đã bị hủy"):
            self.assertTrue(tv.hoa_don_bi_loai(ma), ma)
        for ma in ("1", "2", "3", "5", "Hóa đơn mới", "Hóa đơn thay thế", "Hóa đơn điều chỉnh", "Hóa đơn đã bị điều chỉnh"):
            self.assertFalse(tv.hoa_don_bi_loai(ma), ma)

    def test_hoa_don_ban_hang_lay_tong_thanh_toan(self):
        self.assertEqual(tv.gia_tri_hoa_don("", 500000), (500000.0, "lấy tổng thanh toán"))
        self.assertEqual(tv.gia_tri_hoa_don(0, 500000), (0.0, None))  # số 0 ghi rõ thì giữ 0
        self.assertEqual(tv.gia_tri_hoa_don(None, None), (0.0, "không có giá trị"))


class GhepHoaDon(unittest.TestCase):
    def test_ghi_nham_so_khong_bi_coi_la_thieu(self):
        k = tv.ghep_hoa_don([hd("3935", "37", 491879677, "2025-11-24")], [hd("3955", "37", 491879677, "2025-11-25")])
        self.assertEqual(len(k["ghi_nham_so"]), 1)
        self.assertEqual((k["chi_bang_ke"], k["chi_hddt"]), ([], []))

    def test_qua_xa_ngay_thi_van_la_thieu(self):
        k = tv.ghep_hoa_don([hd("1", "37", 5000000, "2025-01-01")], [hd("2", "37", 5000000, "2025-03-01")])
        self.assertEqual((len(k["chi_bang_ke"]), len(k["chi_hddt"])), (1, 1))

    def test_bang_ke_nhieu_dong_mot_hoa_don(self):
        k = tv.ghep_hoa_don([hd("1", "37", 300000)], [hd("1", "37", 100000), hd("1", "37", 200000)])
        self.assertEqual((len(k["khop"]), len(k["chi_bang_ke"]), len(k["lech_tien"])), (1, 0, 0))

    def test_ghi_trung_o_hai_ngay_thi_dong_thua_van_lo_ra(self):
        k = tv.ghep_hoa_don([hd("1", "37", 100000, "2025-01-10")],
                            [hd("1", "37", 100000, "2025-01-10"), hd("1", "37", 100000, "2025-06-10")])
        self.assertEqual((len(k["khop"]), len(k["chi_bang_ke"])), (1, 1))

    def test_cung_so_lech_tien(self):
        k = tv.ghep_hoa_don([hd("7", "37", 100000)], [hd("7", "37", 160000)])
        self.assertEqual(len(k["lech_tien"]), 1)


class GhepDoiTuong(unittest.TestCase):
    inv = [hd("1", "0300000001", 10, ten="CÔNG TY TNHH TM DV KỸ THUẬT MẪU MỘT"), hd("2", "0300402026", 10, ten="CÔNG TY CỔ PHẦN MẪU HAI"),
           hd("3", "0100000948071", 10, ten="NH TMCP CONG THUONG - CN MẪU HAI")]

    def test_bi_danh(self):
        self.assertEqual(tv.ghep_doi_tuong("OH", "Mẫu Một CO.LTD", self.inv), [])
        self.assertEqual(len(tv.ghep_doi_tuong("OH", "Mẫu Một CO.LTD", self.inv, {"OH": "0300000001"})), 1)

    def test_duoi_mst_va_ma_co_gach(self):
        self.assertEqual(len(tv.ghep_doi_tuong("402026", "Tên khác", self.inv)), 1)
        self.assertEqual(len(tv.ghep_doi_tuong("000948-071", "Tên khác", self.inv)), 1)

    def test_ten_viet_tat(self):
        self.assertEqual(len(tv.ghep_doi_tuong("X", "CÔNG TY TRÁCH NHIỆM HỮU HẠN THƯƠNG MẠI DỊCH VỤ KỸ THUẬT MẪU MỘT", self.inv)), 1)


if __name__ == "__main__":
    unittest.main()
