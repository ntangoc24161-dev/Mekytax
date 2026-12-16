"""Chạy: python -m unittest test_thu_vien -v   (trong thư mục scripts). Dữ liệu giả, không dùng hồ sơ thật."""
import datetime as dt
import unittest
from pathlib import Path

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

    def test_doc_ky_hieu_hai_cach_ghi(self):
        """Tệp ghi 'Ký hiệu hóa đơn' (không phải 'Ký hiệu HĐ') vẫn đọc được ký hiệu; cột 'Ký hiệu mẫu số' không bị nhận nhầm."""
        import tempfile
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["STT", "Ký hiệu mẫu số", "Ký hiệu hóa đơn", "Số hóa đơn", "Ngày lập", "MST người bán", "Tên người bán",
                   "Tổng tiền chưa thuế", "Tổng tiền thuế", "Tổng tiền thanh toán", "Trạng thái hóa đơn"])
        ws.append([1, "1", "C25TAA", "7", "02/01/2025", "0100000001", "Người bán A", 1000, 100, 1100, "Hóa đơn mới"])
        ws.append([2, "1", "C25TBB", "7", "03/01/2025", "0100000001", "Người bán A", 2000, 200, 2200, "Hóa đơn mới"])
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "hddt.xlsx"
            wb.save(p)
            inv, _ = tv.doc_hddt(p, {2025})
        self.assertEqual(sorted(x["kh"] for x in inv), ["C25TAA", "C25TBB"])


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



class NxtThangVaCongNo(unittest.TestCase):
    def _nxt(self, ws, thang, dk, nhap, xuat):
        ws.append(["BẢNG NHẬP XUẤT TỒN KHO HÀNG HÓA 156"])
        ws.append([f"THÁNG {thang}"])
        ws.append(["STT", "Mã hàng", "TÊN SẢN PHẨM", "Đơn vt", "TỒN ĐẦU KỲ", "", "NHẬP TRONG KỲ", "", "XUẤT TRONG KỲ", "", "TỒN CUỐI KỲ", ""])
        ws.append(["", "", "", "", "SL", "TT", "SL", "TT", "SL", "TT", "SL", "TT"])
        ws.append([1, "156.A", "Hàng A", "Cái", 1, dk, 1, nhap, 1, xuat, 1, dk + nhap - xuat])

    def test_nxt_moi_thang_mot_sheet_loc_dung_nam(self):
        import tempfile
        import openpyxl
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "NXT 156 2023.xlsx"
            wb = openpyxl.Workbook()
            self._nxt(wb.active, "12/2022", 0, 999, 0)
            wb.active.title = "12-22"  # sheet năm trước nằm lẫn trong tệp: phải bỏ
            for m, (dk, n, x) in ((1, (100, 50, 30)), (2, (120, 10, 20))):
                self._nxt(wb.create_sheet(f"{m:02d}-23"), f"{m:02d}/2023", dk, n, x)
            wb.save(p)
            items, tong = tv.doc_ton_kho(p)
        self.assertEqual(tong[1::2], [100, 60, 50, 110])
        self.assertEqual(tv.NXT_THANG_THIEU[p.name], list(range(3, 13)))

    def test_bang_tong_hop_cong_no(self):
        import tempfile
        import openpyxl
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "cn.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["BẢNG TỔNG HỢP CÔNG NỢ"])
            ws.append(["Tài Khoản : [1311 - Phải thu của khách hàng VND] "])
            ws.append(["Mã Khách hàng", "Tên Khách hàng", "Dư đầu", "", "Phát sinh", "", "Dư cuối", "", "Tài khoản"])
            ws.append(["", "", "Nợ", "Có", "Nợ", "Có", "Nợ", "Có"])
            ws.append(["K1", "Công ty A", 10, 0, 100, 90, 20, 0])
            ws.append(["K2", "Công ty B", 0, 5, 0, 0, 0, 5])
            wb.save(p)
            out, tong = tv.doc_cong_no(p, "131")
            self.assertEqual([x["so"] for x in out], [[10, 0, 100, 90, 20, 0], [0, 5, 0, 0, 0, 5]])
            self.assertEqual(tong, [10, 5, 100, 90, 20, 5])
            with self.assertRaises(ValueError):
                tv.doc_cong_no(p, "331")

    def test_ton_kho_ma_hieu_th156(self):
        import tempfile
        import openpyxl
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "SO CHI TIET THE KHO HH 2023.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "CT156"
            ws.append(["TỔNG HỢP VÀ CHI TIẾT NHẬP XUẤT TỒN"])
            th = wb.create_sheet("TH156")
            th.append(["SỔ TỔNG HỢP NHẬP XUẤT TỒN KHO"])
            th.append(["Tài khoản : 1561 - Hàng hóa"])
            th.append([""] * 12)
            th.append([""] * 12)
            th.append([""] * 12)
            th.append(["Mã", "Tên VTHH", "Đơn vị", "Tồn đầu kỳ", "", "Nhập trong kỳ", "", "Xuất trong kỳ", "", "Tồn cuối", "", "Đơn giá"])
            th.append(["hiệu", "", "tính", "S.Lượng", "G.Trị", "S.Lượng", "G.Trị", "S.Lượng", "G.Trị", "S.Lượng", "G.Trị", ""])
            th.append(["BAP", "Bắp khô", "kg", 10, 100, 0, 0, 0, 0, 10, 100, 10])
            th.append(["CO", "Khô dầu cọ", "kg", 5, 50, 20, 200, 8, 80, 17, 170, 10])
            wb.save(p)
            items, tong = tv.doc_ton_kho(p)
        self.assertEqual(sorted(x["ma"] for x in items), ["BAP", "CO"])
        self.assertEqual(tong, [15, 150, 20, 200, 8, 80, 27, 270])

if __name__ == "__main__":
    unittest.main()
