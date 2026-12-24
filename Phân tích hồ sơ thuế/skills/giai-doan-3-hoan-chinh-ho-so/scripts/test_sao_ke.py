"""Kiểm thử sao_ke.py bằng sao kê giả (số tự đặt, không phải số của công ty nào)."""
import datetime as dt
import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).parent))
import sao_ke as S  # noqa: E402

D = dt.date


def tep_sao_ke(thu_muc, ten, giao_dich, tk="111222333"):
    """Bố cục sao kê dạng ngân hàng: thông tin tài khoản, dòng tiêu đề song ngữ, số dư đầu kỳ, các giao dịch."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["THÔNG TIN TÀI KHOẢN KHÔNG KỲ HẠN"])
    ws.append(["Số tài khoản / Account No.:", tk, "Loại tiền / Currency:", "VND"])
    ws.append(["STT\nNo.", "Ngày giờ giao dịch\nTransaction Date Time", "Ngày hiệu lực", "Phát sinh nợ\nDebit Amount",
               "Phát sinh có\nCredit Amount", "Số dư\nBalance", "Diễn giải\nDescription"])
    ws.append(["Số dư đầu kỳ / Previous Balance ", "0.0"])
    for i, (ng, no, co, dg) in enumerate(giao_dich, 1):
        ws.append([float(i), f"{ng:%d/%m/%Y} 10:00:00", f"{ng:%d/%m/%Y}", str(float(no)), str(float(co)), "0.0", dg])
    p = Path(thu_muc) / ten
    wb.save(p)
    return p


def ngay_nkc(y, m, d_, tk, no, co):
    return dict(y=y, gs=D(y, m, d_), tk=tk, no=no, co=co)


class DocSaoKe(unittest.TestCase):
    def test_doc_va_gop_trung(self):
        with tempfile.TemporaryDirectory() as t:
            gd = [(D(2024, 1, 5), 0, 500_000_000, "KH A THANH TOAN HOA DON 1 From: CONG TY A"), (D(2024, 1, 9), 120_000_000, 0, "TT TIEN HANG To: CONG TY B")]
            p1 = tep_sao_ke(t, "a.xlsx", gd)
            p2 = tep_sao_ke(t, "b.xlsx", gd)  # chép trùng
            kq, loi = S.gop([p1, p2])
            self.assertEqual(loi, [])
            self.assertEqual(len(kq), 2)
            self.assertEqual((kq[0]["co"], kq[1]["no"], kq[0]["tk"]), (500_000_000, 120_000_000, "111222333"))

    def test_tep_la_bao_loi_khong_dung(self):
        with tempfile.TemporaryDirectory() as t:
            wb = openpyxl.Workbook()
            wb.active.append(["không phải sao kê"])
            p = Path(t) / "x.xlsx"
            wb.save(p)
            kq, loi = S.gop([p])
            self.assertEqual(kq, [])
            self.assertEqual(len(loi), 1)


class DoiChieuSo(unittest.TestCase):
    def gd(self):
        a = [(D(2024, 2, 1), 0, 1_000, "x"), (D(2024, 2, 28), 0, 0, "x"), (D(2024, 3, 3), 0, 1_000_000_000, "KH"), (D(2024, 3, 29), 0, 0, "x"),
             (D(2024, 4, 1), 0, 0, "x"), (D(2024, 4, 29), 0, 0, "x")]
        return a

    def test_thang_lech(self):
        with tempfile.TemporaryDirectory() as t:
            kq, _ = S.gop([tep_sao_ke(t, "a.xlsx", self.gd())])
            nkc = [ngay_nkc(2024, 3, 3, "1121", 1_000_000_000, 0), ngay_nkc(2024, 3, 10, "1121", 300_000_000, 0),  # sổ thừa 300 triệu
                   ngay_nkc(2024, 3, 10, "5111", 0, 300_000_000)]
            ra = S.doi_chieu_so(kq, nkc)
            self.assertEqual([(x["y"], x["m"]) for x in ra], [(2024, 3)])
            self.assertEqual(round(ra[0]["lech_thu"]), 300_000_000)

    def test_thang_chua_phu_het_khong_xet(self):
        with tempfile.TemporaryDirectory() as t:
            kq, _ = S.gop([tep_sao_ke(t, "a.xlsx", [(D(2023, 12, 22), 0, 5, "x"), (D(2023, 12, 31), 0, 0, "x")])])
            self.assertEqual(S.thang_day_du(kq), set())  # tháng 12 chỉ có từ ngày 22


class KhopHoaDon(unittest.TestCase):
    ngg = staticmethod(lambda ng: 20_000_000)

    def hd(self, so, mst, ng, gt, ten="CÔNG TY TNHH THÉP ĐẠI PHÁT"):
        return dict(so=so, mst=mst, ngay=ng, gt=gt, thue=round(gt * 0.1), ten=ten)

    def chay(self, hoa_don, giao_dich):
        with tempfile.TemporaryDirectory() as t:
            # bao quanh bằng giao dịch đầu và cuối để sao kê phủ cả quý
            gd = [(D(2024, 1, 1), 0, 0, "dau")] + giao_dich + [(D(2024, 9, 30), 0, 0, "cuoi")]
            kq, _ = S.gop([tep_sao_ke(t, "a.xlsx", gd)])
            return S.khop_hoa_don(hoa_don, kq, self.ngg)

    def test_khop_dung_so_tien(self):
        r = self.chay([self.hd("1", "0100", D(2024, 3, 10), 100_000_000)], [(D(2024, 3, 20), 110_000_000, 0, "TT HD 1 To: CONG TY THEP DAI PHAT")])
        self.assertEqual((len(r["khop"]), len(r["khong_thay"]), len(r["doi_tuong"])), (1, 0, 0))

    def test_khac_so_tien_nhung_dung_ten(self):
        r = self.chay([self.hd("1", "0100", D(2024, 3, 10), 100_000_000)], [(D(2024, 3, 20), 50_000_000, 0, "TT TIEN THEP To: CONG TY TNHH THEP DAI PHAT")])
        self.assertEqual((len(r["khop"]), len(r["doi_tuong"]), len(r["khong_thay"])), (0, 1, 0))

    def test_khong_thay(self):
        r = self.chay([self.hd("1", "0100", D(2024, 3, 10), 100_000_000)], [(D(2024, 3, 20), 7_000_000, 0, "TIEN AN To: QUAN COM")])
        self.assertEqual(len(r["khong_thay"]), 1)

    def test_tra_gop_mot_lan_cho_hai_hoa_don_cung_ngay(self):
        hd = [self.hd("1", "0100", D(2024, 3, 10), 30_000_000), self.hd("2", "0100", D(2024, 3, 10), 40_000_000)]
        r = self.chay(hd, [(D(2024, 3, 12), 77_000_000, 0, "TT HD 1,2 To: CONG TY THEP DAI PHAT")])
        self.assertEqual((len(r["khop"]), len(r["khong_thay"])), (2, 0))

    def test_moi_giao_dich_chi_dung_mot_lan(self):
        hd = [self.hd("1", "0100", D(2024, 3, 10), 100_000_000), self.hd("2", "0200", D(2024, 3, 11), 100_000_000, ten="CÔNG TY ABC")]
        r = self.chay(hd, [(D(2024, 3, 20), 110_000_000, 0, "TT To: CONG TY THEP DAI PHAT")])
        self.assertEqual((len(r["khop"]), len(r["khong_thay"])), (1, 1))

    def test_ngoai_ky_va_duoi_nguong(self):
        r = self.chay([self.hd("1", "0100", D(2023, 6, 1), 100_000_000), self.hd("2", "0100", D(2024, 3, 10), 5_000_000)], [])
        self.assertEqual((len(r["ngoai"]), r["tong"]), (1, 1))  # hóa đơn 5 triệu dưới ngưỡng, không tính

    def test_sat_cuoi_ky_khong_xet(self):
        r = self.chay([self.hd("1", "0100", D(2024, 9, 20), 100_000_000)], [])
        self.assertEqual((len(r["cuoi_ky"]), len(r["khong_thay"])), (1, 0))


class DoiTacVaTienMat(unittest.TestCase):
    def test_hai_chieu_va_hoan_tra(self):
        with tempfile.TemporaryDirectory() as t:
            gd = [(D(2024, 5, 1), 0, 600_000_000, "KH THANH TOAN HD From: CONG TY CP TAP DOAN ALPHA"),
                  (D(2024, 5, 20), 600_000_000, 0, "HOAN TRA To: CONG TY CP TAP DOAN ALPHA"),
                  (D(2024, 6, 1), 0, 900_000_000, "CONG TY BETA THANH TOAN From: CONG TY BETA")]
            kq, _ = S.gop([tep_sao_ke(t, "a.xlsx", gd)])
            hai, cap = S.doi_tac(kq, "CÔNG TY TNHH GAMMA")
            self.assertEqual([h["khoa"] for h in hai], ["ALPHA"])
            self.assertEqual((len(cap), round(cap[0]["so"])), (1, 600_000_000))

    def test_rut_nop_tien_mat_va_chuyen_tai_khoan(self):
        with tempfile.TemporaryDirectory() as t:
            gd = [(D(2024, 5, 1), 700_000_000, 0, "CTK RUT TM TO:123 QUA NAPAS"), (D(2024, 5, 2), 0, 200_000_000, "NGUYEN VAN A NOP TM"),
                  (D(2024, 5, 3), 0, 50_000_000, "CHUYEN TIEN SANG TK EXIMBANK")]
            kq, _ = S.gop([tep_sao_ke(t, "a.xlsx", gd)])
            self.assertEqual(S.tien_mat(kq), {2024: dict(rut=700_000_000.0, nop=200_000_000.0)})
            self.assertEqual(len(S.chuyen_tk(kq)), 1)
            hai, _ = S.doi_tac(kq, "")
            self.assertEqual(hai, [])  # rút, nộp tiền mặt không phải đối tác


class TuKhoa(unittest.TestCase):
    def test_bo_tu_chung(self):
        self.assertEqual(S.tu_khoa("CÔNG TY TNHH THƯƠNG MẠI VÀ DỊCH VỤ LÊ NGUYỄN"), ["LE", "NGUYEN"])


if __name__ == "__main__":
    unittest.main()
