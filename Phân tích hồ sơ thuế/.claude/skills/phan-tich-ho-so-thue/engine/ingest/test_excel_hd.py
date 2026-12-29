"""Bảng kê HĐĐT ngoại tệ: quy đổi sang VND theo Tỷ giá cùng dòng. Không dùng MST/tên thật."""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from ingest.excel_hd import _sheet_rows  # noqa: E402

TIEU_DE = ["Số hóa đơn", "Ngày lập", "Mã số thuế người mua", "Tên người mua", "Đơn vị tiền tệ", "Tỷ giá",
           "Tổng tiền chưa thuế", "Tổng tiền thuế", "Tổng tiền thanh toán"]


def _bang(*dong):
    return [TIEU_DE, *dong]


class QuyDoiNgoaiTe(unittest.TestCase):
    def test_usd_nhan_ty_gia_va_vnd_giu_nguyen(self):
        rows = _bang(
            ["0001", "02/01/2023", "0101", "Khách A", "USD", 23460.0, 100, 10, 110],
            ["0002", "03/01/2023", "0102", "Khách B", "VND", 1, 1000000, 100000, 1100000],
            ["0003", "04/01/2023", "0103", "Khách C", "", "", 500, 0, 500],
        )
        out = _sheet_rows(Path("x.xlsx"), "2.BR", "ban", rows)
        self.assertEqual([h.doanh_so for h in out], [2346000, 1000000, 500])
        self.assertEqual([h.thue for h in out], [234600, 100000, 0])
        self.assertEqual([h.tong for h in out], [2580600, 1100000, 500])

    def test_thieu_ty_gia_giu_nguyen_va_canh_bao(self):
        rows = _bang(["0004", "05/01/2023", "0104", "Khách D", "EUR", "", 200, 20, 220])
        with self.assertLogs("ingest.excel_hd", level="WARNING") as cm:
            out = _sheet_rows(Path("x.xlsx"), "2.BR", "ban", rows)
        self.assertEqual([h.doanh_so for h in out], [200])
        self.assertTrue(any("không có tỷ giá" in m for m in cm.output))


if __name__ == "__main__":
    unittest.main()
