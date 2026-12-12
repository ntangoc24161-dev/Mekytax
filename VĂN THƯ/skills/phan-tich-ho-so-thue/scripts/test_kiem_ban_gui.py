"""Chạy: python -m unittest test_kiem_ban_gui (dữ liệu giả)."""
import unittest

import openpyxl

import kiem_ban_gui as k


def so(*dong):
    wb = openpyxl.Workbook()
    for d in dong:
        wb.active.append([d])
    return wb


class BanGui(unittest.TestCase):
    def test_bat_duoc(self):
        kq = k.tim(so("Người bán trong sheet F0", "Mức khả năng cao", "Theo TN18", "cán bộ chốt"))
        self.assertEqual(len(kq), 4)

    def test_khong_bat_nham(self):
        self.assertEqual(k.tim(so("Giải trình các khoản chi tiền mặt", "Điện thoại (mã DT01, mua 07/2025)", "HD12/HĐKT/2021")), [])


if __name__ == "__main__":
    unittest.main()
