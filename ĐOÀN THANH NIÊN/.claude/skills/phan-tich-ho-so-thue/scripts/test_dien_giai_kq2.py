"""Chạy: python -m unittest test_dien_giai_kq2 (dữ liệu giả)."""
import json
import unittest

import openpyxl

import dien_giai_kq2 as d

ND = {"S1": {"dien_giai": ["a"], "can_kiem": ["b"]}, "Thieu": {"dien_giai": ["x"], "can_kiem": ["y"]}}


class DienGiai(unittest.TestCase):
    def test_ghi_cuoi_sheet_va_chay_lai(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "S1"
        ws["A1"], ws["B5"] = "tiêu đề", 7
        self.assertEqual(d.them_vao_sheet(wb, ND), ["S1"])
        n = ws.max_row
        d.them_vao_sheet(wb, ND, {"S1": ["nx"]})
        self.assertEqual(ws.max_row, n)
        self.assertEqual(ws["A7"].value, d.TIEU_DE)
        self.assertEqual(ws["B5"].value, 7)
        self.assertIn("1. nx", [c.value for c in ws["A"]])

    def test_sheet_huong_dan(self):
        wb = openpyxl.Workbook()
        wb.active.title = "S1"
        d.them_sheet_huong_dan(wb, ND)
        d.them_sheet_huong_dan(wb, ND)
        self.assertEqual(wb.sheetnames, ["S1", d.SHEET_HD])

    def test_noi_dung_chung(self):
        nd = json.loads(d.NOI_DUNG.read_text(encoding="utf-8"))
        self.assertEqual(d.loai("KQ2.2_x.xlsx"), "KQ2.2")
        for k in ("KQ2.1", "KQ2.2"):
            for v in nd[k].values():
                self.assertTrue(v["dien_giai"] and v["can_kiem"])


if __name__ == "__main__":
    unittest.main()
