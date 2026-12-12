"""Kiểm thử tncn_bo_sung của lap_kq3.py (tờ khai giả, không dùng số thật)."""
import sys
import unittest
from pathlib import Path
from xml.etree import ElementTree as ET

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).parent))
import lap_kq3 as K  # noqa: E402


def tk(**ct):
    x = "".join(f"<ct{k[2:]}>{v}</ct{k[2:]}>" for k, v in ct.items())
    return ET.fromstring(f'<HSo xmlns="http://kekhaithue.gdt.gov.vn/TKhaiThue"><CTieuTKhaiChinh>{x}</CTieuTKhaiChinh></HSo>')


class TncnBoSung(unittest.TestCase):
    def test_chi_lay_ban_bo_sung_con_thue(self):
        nam = {("953", 2021): (1, tk(ct16=12, ct23=500, ct38=30, ct40=20), "a"),
               ("953", 2022): (0, tk(ct16=3, ct23=90, ct40=7), "b"),      # lần đầu: bỏ qua
               ("953", 2023): (2, tk(ct16=5, ct23=80, ct40=0), "c"),      # bổ sung nhưng không còn thuế
               ("842", 2021): (1, tk(ct40=99), "d")}                      # mẫu khác
        self.assertEqual(K.tncn_bo_sung(nam, [2021, 2022, 2023, 2024]), [(2021, 1, 12.0, 500.0, 30.0, 20.0)])

    def test_rong(self):
        self.assertEqual(K.tncn_bo_sung({}, [2021]), [])


if __name__ == "__main__":
    unittest.main()
