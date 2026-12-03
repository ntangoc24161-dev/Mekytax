import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import thu_vien as tv  # noqa: E402


class TestThang(unittest.TestCase):
    def test_gop_quy(self):
        t = {(2021, m): dict(ct22=str(m * 10), ct23="100", ct34="1000", ct43=str(m), loaiTKhai="B" if m == 2 else "C") for m in (1, 2, 3)}
        t[(2021, 4)] = dict(ct22="0", ct23="5", ct34="7", ct43="9", loaiTKhai="C")
        q = tv.gop_thang_thanh_quy(t)
        self.assertEqual(float(q[(2021, 1)]["ct23"]), 300)
        self.assertEqual(float(q[(2021, 1)]["ct34"]), 3000)
        self.assertEqual(q[(2021, 1)]["ct22"], "10")
        self.assertEqual(q[(2021, 1)]["ct43"], "3")
        self.assertEqual(q[(2021, 1)]["loaiTKhai"], "B")
        self.assertNotIn("thang_thieu", q[(2021, 1)])
        self.assertEqual(q[(2021, 2)]["thang_thieu"], "5,6")


if __name__ == "__main__":
    unittest.main()
