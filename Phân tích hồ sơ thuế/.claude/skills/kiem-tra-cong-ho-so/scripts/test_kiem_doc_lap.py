import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import kiem_doc_lap as KD  # noqa: E402


class TestKiemDocLap(unittest.TestCase):
    def test_so_trong(self):
        self.assertEqual(KD.so_trong(1234.0), [1234.0])
        self.assertEqual(KD.so_trong("Lệch 123.456.789 đồng, quý 4 là -2,000,000,001"), [123456789.0, -2000000001.0])
        self.assertEqual(KD.so_trong("năm 2024"), [])
        self.assertEqual(KD.so_trong(None), [])

    def test_tim_khop(self):
        d = KD.DocLap.__new__(KD.DocLap)
        d.so = {("GTGT [34]", "2024"): 1_000_000_000.0, ("BCTC [01] doanh thu trừ GTGT [34]", "2024"): -123_456_789.0}
        self.assertTrue(d.tim_khop(123_456_789))
        self.assertTrue(d.tim_khop(1_000_000_500))
        self.assertFalse(d.tim_khop(1_000_005_000))


if __name__ == "__main__":
    unittest.main()
