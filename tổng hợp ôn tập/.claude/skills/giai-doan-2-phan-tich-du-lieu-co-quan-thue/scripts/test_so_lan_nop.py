import json
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import so_lan_nop as SL  # noqa: E402

MAU = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu xmlns="http://kekhaithue.gdt.gov.vn/TKhaiThue"><HSoKhaiThue>
<TTinChung><TTinTKhaiThue><TKhaiThue><maTKhai>842</maTKhai><KyKKhaiThue><kyKKhai>1/2024</kyKKhai></KyKKhaiThue>
<loaiTKhai>{loai}</loaiTKhai><soLan>{lan}</soLan><ngayLapTKhai>{ngay}</ngayLapTKhai></TKhaiThue>
<NNT><mst>{mst}</mst></NNT></TTinTKhaiThue></TTinChung>
<CTieuTKhaiChinh><ct23>1000000</ct23><ct34>{dt}</ct34><ct35>{thue}</ct35></CTieuTKhaiChinh>
</HSoKhaiThue></HSoThueDTu>"""


class TestSoLanNop(unittest.TestCase):
    def setUp(self):
        self.d = Path(tempfile.mkdtemp())
        x = self.d / "1.1"
        x.mkdir()
        (x / "a.xml").write_text(MAU.format(loai="C", lan=0, ngay="2024-04-20", mst="0101", dt=100000000, thue=10000000), encoding="utf-8")
        (x / "a_ban_sao.xml").write_text(MAU.format(loai="C", lan=0, ngay="2024-04-20", mst="0101", dt=100000000, thue=10000000), encoding="utf-8")
        (x / "b.xml").write_text(MAU.format(loai="B", lan=1, ngay="2026-06-30", mst="0101", dt=150000000, thue=15000000), encoding="utf-8")
        (x / "khac.xml").write_text(MAU.format(loai="C", lan=0, ngay="2024-04-20", mst="0999", dt=1, thue=1), encoding="utf-8")
        self.cfg = dict(mst="0101", ky=[2024], thu_muc_ho_so=str(self.d), nguon=dict(to_khai_xml="1.1/*.xml"))

    def test_gom_va_so(self):
        tong, chi, trung, khac = SL.lap(self.cfg, self.d, SL.ngay("2026-01-01"))
        self.assertEqual(len(tong), 1)
        r = tong[0]
        self.assertEqual((r[0], r[1], r[2]), ("GTGT", "Q1/2024", 2))
        self.assertIn("Tổng doanh thu bán ra", r[8])
        self.assertEqual(r[9], "Có")
        self.assertEqual(len(trung), 1)
        self.assertEqual(khac, ["khac.xml"])
        doi = {x[6]: x[10] for x in chi}
        self.assertEqual(doi, {"34": 50000000, "35": 5000000})

    def test_ghi_tep(self):
        tong, chi, trung, khac = SL.lap(self.cfg, self.d)
        out = self.d / "o.xlsx"
        SL.ghi(self.cfg, tong, chi, trung, khac, out, None)
        self.assertTrue(out.exists())
        json.dumps(tong)


if __name__ == "__main__":
    unittest.main()
