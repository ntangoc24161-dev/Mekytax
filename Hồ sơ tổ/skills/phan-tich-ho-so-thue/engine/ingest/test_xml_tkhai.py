"""Parser XML tờ khai: nhận BCTC B01b-DNN (maTKhai 684) và BCTC cũ (50). Không dùng MST/tên thật."""
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from ingest.xml_tkhai import parse_xml  # noqa: E402

B01B = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu xmlns="http://kekhaithue.gdt.gov.vn/TKhaiThue">
<TTinTKhaiThue><TKhaiThue><maTKhai>684</maTKhai>
<KyKKhaiThue><kyKKhai>2021</kyKKhai></KyKKhaiThue>
<loaiTKhai>C</loaiTKhai><soLan>0</soLan></TKhaiThue>
<NNT><mst>0101</mst><tenNNT>DN thu</tenNNT></NNT></TTinTKhaiThue>
<CTieuTKhaiChinh>
<PL_CDTK><SoCuoiNam><ct01>10</ct01><ct140>20</ct140></SoCuoiNam>
<SoDauNam><ct01>5</ct01><ct140>8</ct140></SoDauNam></PL_CDTK>
<PL_KQHDSXKD><NamNay><ct01>100</ct01><ct02>30</ct02></NamNay></PL_KQHDSXKD>
</CTieuTKhaiChinh>
</HSoThueDTu>
"""

BCTC50 = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu xmlns="http://kekhaithue.gdt.gov.vn/TKhaiThue">
<TTinTKhaiThue><TKhaiThue><maTKhai>50</maTKhai>
<KyKKhaiThue><kyKKhai>2015</kyKKhai></KyKKhaiThue>
<loaiTKhai>C</loaiTKhai><soLan>0</soLan></TKhaiThue>
<NNT><mst>0101</mst></NNT></TTinTKhaiThue>
<CTieuTKhaiChinh>
<PL_CDTK><SoCuoiNam><ct01>1</ct01></SoCuoiNam></PL_CDTK>
<PL_KQHDSXKD><NamNay><ct01>2</ct01></NamNay></PL_KQHDSXKD>
</CTieuTKhaiChinh>
</HSoThueDTu>
"""


class TestXmlBctcMaLoai(unittest.TestCase):
    def _ghi(self, xml):
        p = Path(tempfile.mkdtemp()) / "bctc.xml"
        p.write_text(xml, encoding="utf-8")
        return p

    def test_b01b_dnn_684(self):
        t = parse_xml(self._ghi(B01B))
        self.assertIsNotNone(t)
        self.assertEqual(t.loai, "bctc")
        self.assertEqual(t.ma_tkhai, "684")
        self.assertEqual(t.nam, 2021)
        self.assertEqual(t.bctc_cdkt_cuoi.get("140"), 20)
        self.assertEqual(t.bctc_kqkd.get("01"), 100)

    def test_bctc_cu_50(self):
        t = parse_xml(self._ghi(BCTC50))
        self.assertIsNotNone(t)
        self.assertEqual(t.loai, "bctc")
        self.assertEqual(t.nam, 2015)


if __name__ == "__main__":
    unittest.main()
