"""Ghi rõ hai bản BCTC 2025 vào ghi chú KQ2.2 v2. Chỉ sửa ô ghi chú, số trong bảng giữ nguyên."""
import shutil
from copy import copy
from pathlib import Path
from xml.etree import ElementTree as ET
import openpyxl
from openpyxl.styles import Alignment
import build_gd1 as b

SCR = Path(__file__).parent
DST = b.OUT / "KQ2.2_Phan_tich_ho_so_cty_3603403068_2024-2025_v2.xlsx"


def tag(e):
    return e.tag.split("}")[-1]


def read(top):
    """Số năm 2025 trong BCTC của thư mục bắt đầu bằng `top`."""
    files = [p for p in b.RAW.rglob("*BCTC-01012025*.xml") if p.relative_to(b.RAW).parts[0].startswith(top)]
    assert len(files) == 1, files
    root = ET.parse(files[0]).getroot()
    out, sign = {}, ""
    for sec in root.iter():
        if tag(sec) == "ngayKy" and sec.text:
            sign = "/".join(reversed(sec.text.strip()[:10].split("-")))
        if tag(sec) == "PL_KQHDSXKD":
            for part in sec:
                if tag(part) == "NamNay":
                    for x in part:
                        if tag(x) in ("ct10", "ct11", "ct20"):
                            out[tag(x)] = float(x.text)
        if tag(sec) == "SoCuoiNam":
            for x in sec:
                if tag(x) == "ct140":
                    out["ct140"] = float(x.text)
    assert set(out) == {"ct10", "ct11", "ct20", "ct140"}, out
    return out, sign


def vn(v):
    return f"{v:,.0f}".replace(",", ".")


