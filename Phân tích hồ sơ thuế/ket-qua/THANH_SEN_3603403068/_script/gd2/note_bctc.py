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


old, d_old = read("1.")   # dữ liệu cơ quan thuế: số đang điền trong bảng
new, d_new = read("2.")   # bản công ty cung cấp

shutil.copy2(DST, SCR / "KQ2.2_truoc_khi_ghi_chu.xlsx")
wb = openpyxl.load_workbook(DST)
wk, wg = wb["KQ2_Kho_Gia_thanh"], wb["KQ2_Gia_thanh_va_Dinh_muc"]
assert wk["A35"].value in ("=IF(A8=\"\",\"\",A8)", 2025) and wk["E35"].value == old["ct140"], wk["E35"].value
assert wg["C22"].value == old["ct11"], wg["C22"].value

head = (f"BCTC 2025 CÓ HAI BẢN. Số trong dòng này lấy bản ở thư mục dữ liệu cơ quan thuế (ký {d_old}). "
        f"Bản công ty cung cấp (ký {d_new}, không thấy trong dữ liệu cơ quan thuế, cần tra tình trạng nộp): ")
tail = " Cờ máy và sheet tổng hợp vẫn tính theo bản ở thư mục cơ quan thuế."

so_154 = wk["E35"].value  # giữ để đối chiếu
t154 = 12270250807.0
wk["J35"] = (head + f"HTK [140] = {vn(new['ct140'])}; chênh so tổng 152+154 trên sổ ({vn(t154)}) = {vn(t154 - new['ct140'])}. "
             f"Theo bản đang điền ({vn(old['ct140'])}) chênh = {vn(t154 - old['ct140'])}." + tail)
so_632 = wg["B22"].value
wg["J22"] = (head + f"giá vốn [11] = {vn(new['ct11'])}; lãi gộp [20] = {vn(new['ct20'])}; chênh so TK 632 ({vn(so_632)}) = "
             f"{vn(so_632 - new['ct11'])}; biên lãi gộp {new['ct20'] / new['ct10']:.2%}; giá vốn / doanh thu thuần "
             f"{new['ct11'] / new['ct10']:.2%}. Theo bản đang điền chênh giá vốn = {vn(so_632 - old['ct11'])}." + tail
             + " Cột B lấy phát sinh Nợ TK 632 sổ cái.")

for ws, ref in ((wk, "J35"), (wg, "J22")):
    c = ws[ref]
    c.alignment = Alignment(wrap_text=True, vertical="top")
    f = copy(c.font)
    f.sz = 10
    c.font = f
    ws.column_dimensions["J"].width = 70
    row = c.row
    ws.row_dimensions[row].height = (len(c.value) // 78 + 2) * 13.5
wb.save(DST)
print("ban co quan thue ky", d_old, old)
print("ban cong ty ky", d_new, new)
print("da ghi chu J35 (Kho) va J22 (Gia thanh)")
