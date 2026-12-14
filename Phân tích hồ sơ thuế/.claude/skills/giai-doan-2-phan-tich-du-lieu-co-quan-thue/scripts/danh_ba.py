"""Danh bạ trạng thái người nộp thuế: tự gộp mọi tệp danh bạ của hồ sơ và đọc trạng thái tạm do cán bộ nhập.

Mọi tệp tên có "danh ba" trong `3. DU LIEU BO SUNG*/3.2*` (và tệp khai ở nguon.danh_ba) được đọc; một MST có ở nhiều tệp
thì lấy theo tệp có ngày dữ liệu mới nhất (ngày trong tên tệp, không có thì ngày sửa tệp). Chép tệp mới vào là đủ.
"""
import datetime as dt
import re
from xml.etree import ElementTree as ET

import openpyxl

NS = "{urn:schemas-microsoft-com:office:spreadsheet}"
TEN_TAM = "NCC_chua_tra_duoc_{mst}.xlsx"


def thu_muc(goc):
    """Thư mục 3.2 của hồ sơ; None nếu không có."""
    ds = sorted(p for p in goc.glob("3. DU LIEU BO SUNG*/3.2*") if p.is_dir())
    return ds[0] if ds else None


def ngay_du_lieu(p):
    m = re.search(r"(20\d\d)[-_.](\d\d)[-_.](\d\d)", p.name)
    if m:
        try:
            return dt.date(*map(int, m.groups()))
        except ValueError:
            pass
    return dt.date.fromtimestamp(p.stat().st_mtime)


def tep_danh_ba(goc, khai=None):
    d = thu_muc(goc)
    ds = [p for p in d.iterdir() if p.suffix.lower() in (".xls", ".xlsx") and not p.name.startswith("~$")
          and "danhba" in re.sub(r"[^a-z]", "", p.name.lower())] if d else []
    if khai and khai.resolve() not in [p.resolve() for p in ds]:
        ds.append(khai)
    return sorted(ds, key=lambda p: (ngay_du_lieu(p), p.stat().st_size))


def _dong(p):
    """Các dòng {số cột: chữ} của tệp danh bạ (Excel XML hoặc xlsx)."""
    if p.suffix.lower() == ".xlsx":
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                for r in ws.iter_rows(values_only=True):
                    yield {i: str(v).strip() for i, v in enumerate(r, 1) if v not in (None, "")}
        finally:
            wb.close()  # Windows: không đóng thì không ghi đè, xóa được tệp
        return
    for ws in ET.parse(p).getroot().findall(f"{NS}Worksheet"):
        for row in ws.iter(f"{NS}Row"):
            o, i = {}, 0
            for c in row.findall(f"{NS}Cell"):
                i = int(c.get(f"{NS}Index") or i + 1)
                d = c.find(f"{NS}Data")
                if d is not None:
                    o[i] = "".join(d.itertext()).strip()
                i += int(c.get(f"{NS}MergeAcross") or 0)
            yield o


def doc_tep(p, chuan_mst):
    cot, ra = None, {}
    for o in _dong(p):
        if cot is None:
            if "Mã số thuế" in o.values():
                cot = o
            continue
        dong = {cot[k]: v for k, v in o.items() if k in cot}
        m = chuan_mst(dong.get("Mã số thuế", ""))
        if m:
            ra.setdefault(m, dong)
    return ra


def doc(goc, khai, chuan_mst):
    """({MST: dòng}, [(tên tệp, ngày dữ liệu, số MST)])."""
    ra, nhat_ky = {}, []
    for p in tep_danh_ba(goc, khai):
        try:
            m = doc_tep(p, chuan_mst)
        except (ET.ParseError, OSError, ValueError, KeyError) as e:
            nhat_ky.append((p.name, ngay_du_lieu(p), f"không đọc được: {type(e).__name__}"))
            continue
        ra.update(m)
        nhat_ky.append((p.name, ngay_du_lieu(p), len(m)))
    return ra, nhat_ky


def doc_sua_mst(goc, chuan_mst):
    """{MST ghi sai (đã chuẩn hóa): chuỗi MST đúng} từ mọi tệp xlsx trong thư mục 3.2 có hai cột "MST ghi trên bảng kê", "MST đúng"."""
    d = thu_muc(goc)
    ra = {}
    for p in sorted(d.glob("*.xlsx"), key=lambda p: p.stat().st_mtime) if d else []:
        if p.name.startswith("~$"):
            continue
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        dong = list(wb.worksheets[0].iter_rows(values_only=True))
        wb.close()
        cot = None
        for r in dong:
            if cot is None:
                if "MST ghi trên bảng kê" in r and "MST đúng" in r:
                    cot = r.index("MST ghi trên bảng kê"), r.index("MST đúng")
                continue
            sai, dung = (str(r[i] or "").strip() if i < len(r) else "" for i in cot)
            if chuan_mst(sai) and dung and sai != dung:
                ra[chuan_mst(sai)] = dung
    return ra


def doc_tam(goc, mst, chuan_mst):
    """{MST người bán: dict(tt, ngay, nguon)} cán bộ đã nhập trong phiếu chưa tra được."""
    d = thu_muc(goc)
    p = d / TEN_TAM.format(mst=mst) if d else None
    if not p or not p.is_file():
        return {}
    ra = {}
    cot = None
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    dong = list(wb.worksheets[0].iter_rows(values_only=True))
    wb.close()
    for r in dong:
        if cot is None:
            if "MST" in r and "Trạng thái tạm" in r:
                cot = {v: i for i, v in enumerate(r) if v}
            continue
        lay = lambda ten: r[cot[ten]] if ten in cot and cot[ten] < len(r) else None
        m, tt = chuan_mst(str(lay("MST") or "")), str(lay("Trạng thái tạm") or "").strip()
        if m and tt:
            ra[m] = dict(tt=tt, ngay=lay("Ngày đổi trạng thái"), nguon=str(lay("Nguồn, ngày tra") or "").strip())
    return ra
