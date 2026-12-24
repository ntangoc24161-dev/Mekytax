"""Bổ sung "vật tư xuất vượt định mức" (tính ra giá trị) vào bóc tách chi phí loại TNDN của KQ3 kết luận.

    python bo_sung_vuot_dinh_muc.py <cau_hinh_ho_so.json> --file <vuot_dinh_muc.json> --ver v9

Tệp JSON (do cán bộ hoặc bước phân tích trước lập, script không tự đọc tệp định mức vì mỗi công ty một bố cục):
  {"nhom": "Vật tư xuất vượt định mức tiêu hao", "muc": "Giá vốn hàng bán", "tk": "621", "muc_do": "Cần giải trình",
   "ho_so_can": "Bảng định mức, quyết toán vật tư từng lô, biên bản hao hụt, phế liệu thu hồi",
   "dong": [{"nam": 2024, "vat_tu": "Thép H200", "xuat": 276137, "gia_tri_xuat": 5483115123, "dinh_muc": 275243.87,
             "dvt": "kg", "co_so": "Định mức theo bảng của công ty, gồm hàng nhập kho 2024 ghi nghiệm thu 2025", "ghi_chu": "..."}]}
Giá trị vượt = max(0, xuất - định mức) x đơn giá bình quân xuất (giá trị xuất / số lượng xuất), làm tròn đồng.
Ghi vào bản sao của KQ3 hiện hành (không ghi đè):
  - sheet Boc_tach_TNDN: thêm dòng vào bảng chi tiết E, mở rộng vùng SUMIFS của bảng B, C;
  - sheet Boc_tach_Cau_thanh: thêm một phần cuối sheet và một dòng ở tóm tắt;
  - sheet Vuot_dinh_muc: bảng tính từng vật tư.
Năm của dòng là năm xuất kho; phần vào chi phí chạy theo tỷ lệ kết chuyển TK 154 sang giá vốn của sheet, như các khoản mua khác.
Sau khi chạy: mở Excel tính lại (chay_ho_so.tinh_lai) rồi chạy kiem_doc_lap.py.
"""
import argparse
import datetime as dt
import json
import re
import sys
from copy import copy
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L_

sys.dont_write_bytecode = True
D = Path(__file__).resolve().parent
sys.path.insert(0, str(D))
import bo_sung_nhap_truoc as NT  # noqa: E402

DO, DAM_DO = NT.DO, NT.DAM_DO
COT_NAM = "BCDEF"  # tỷ lệ kết chuyển từng năm ở dòng 7 của Boc_tach_TNDN, theo thứ tự năm của kỳ


def tinh(dong):
    ra = []
    for x in dong:
        don_gia = x["gia_tri_xuat"] / x["xuat"]
        vuot = max(0.0, x["xuat"] - x["dinh_muc"])
        ra.append(dict(x, don_gia=don_gia, vuot=vuot, gia_tri=round(vuot * don_gia)))
    return ra


def chuoi_vao_cp(o_gia_tri, y0, n):
    """Công thức 'vào chi phí' cho n năm, khoản phát sinh ở năm thứ y0 (0 là năm đầu kỳ); chạy theo tỷ lệ dòng 7 của Boc_tach_TNDN."""
    ra = []
    for j in range(n):
        if j < y0:
            ra.append(f"=ROUND({o_gia_tri}*0,0)")
            continue
        he = "".join(f"*(1-Boc_tach_TNDN!${COT_NAM[k]}$7)" for k in range(y0, j)) + f"*Boc_tach_TNDN!${COT_NAM[j]}$7"
        ra.append(f"=ROUND({o_gia_tri}*1{he},0)")
    return ra


def chep_kieu(src, dst):
    if src.has_style:
        dst.font, dst.fill, dst.border = copy(src.font), copy(src.fill), copy(src.border)
        dst.alignment, dst.number_format = copy(src.alignment), src.number_format


def sheet_tinh(wb, h, cfg_d, ds):
    if "Vuot_dinh_muc" in wb.sheetnames:
        del wb["Vuot_dinh_muc"]
    ws = wb.create_sheet("Vuot_dinh_muc")
    ws.sheet_properties.tabColor = DAM_DO
    NT.o(ws, 1, 1, f"BS03. VẬT TƯ XUẤT VƯỢT ĐỊNH MỨC TIÊU HAO - {h.ten} - MST {h.mst}", True, DAM_DO, co=13, khung=False).alignment = Alignment(wrap_text=False)
    NT.o(ws, 2, 1, "Vượt = xuất kho trừ định mức của công ty (nếu dương); giá trị vượt = vượt x đơn giá bình quân xuất kho. Là nội dung cần giải trình, chưa phải kết luận. "
                   "Dòng không vượt giữ lại để đối chiếu.", nghieng=True, khung=False).alignment = Alignment(wrap_text=False)
    cot = ["Năm", "Vật tư", "Đơn vị", "Xuất kho (số lượng)", "Giá trị xuất kho", "Đơn giá bình quân", "Định mức theo công ty", "Vượt định mức", "Giá trị vượt (đồng)", "Cơ sở tính định mức", "Ghi chú"]
    for i, t in enumerate(cot, 1):
        NT.o(ws, 4, i, t, True, "FFFFFF", DAM_DO)
    for k, x in enumerate(ds, 5):
        v = [x["nam"], x["vat_tu"], x.get("dvt", "kg"), x["xuat"], x["gia_tri_xuat"], f"=E{k}/D{k}", x["dinh_muc"], f"=MAX(0,D{k}-G{k})", f"=ROUND(H{k}*F{k},0)",
             x.get("co_so"), x.get("ghi_chu")]
        for j, val in enumerate(v, 1):
            NT.o(ws, k, j, val, nen=None, dang="#,##0.00" if j in (4, 7, 8) else "#,##0" if j in (5, 6, 9) else None, mau="000000")
    r = 5 + len(ds)
    NT.o(ws, r, 1, "Cộng", True, "000000")
    NT.o(ws, r, 9, f"=SUM(I5:I{r - 1})", True, "000000", dang="#,##0")
    for col, w in zip("ABCDEFGHIJK", (7, 26, 8, 16, 18, 14, 16, 14, 18, 52, 52)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "C5"
    return ws


def tndn(wb, ds_vuot, cfg, ky, nhom, muc, tk, muc_do, ho_so):
    ws = wb["Boc_tach_TNDN"]
    hang_cuoi = max(r for r in range(43, ws.max_row + 1) if ws.cell(r, 1).value)
    cuoi_cu = hang_cuoi
    stt = max(int(ws.cell(r, 9).value) for r in range(43, hang_cuoi + 1) if str(ws.cell(r, 9).value or "").isdigit())
    mau = 55 if ws.cell(55, 1).value == "Cần giải trình" else hang_cuoi
    n = len(ky)
    them = []
    for x in ds_vuot:
        if x["gia_tri"] <= 0 or x["nam"] not in ky:
            continue
        hang_cuoi += 1
        stt += 1
        y0 = ky.index(x["nam"])
        gt = f"K{hang_cuoi}"
        v = {1: muc_do, 2: nhom, 3: "Định mức", 4: str(x["nam"]), 7: tk, 8: x["vat_tu"], 9: str(stt), 10: muc, 11: x["gia_tri"], 18: ho_so_dong(x, ho_so)}
        for c in range(1, 19):
            chep_kieu(ws.cell(mau, c), ws.cell(hang_cuoi, c))
        for c, val in v.items():
            ws.cell(hang_cuoi, c, val)
        for j, f in enumerate(chuoi_vao_cp(gt, y0, n)):
            ws.cell(hang_cuoi, 12 + j, f)
        ws.cell(hang_cuoi, 17, f"=K{hang_cuoi}-SUM(L{hang_cuoi}:{L_(11 + n)}{hang_cuoi})")
        them.append(hang_cuoi)
    if not them:
        raise SystemExit("Không có dòng nào vượt định mức trong kỳ: không bổ sung gì")
    # mở rộng vùng SUMIFS và bộ lọc
    cu = f"${cuoi_cu}"
    moi = f"${hang_cuoi}"
    pat = re.compile(rf"(\$[A-Z]\$\d+:\$[A-Z]){re.escape(cu)}\b")
    dem = 0
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("=") and cu in c.value:
                c.value = pat.sub(lambda m: m.group(1) + moi, c.value)
                dem += 1
    if ws.auto_filter.ref:
        ws.auto_filter.ref = re.sub(rf"(\d+)$", str(hang_cuoi), ws.auto_filter.ref) if str(cuoi_cu) in ws.auto_filter.ref else ws.auto_filter.ref
    return them, dem


def ho_so_dong(x, ho_so):
    return (f"{x['vat_tu']} xuất {x['xuat']:,.0f} {x.get('dvt', 'kg')}, định mức của công ty {x['dinh_muc']:,.0f}, vượt {x['vuot']:,.0f}. ".replace(",", ".") + f"Cần: {ho_so}")


def cau_thanh(wb, ds_vuot, ky, nhom, muc, tk, muc_do, ho_so):
    ws = wb["Boc_tach_Cau_thanh"]
    n = len(ky)
    h_xdcb = next(r for r in range(1, ws.max_row + 1) if str(ws.cell(r, 1).value or "").startswith("XDCB DỞ DANG"))
    r_tong_cu = max(r for r in range(1, ws.max_row + 1) if str(ws.cell(r, 1).value or "").startswith("TỔNG "))
    r0 = r_tong_cu + 2
    # tiêu đề cột: lấy từ dòng tiêu đề XDCB
    for c in range(1, 19):
        chep_kieu(ws.cell(h_xdcb, c), ws.cell(r0, c))
        ws.cell(r0, c, ws.cell(h_xdcb, c).value)
    ws.cell(r0, 1, "GIÁ VỐN HÀNG BÁN - VẬT TƯ XUẤT VƯỢT ĐỊNH MỨC (bổ sung)")
    r_nhom = r0 + 1
    h_mau = next(r for r in range(1, ws.max_row + 1) if str(ws.cell(r, 1).value or "").startswith(f"{muc_do}: "))
    for c in range(1, 19):
        chep_kieu(ws.cell(h_mau, c), ws.cell(r_nhom, c))
    ws.merge_cells(start_row=r_nhom, start_column=1, end_row=r_nhom, end_column=18)
    dong = [x for x in ds_vuot if x["gia_tri"] > 0 and x["nam"] in ky]
    ws.cell(r_nhom, 1, f"{muc_do}: {nhom} ({len(dong)} dòng). Cần: {ho_so}")
    r_mau = next(r for r in range(h_mau + 1, ws.max_row + 1) if ws.cell(r, 2).value)  # một dòng chi tiết làm mẫu kiểu
    r = r_nhom
    for x in dong:
        r += 1
        for c in range(1, 19):
            chep_kieu(ws.cell(r_mau, c), ws.cell(r, c))
        y0 = ky.index(x["nam"])
        ws.cell(r, 2, dt.datetime(x["nam"], 12, 31))
        ws.cell(r, 3, "Định mức")
        ws.cell(r, 6, "Vật tư xuất sản xuất")
        ws.cell(r, 7, f"{x['vat_tu']}: xuất {x['xuat']:,.0f} {x.get('dvt', 'kg')}, định mức {x['dinh_muc']:,.0f}, vượt {x['vuot']:,.0f}".replace(",", "."))
        ws.cell(r, 8, tk)
        ws.cell(r, 9 + y0, x["gia_tri"])
        for j, f in enumerate(chuoi_vao_cp(f"{L_(9 + y0)}{r}", y0, n)):
            ws.cell(r, 9 + n + j, f)
        ws.row_dimensions[r].outlineLevel = 1
    r_cong = r + 1
    r_tong = r + 2
    h_cong = next(rr for rr in range(1, ws.max_row + 1) if str(ws.cell(rr, 1).value or "").startswith("Cộng nhóm"))
    h_tong = r_tong_cu
    for rr, mau_r, ten, a, b in ((r_cong, h_cong, f"Cộng nhóm: {nhom}", r_nhom + 1, r), (r_tong, h_tong, f"TỔNG GIÁ VỐN HÀNG BÁN - VƯỢT ĐỊNH MỨC (cộng ba mức chỉ để đối chiếu)", r_nhom, r_cong)):
        for c in range(1, 19):
            chep_kieu(ws.cell(mau_r, c), ws.cell(rr, c))
        ws.cell(rr, 1, ten)
        ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=8)
        for j in range(2 * n):
            col = L_(9 + j)
            ws.cell(rr, 9 + j, f"=SUBTOTAL(9,{col}{a}:{col}{b})")
    # dòng tóm tắt ở dòng trống ngay trên "B. CHI TIẾT"
    r_tt = next(rr for rr in range(1, 40) if ws.cell(rr, 1).value == "B. CHI TIẾT") - 1
    mau_tt = r_tt - 1
    for c in range(1, 19):
        chep_kieu(ws.cell(mau_tt, c), ws.cell(r_tt, c))
    ws.cell(r_tt, 1, "   Vật tư xuất vượt định mức (Giá vốn hàng bán, bổ sung)")
    ws.cell(r_tt, 2, muc_do)
    ws.merge_cells(start_row=r_tt, start_column=2, end_row=r_tt, end_column=7)
    ws.cell(r_tt, 8, len(dong))
    for j in range(2 * n):
        ws.cell(r_tt, 9 + j, f"={L_(9 + j)}{r_cong}")
    return r_nhom + 1, r, r_cong, r_tong, r_tt


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cau_hinh")
    ap.add_argument("--file", required=True)
    ap.add_argument("--ver", required=True)
    a = ap.parse_args(argv)
    sys.path.insert(0, str(D.parents[1] / "giai-doan-2-phan-tich-du-lieu-co-quan-thue/scripts"))
    from kq2_chung import N  # noqa: E402
    h = N.HoSo(a.cau_hinh)
    h.kiem_dung_ho_so()
    j = json.loads(Path(a.file).read_text(encoding="utf-8-sig"))
    nhom, muc, tk, muc_do = j.get("nhom", "Vật tư xuất vượt định mức tiêu hao"), j.get("muc", "Giá vốn hàng bán"), j.get("tk", "621"), j.get("muc_do", "Cần giải trình")
    ho_so = j.get("ho_so_can", "bảng định mức, quyết toán vật tư từng lô, biên bản hao hụt, phế liệu thu hồi")
    ds = tinh(j["dong"])
    vao = h.tep_kq("kq3")
    ra = vao.with_name(re.sub(r"_v\d+$", "", vao.stem) + f"_{a.ver}.xlsx")
    if ra.exists():
        raise SystemExit(f"Đã có tệp: {ra.name}")
    wb = openpyxl.load_workbook(vao)
    ky = list(h.ky)
    them, dem = tndn(wb, ds, h.cfg, ky, nhom, muc, tk, muc_do, ho_so)
    r_dau, r_cuoi, r_cong, r_tong, r_tt = cau_thanh(wb, ds, ky, nhom, muc, tk, muc_do, ho_so)
    sheet_tinh(wb, h, h.cfg, ds)
    wb.save(ra)
    cfg = json.loads(h.path.read_text(encoding="utf-8-sig"))
    cfg["tep_ket_qua"]["kq3"] = ra.name
    h.path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    tong = sum(x["gia_tri"] for x in ds)
    print(f"{ra.name} | dòng bóc tách {them[0]}-{them[-1]} | sửa {dem} công thức SUMIFS | cấu thành {r_dau}-{r_cuoi}, tổng ở dòng {r_tong} | tóm tắt dòng {r_tt}")
    print(f"Tổng giá trị vượt định mức: {tong:,.0f}".replace(",", "."))


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
