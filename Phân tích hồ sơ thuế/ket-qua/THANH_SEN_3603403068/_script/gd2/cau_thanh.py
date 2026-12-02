"""Sheet cấu thành từng khoản của Boc_tach_TNDN: Mục chi phí > Mức > Nhóm > chứng từ, mặt hàng, người.

python cau_thanh.py data.pkl <KQ3_Ket_luan.xlsx> <KQ2.1.xlsx> <KQ2.2.xlsx>   (chạy SAU boc_tach.py)
"""
import collections
import pickle
import sys

import openpyxl
from openpyxl.styles import Alignment

import boc_tach as B

SHEET = "Boc_tach_Cau_thanh"
THU_TU_MUC = (B.GV, B.BH, B.QL, B.TC, B.CX, B.XD, B.B4)


def vat_tu_khong_kho(kq22):
    ws = openpyxl.load_workbook(kq22, read_only=True, data_only=True)["KQ2_NhapKho_HoaDon"]
    kho, ten, bat = collections.defaultdict(float), {}, False
    for r in ws.iter_rows(values_only=True):
        a = str(r[0] or "")
        if a.startswith("B. "):
            bat = True
        elif a.startswith("C. "):
            break
        elif bat and isinstance(r[0], (int, float)):
            k = (int(r[0]), str(r[2]))
            kho[k] += r[7]
            ten[k] = str(r[9] or "")
    return kho, ten


def nguoi_tncn(kq21):
    ws = openpyxl.load_workbook(kq21, read_only=True, data_only=True)["KQ2_TNCN_LD2"]
    out, bat = [], False
    for r in ws.iter_rows(values_only=True):
        if r and "Dấu hiệu" in r and "Bảo hiểm được trừ" in r:
            bat = True
        elif bat and isinstance(r[0], int):
            out.append(dict(ten=r[1], mst=str(r[2]), nam=int(r[4]), pl=r[5], tien=r[7], noi_khac=r[12]))
    return out


def mo_rong(d, ra, nguoi, ten_vt):
    """Thay dòng tổng (lương, lãi vay) bằng từng người, từng chứng từ; thêm ngày, mặt hàng cho dòng mua."""
    mua = collections.defaultdict(list)
    for x in d["mua"]:
        mua[(x["y"], x["so"])].append(x)
    nd, ngay = {}, {}
    for l in d["nkc"]:
        nd.setdefault((l["y"], l["so"]), l["nd"])
        ngay.setdefault((l["y"], l["so"]), l["ngay"])
    khong_khop = {"Nguyễn Bá Phong", "Dương Tấn Phát"}
    out, da_luong = [], set()
    for x in ra:
        k = (x["y"], x["ct"])
        if x["ct"] in ("05-1", "05-2"):
            nhom_key = (x["y"], x["ct"], x["nhom"], x["ten"])
            if nhom_key in da_luong:
                continue
            da_luong.add(nhom_key)
            tong = sum(r["gt"] for r in ra if (r["y"], r["ct"], r["nhom"], r["ten"]) == nhom_key)
            ty_622 = next(r["gt"] for r in ra if (r["y"], r["ct"], r["nhom"], r["ten"]) == nhom_key and r["tk"] == "622") / tong
            ds = [p for p in nguoi if p["nam"] == x["y"] and p["pl"] == x["ct"]]
            if x["ten"] in khong_khop:
                ds = [p for p in ds if p["ten"] == x["ten"]]
            elif x["ct"] == "05-2":
                ds = [p for p in ds if p["ten"] not in khong_khop]
            assert abs(sum(p["tien"] for p in ds) - tong) <= 2, (nhom_key, sum(p["tien"] for p in ds), tong)
            for p in ds:
                a = round(p["tien"] * ty_622)
                for tk, gia, mc, kieu in (("622", a, B.GV, "dd"), ("6421", p["tien"] - a, B.QL, "tt")):
                    out.append(dict(x, ten=p["ten"], mst=p["mst"], tk=tk, gt=gia, mc=mc, kieu=kieu, ngay=None, hd="",
                                    noidung=f"Thu nhập {x['ct']} {x['y']}: {p['tien']:,.0f}".replace(",", ".")
                                            + (", có thu nhập nơi khác" if p["noi_khac"] == "Có" else "") + f"; phần TK {tk}"))
            continue
        if x["ct"] == "Sổ cái 635":
            dung = {(r["y"], r["ct"]) for r in ra if r["tk"].startswith("635") and r["ct"] != "Sổ cái 635"}
            vs = [l for l in d["nkc"] if l["y"] == x["y"] and l["no"] and l["tk"].startswith("635") and (l["y"], l["so"]) not in dung]
            giam = [l for l in d["nkc"] if l["y"] == x["y"] and l["co"] and l["tk"].startswith("635") and not str(l["du"]).startswith("911")]
            vs += [dict(l, no=-l["co"], nd="Ghi giảm chi phí: " + l["nd"]) for l in giam]
            assert abs(sum(l["no"] for l in vs) - x["gt"]) <= 2, (x["y"], sum(l["no"] for l in vs), x["gt"])
            for l in vs:
                out.append(dict(x, ct=l["so"], ten="Ngân hàng (xem sổ phụ)", gt=round(l["no"]), ngay=l["ngay"], noidung=l["nd"]))
            continue
        hang = mua.get(k, [])
        if x["nhom"] == "Mua vật tư không qua kho" and ten_vt.get(k):
            noidung = ten_vt[k]
        elif hang:
            noidung = "; ".join(f"{h['ten']} ({h['gt']:,.0f})".replace(",", ".") for h in sorted(hang, key=lambda h: -h["gt"]))
        else:
            noidung = nd.get(k, x["ten"])
        out.append(dict(x, ngay=ngay.get(k), noidung=noidung))
    return out


def ghi(wb, ds):
    if SHEET in wb.sheetnames:
        del wb[SHEET]
    ws = wb.create_sheet(SHEET)
    for i, w in enumerate((44, 12, 13, 14, 13, 34, 62, 8, 16, 16, 16, 16), 1):
        ws.column_dimensions[B.L(i)].width = w
    B.gop(ws, 1, "CẤU THÀNH TỪNG KHOẢN CỦA BẢNG BÓC TÁCH: mục chi phí > mức > nhóm > chứng từ, mặt hàng, người", 12, dam=True, co=13, mau="1F4E78")
    B.gop(ws, 2, "Giá trị chưa thuế GTGT. Cột I, J: giá trị theo năm mua, hạch toán. Cột K, L: phần ước tính đã vào chi phí (theo tỷ lệ ô vàng ở sheet Boc_tach_TNDN). "
          "Dấu cộng, trừ bên lề trái để mở hoặc thu từng nhóm. Dự kiến để yêu cầu giải trình, không phải số truy thu.", 12, 30, nghieng=True)
    s = "Boc_tach_TNDN!"
    s24, s25, w24, w25 = s + "$B$6", s + "$C$6", s + "$B$7", s + "$C$7"
    he = {("152", 2024): (f"{s24}*{w24}", f"({s24}*(1-{w24})+(1-{s24}))*{w25}"), ("152", 2025): ("0", f"{s25}*{w25}"),
          ("dd", 2024): (w24, f"(1-{w24})*{w25}"), ("dd", 2025): ("0", w25), ("tt", 2024): ("1", "0"), ("tt", 2025): ("0", "1"),
          ("", 2024): ("0", "0"), ("", 2025): ("0", "0")}

    def tieu_de(r, ten):
        for c, t in enumerate((ten, "Ngày", "Chứng từ", "Số hóa đơn", "MST", "Đối tượng, người", "Nội dung, mặt hàng", "TK",
                               "Giá trị 2024", "Giá trị 2025", "Vào CP 2024", "Vào CP 2025"), 1):
            B.o(ws, r, c, t, True, "1F4E78", mau="FFFFFF", giua=True)

    # A. bảng tóm tắt: mục x nhóm
    r = 4
    B.gop(ws, r, "A. TÓM TẮT: mỗi mục chi phí gồm những nhóm nào", 12, dam=True)
    r += 1
    for c, t in ((1, "Mục / Nhóm cần đối chiếu"), (2, "Mức"), (8, "Số dòng"), (9, "Giá trị 2024"), (10, "Giá trị 2025"), (11, "Vào CP 2024"), (12, "Vào CP 2025")):
        B.o(ws, r, c, t, True, "1F4E78", mau="FFFFFF", giua=True)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
    r += 1
    khoa = sorted({(x["mc"], x["muc"], x["nhom"]) for x in ds}, key=lambda k: (THU_TU_MUC.index(k[0]), B.MUC.index(k[1]), k[2]))
    dong_tt = {}
    muc_truoc = None
    for k in khoa:
        if k[0] != muc_truoc:
            B.gop(ws, r, k[0], 12, dam=True, nen="D9E1F2")
            muc_truoc, r = k[0], r + 1
        B.o(ws, r, 1, "   " + k[2])
        B.o(ws, r, 2, k[1], nen=B.NEN[k[1]])
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
        dong_tt[k] = r
        r += 1

    # B. chi tiết phân cấp
    r += 1
    B.gop(ws, r, "B. CHI TIẾT CẤU THÀNH", 12, dam=True)
    r += 1
    for mc in THU_TU_MUC:
        cua_muc = [x for x in ds if x["mc"] == mc]
        if not cua_muc:
            continue
        r += 1
        tieu_de(r, mc.upper())
        r += 1
        d_muc = r
        for muc in B.MUC:
            for nhom in sorted({x["nhom"] for x in cua_muc if x["muc"] == muc}):
                nhom_ds = sorted((x for x in cua_muc if x["muc"] == muc and x["nhom"] == nhom), key=lambda x: (x["y"], str(x["ten"]), str(x["ct"])))
                B.gop(ws, r, f"{muc}: {nhom} ({len(nhom_ds)} dòng). {nhom_ds[0]['ghi'].split('. Tách ước tính')[0]}", 12, 28, dam=True, nen=B.NEN[muc])
                r += 1
                d0 = r
                for x in nhom_ds:
                    h24, h25 = he[(x["kieu"], x["y"])]
                    cot = "I" if x["y"] == 2024 else "J"
                    v = ["", x.get("ngay") or "", x["ct"], x["hd"][:40], x["mst"], x["ten"], x["noidung"][:600], x["tk"],
                         x["gt"] if x["y"] == 2024 else None, x["gt"] if x["y"] == 2025 else None,
                         f"=ROUND({cot}{r}*{h24},0)", f"=ROUND({cot}{r}*{h25},0)"]
                    for c, val in enumerate(v, 1):
                        B.o(ws, r, c, val, so=c >= 9, wrap=c in (4, 6, 7))
                    ws.row_dimensions[r].outlineLevel = 1
                    ws.row_dimensions[r].height = 15 * max(1, min(4, 1 + len(x["noidung"]) // 75)) + 2
                    r += 1
                B.o(ws, r, 1, f"Cộng nhóm: {nhom}", True)
                ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
                for c in "IJKL":
                    B.o(ws, r, " IJKL".index(c) + 8, f"=SUBTOTAL(9,{c}{d0}:{c}{r-1})", True, so=True)
                t = dong_tt[(mc, muc, nhom)]
                B.o(ws, t, 8, len(nhom_ds))
                for i, c in enumerate("IJKL"):
                    B.o(ws, t, 9 + i, f"={c}{r}", so=True)
                r += 1
        B.o(ws, r, 1, f"TỔNG {mc.upper()} (cộng cả ba mức chỉ để đối chiếu, không dùng làm số dự kiến loại)", True, "D9E1F2")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        for i, c in enumerate("IJKL"):
            B.o(ws, r, 9 + i, f"=SUBTOTAL(9,{c}{d_muc}:{c}{r-1})", True, "D9E1F2", so=True)
        r += 1
    for row in ws.iter_rows(min_row=3):
        for c in row:
            if c.column == 2 and hasattr(c.value, "year"):
                c.number_format = "dd/mm/yyyy"
    ws.sheet_properties.outlinePr.summaryBelow = True
    ws.freeze_panes = "A4"
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 8
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def main(pkl, kq3, kq21, kq22):
    d = pickle.load(open(pkl, "rb"))
    kho, ten_vt = vat_tu_khong_kho(kq22)
    ra, _ = B.dong_chi_tiet(d, kho)
    ds = mo_rong(d, ra, nguoi_tncn(kq21), ten_vt)
    assert abs(sum(x["gt"] for x in ds) - sum(x["gt"] for x in ra)) <= 20, (sum(x["gt"] for x in ds), sum(x["gt"] for x in ra))
    wb = openpyxl.load_workbook(kq3)
    assert "Boc_tach_TNDN" in wb.sheetnames
    ghi(wb, ds)
    wb.save(kq3)
    print("dong cau thanh", len(ds), "| tu", len(ra), "dong goc")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main(*sys.argv[1:5])
