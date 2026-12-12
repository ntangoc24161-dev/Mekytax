"""Rà hàng tồn kho lâu chưa xuất bán theo báo cáo nhập xuất tồn từng năm (bố cục "Mã vt"), đọc theo cau_hinh_ho_so.json.

    python ton_kho_lau.py <cau_hinh_ho_so.json> [--ghi]

Chỉ đọc nguồn. --ghi: lập Excel trong thư mục kết quả, không ghi đè.
"""
import argparse
import datetime as dt
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "phan-tich-ho-so-thue" / "scripts" / "bo_dung"))
import nguon as N  # noqa: E402

tv = N.tv


def doc(p):
    """{mã: dict(ten, dvt, dk, dkt, nh, nht, x, xt, ck, ckt)}; kiểm cộng với dòng tổng của chính tệp."""
    rows = tv.cac_sheet(p)[0][1]
    h = next((i for i, r in enumerate(rows[:30]) if r and tv.chuan(r[0]) == "mã vt"), None)
    if h is None:  # mẫu có cột kho đứng trước mã hàng: bỏ cột kho, một mã ở nhiều kho thì cộng lại
        h = next((i for i, r in enumerate(rows[:30]) if r and len(r) > 1 and tv.chuan(r[1]) == "mã hàng"), None)
        if h is None:
            raise ValueError(f"{p.name}: chưa đọc được bố cục này (cần cột 'Mã vt' hoặc 'Mã hàng')")
        gop = {}
        for r in rows[h + 2:]:
            if tv.chuan(r[0]).startswith("tổng cộng"):
                gop["\0"] = ["Tổng cộng", "", ""] + list(r[4:12])
            elif tv.chu(r[1]):
                g = gop.setdefault(tv.chu(r[1]), [tv.chu(r[1]), r[2], r[3]] + [0.0] * 8)
                g[3:] = [a + tv.so_tien(b) for a, b in zip(g[3:], r[4:12])]
        rows = [[c for c in rows[h]][1:], list(rows[h + 1])[1:]] + list(gop.values())
        h = 0
    H = rows[h]
    dau = [tv.cot(H, k) for k in ("Đầu kỳ", "Nhập", "Xuất", "Cuối kỳ")]
    ra, tong = {}, None
    for r in rows[h + 2:]:
        ma = tv.chu(r[0])
        if not ma:
            continue
        so = [tv.so_tien(r[s + k]) if s + k < len(r) else 0.0 for s in dau for k in (0, 1)]
        if tv.chuan(ma).startswith("tổng cộng"):
            tong = so
        elif len(ma) <= 3 and tv.chuan(r[1]) == "hàng hóa":
            tong = tong or so
        else:
            if ma in ra:
                raise ValueError(f"{p.name}: mã {ma} lặp")
            ra[ma] = dict(ten=tv.chu(r[1]), dvt=tv.chu(r[2]), **dict(zip(("dk", "dkt", "nh", "nht", "x", "xt", "ck", "ckt"), so)))
    if not ra or tong is None:
        raise ValueError(f"{p.name}: không đọc được mặt hàng hoặc dòng tổng")
    for i, k in ((1, "dkt"), (3, "nht"), (5, "xt"), (7, "ckt")):
        if abs(sum(v[k] for v in ra.values()) - tong[i]) > 5:
            raise ValueError(f"{p.name}: cộng mặt hàng khác dòng tổng ở cột {k}")
    return ra


def phan_tich(h):
    nam = {}
    for y in h.ky:
        nam[y] = doc(h.tep("ton_kho", y, bat_buoc=True))
    dau, cuoi = h.ky[0], h.ky[-1]
    ma_all = sorted({m for v in nam.values() for m in v})
    ds = []
    for m in ma_all:
        v = {y: nam[y].get(m) for y in h.ky}
        info = next(x for x in v.values() if x)
        g = lambda y, k: v[y][k] if v[y] else 0.0
        ck, ckt = g(cuoi, "ck"), g(cuoi, "ckt")
        ton_dau, xuat, nhap = g(dau, "dk"), sum(g(y, "x") for y in h.ky), sum(g(y, "nh") for y in h.ky)
        con = round(ck, 3) > 0 or round(ckt) != 0
        if not con:
            nhom = None
        elif ck <= 0.0005:
            nhom = "E. Hết số lượng nhưng còn giá trị"
        elif round(ckt) == 0:
            nhom = "F. Còn số lượng nhưng giá trị bằng 0"
        elif xuat <= 0.0005 and ton_dau > 0:
            nhom = "A. Tồn từ trước kỳ, cả kỳ không xuất"
        elif g(cuoi, "x") <= 0.0005 and g(cuoi, "dk") > 0:
            nhom = "B. Không xuất trong năm cuối"
        elif ton_dau - xuat > 0.0005:
            nhom = "C. Xuất cả kỳ chưa hết tồn đầu kỳ"
        elif g(cuoi, "x") and ck / g(cuoi, "x") >= 1:
            nhom = "D. Tồn cuối bằng từ một năm xuất trở lên"
        else:
            nhom = None
        ds.append(dict(ma=m, ten=info["ten"], dvt=info["dvt"], nam=v, ck=ck, ckt=ckt, ton_dau=ton_dau, nhap=nhap, xuat=xuat, nhom=nhom,
                       con_cu=max(ton_dau - xuat, 0)))
    lien = []
    for a, b in zip(h.ky, h.ky[1:]):
        for m in ma_all:
            x, z = nam[a].get(m), nam[b].get(m)
            sl = (z["dk"] if z else 0) - (x["ck"] if x else 0)
            tien = (z["dkt"] if z else 0) - (x["ckt"] if x else 0)
            if abs(sl) > 0.0005 or abs(tien) > 1:
                lien.append((a, b, m, (x or z)["ten"], x["ck"] if x else 0, z["dk"] if z else 0, x["ckt"] if x else 0, z["dkt"] if z else 0))
    am = [(y, m, v["ten"], v["ck"], v["ckt"]) for y in h.ky for m, v in nam[y].items() if v["ck"] < -0.0005 or v["ckt"] < -1]
    return dict(ds=ds, lien=lien, am=am, tong_ck=sum(x["ckt"] for x in ds))


def them_sheet(wb, h, kq, sau=None):
    """Sheet danh sách hàng tồn kho cần kiểm tra trong một tệp KQ2.2 đang mở. Công thức chỉ dùng cho dòng cộng."""
    ten = "KQ2_Kiem_tra_ton_kho"
    if ten in wb.sheetnames:
        del wb[ten]
    ws = wb.create_sheet(ten, wb.sheetnames.index(sau) + 1 if sau in wb.sheetnames else len(wb.sheetnames))
    ky = f"{h.ky[0]}-{h.ky[-1]}"
    canh = Side(style="thin", color="BFBFBF")
    ke = Border(left=canh, right=canh, top=canh, bottom=canh)

    def o(r, c, v, dam=False, dang=None, nen=None, co=11, nghieng=False, khung=True):
        x = ws.cell(r, c, v)
        x.font = Font(name="Times New Roman", size=co, bold=dam, italic=nghieng)
        if khung:
            x.border = ke
        if nen:
            x.fill = PatternFill("solid", fgColor=nen)
            x.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        if dang:
            x.number_format = dang
        return x

    o(1, 1, "KQ2_Kiem_tra_ton_kho: DANH SÁCH HÀNG TỒN KHO LÂU CHƯA XUẤT BÁN", True, co=12, khung=False)
    o(2, 1, f"MST: {h.mst} | Kỳ: {ky} | Nguồn: tổng hợp nhập xuất tồn công ty cung cấp. Tuổi tồn suy từ số lượng, chưa kiểm kê thực tế.", co=10, nghieng=True, khung=False)
    o(4, 1, "A. Tổng hợp theo nhóm", True, khung=False)
    for i, t in enumerate(("Nhóm", None, None, "Số mặt hàng", "Giá trị tồn cuối", "Tỷ trọng"), 1):
        o(5, i, t, True, nen="D9E1F2")
    ds = sorted((x for x in kq["ds"] if x["nhom"]), key=lambda x: (x["nhom"], -x["ckt"]))
    nhoms = sorted({x["nhom"] for x in ds})
    cot = ["STT", "Nhóm", "Mã hàng", "Tên hàng", "ĐVT", f"SL tồn đầu {h.ky[0]}"]
    for y in h.ky:
        cot += [f"SL nhập {y}", f"SL xuất {y}"]
    cot += [f"SL tồn cuối {h.ky[-1]}", f"Giá trị tồn cuối {h.ky[-1]}", "Đơn giá tồn", "SL kiểm kê thực tế", "Chênh lệch kiểm kê", "Giải trình của NNT"]
    c_sl, c_gt = 7 + 2 * len(h.ky), 8 + 2 * len(h.ky)
    r_cot = 5 + len(nhoms) + 4
    dau, cuoi = r_cot + 1, r_cot + max(len(ds), 1)
    L = get_column_letter
    for i, n in enumerate(nhoms):
        r = 6 + i
        o(r, 1, n)
        o(r, 4, f'=COUNTIF($B${dau}:$B${cuoi},A{r})', dang="0")
        o(r, 5, f'=SUMIF($B${dau}:$B${cuoi},A{r},${L(c_gt)}${dau}:${L(c_gt)}${cuoi})', dang="#,##0")
        o(r, 6, f'=E{r}/$E${7 + len(nhoms)}', dang="0.00%")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    r = 6 + len(nhoms)
    o(r, 1, "Cộng các nhóm cần kiểm tra", True)
    o(r, 4, f"=SUM(D6:D{r - 1})" if nhoms else 0, True, "0")
    o(r, 5, f"=SUM(E6:E{r - 1})" if nhoms else 0, True, "#,##0")
    o(r, 6, f"=E{r}/$E${r + 1}", True, "0.00%")
    o(r + 1, 1, f"Tổng tồn kho cuối {h.ky[-1]}", True)
    o(r + 1, 5, round(kq["tong_ck"]), True, "#,##0")
    o(r_cot - 1, 1, "B. Danh sách mặt hàng cần kiểm tra", True, khung=False)
    for i, t in enumerate(cot, 1):
        o(r_cot, i, t, True, nen="D9E1F2")
    for i, x in enumerate(ds):
        r = dau + i
        v = [i + 1, x["nhom"], x["ma"], x["ten"], x["dvt"], x["ton_dau"]]
        for y in h.ky:
            v += [x["nam"][y]["nh"] if x["nam"][y] else 0, x["nam"][y]["x"] if x["nam"][y] else 0]
        v += [x["ck"], round(x["ckt"])]
        for c, gia in enumerate(v, 1):
            o(r, c, gia, dang="0" if c == 1 else "@" if c == 3 else "#,##0.00" if 6 <= c <= c_sl else "#,##0" if c == c_gt else None)
        o(r, c_gt + 1, f'=IF(N({L(c_sl)}{r})<=0,"",{L(c_gt)}{r}/{L(c_sl)}{r})', dang="#,##0")
        o(r, c_gt + 2, None, dang="#,##0.00")
        o(r, c_gt + 3, f'=IF({L(c_gt + 2)}{r}="","",{L(c_gt + 2)}{r}-{L(c_sl)}{r})', dang="#,##0.00")
        o(r, c_gt + 4, None)
    if not ds:
        o(dau, 1, "Không có mặt hàng cần kiểm tra")
    o(cuoi + 1, 1, "Tổng cộng", True)
    o(cuoi + 1, c_gt, f"=SUBTOTAL(9,{L(c_gt)}{dau}:{L(c_gt)}{cuoi})", True, "#,##0")
    r = cuoi + 3
    o(r, 1, "C. Số dư không liên tục giữa hai năm và tồn kho âm", True, khung=False)
    for i, t in enumerate(("Nội dung", "Năm", "Mã hàng", "Tên hàng", None, "SL năm trước", "SL năm sau", "Giá trị năm trước", "Giá trị năm sau"), 1):
        o(r + 1, i, t, True, nen="D9E1F2")
    r += 2
    for a, b, m, t, sl0, sl1, g0, g1 in kq["lien"]:
        for c, v in ((1, "Cuối năm trước khác đầu năm sau"), (2, f"{a}/{b}"), (3, m), (4, t), (6, sl0), (7, sl1), (8, g0), (9, g1)):
            o(r, c, v, dang="#,##0.00" if c in (6, 7) else "#,##0" if c > 7 else None)
        r += 1
    for y, m, t, sl, gt in kq["am"]:
        for c, v in ((1, "Tồn cuối năm âm"), (2, str(y)), (3, m), (4, t), (6, sl), (8, gt)):
            o(r, c, v, dang="#,##0.00" if c == 6 else "#,##0" if c == 8 else None)
        r += 1
    if not (kq["lien"] or kq["am"]):
        o(r, 1, "Không phát hiện")
    for i, w in enumerate([6, 36, 12, 40, 18, 14] + [14, 14] * len(h.ky) + [15, 18, 14, 16, 16, 34], 1):
        ws.column_dimensions[L(i)].width = w
    ws.freeze_panes = ws.cell(6, 1)
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 8
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def ghi(h, kq):
    ky = f"{h.ky[0]}-{h.ky[-1]}"
    dich = h.kq / f"Danh_gia_ton_kho_lau_{h.mst}_{ky}.xlsx"
    if dich.exists():
        raise SystemExit(f"Đã có {dich.name}")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Ton_kho_lau"
    dam = Font(name="Times New Roman", size=11, bold=True)

    def dong(vals, kieu=None, nen=False):
        ws.append(list(vals))
        for i, c in enumerate(ws[ws.max_row]):
            c.font = dam if nen else Font(name="Times New Roman", size=11)
            if nen:
                c.fill = PatternFill("solid", fgColor="D9E1F2")
                c.alignment = Alignment(wrap_text=True, vertical="center")
            elif isinstance(c.value, float):
                c.number_format = "#,##0.00" if kieu and i in kieu else "#,##0"
            elif isinstance(c.value, str) and c.value.startswith("="):
                c.number_format = "#,##0"

    def chu(t, d=True):
        ws.append([t])
        ws.cell(ws.max_row, 1).font = dam if d else Font(name="Times New Roman", size=10, italic=True)

    chu(f"RÀ SOÁT HÀNG TỒN KHO LÂU CHƯA XUẤT BÁN - {h.ten} - MST {h.mst} - kỳ {ky}")
    chu(f"Nguồn: tổng hợp nhập xuất tồn công ty cung cấp. Không có ngày nhập từng lô và số liệu trước {h.ky[0]}: tuổi tồn là suy từ số lượng, cần kiểm kê thực tế.", False)
    chu("A. Tổng hợp theo nhóm (tại ngày cuối kỳ)")
    dong(("Nhóm", "Số mặt hàng", "Giá trị tồn cuối", "Tỷ trọng"), nen=True)
    nhoms = sorted({x["nhom"] for x in kq["ds"] if x["nhom"]})
    for n in nhoms:
        ds = [x for x in kq["ds"] if x["nhom"] == n]
        dong((n, len(ds), float(round(sum(x["ckt"] for x in ds)))))
        ws.cell(ws.max_row, 4, sum(x["ckt"] for x in ds) / kq["tong_ck"] if kq["tong_ck"] else 0).number_format = "0.00%"
    if not nhoms:
        chu("Không có mặt hàng nào thuộc các nhóm cần xem.", False)
    dong(("Tổng tồn kho cuối kỳ", None, float(round(kq["tong_ck"]))))
    chu("B. Chi tiết mặt hàng cần xem")
    cot = ["Nhóm", "Mã", "Tên hàng", "ĐVT", f"SL tồn đầu {h.ky[0]}"]
    for y in h.ky:
        cot += [f"SL nhập {y}", f"SL xuất {y}"]
    cot += [f"SL tồn cuối {h.ky[-1]}", f"Giá trị tồn cuối {h.ky[-1]}", "Đơn giá tồn", "Giải trình của NNT"]
    dong(cot, nen=True)
    so_luong = set(range(4, 5 + 2 * len(h.ky) + 1))
    for x in sorted((x for x in kq["ds"] if x["nhom"]), key=lambda x: (x["nhom"], -x["ckt"])):
        v = [x["nhom"], x["ma"], x["ten"], x["dvt"], float(x["ton_dau"])]
        for y in h.ky:
            v += [float(x["nam"][y]["nh"]) if x["nam"][y] else 0.0, float(x["nam"][y]["x"]) if x["nam"][y] else 0.0]
        v += [float(x["ck"]), float(x["ckt"]), float(x["ckt"] / x["ck"]) if x["ck"] > 0.0005 else None]
        dong(v, so_luong)
    chu("C. Số dư không liên tục giữa hai năm (cuối năm trước khác đầu năm sau)")
    dong(("Năm trước", "Năm sau", "Mã", "Tên hàng", "SL cuối năm trước", "SL đầu năm sau", "Giá trị cuối năm trước", "Giá trị đầu năm sau"), nen=True)
    for r in kq["lien"]:
        dong([r[0], r[1], r[2], r[3]] + [float(v) for v in r[4:]], {4, 5})
        ws.cell(ws.max_row, 1).number_format = ws.cell(ws.max_row, 2).number_format = "0"
    if not kq["lien"]:
        chu("Không phát hiện.", False)
    chu("D. Tồn kho âm cuối năm")
    dong(("Năm", "Mã", "Tên hàng", "Số lượng", "Giá trị"), nen=True)
    for r in kq["am"]:
        dong([str(r[0]), r[1], r[2], float(r[3]), float(r[4])], {3})
    if not kq["am"]:
        chu("Không phát hiện.", False)
    chu("E. Nội dung cần kiểm tra")
    for t in ("Kiểm kê thực tế các mặt hàng nhóm A, B, C; đối chiếu quy cách, nơi để, tình trạng hàng.",
              "Hỏi hàng không xuất: còn thật hay đã bán không lập hóa đơn, đã hư hỏng, đã dùng nội bộ.",
              "Hóa đơn, phiếu nhập của lô hàng cũ; biên bản kiểm kê cuối năm; hồ sơ trích lập dự phòng nếu có.",
              "Số lượng tính theo đơn vị của từng mã; không cộng chung số lượng khác đơn vị."):
        chu("- " + t, False)
    for col, w in zip("ABCDEFGHIJKLM", (40, 14, 42, 16, 18, 16, 16, 18, 16, 18, 20, 16, 30)):
        ws.column_dimensions[col].width = w
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 9
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(dich)
    return dich


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cau_hinh")
    ap.add_argument("--ghi", action="store_true")
    a = ap.parse_args(argv)
    h = N.HoSo(a.cau_hinh)
    co = [y for y in h.ky if h.tep("ton_kho", y)]  # năm chưa có tổng hợp tồn kho thì bỏ, báo rõ
    if not co:
        raise SystemExit("Không có tổng hợp nhập xuất tồn năm nào")
    if co != list(h.ky):
        print("Thiếu tổng hợp tồn kho các năm:", [y for y in h.ky if y not in co])
        h.ky = co
    h.kiem_dung_ho_so()
    kq = phan_tich(h)
    ds = kq["ds"]
    print("mặt hàng", len(ds), "| còn tồn", sum(1 for x in ds if x["ck"] > 0.0005 or round(x["ckt"])), "| tồn cuối", f"{kq['tong_ck']:,.0f}")
    for n in sorted({x["nhom"] for x in ds if x["nhom"]}):
        g = [x for x in ds if x["nhom"] == n]
        print(n, len(g), f"{sum(x['ckt'] for x in g):,.0f}")
        for x in sorted(g, key=lambda x: -x["ckt"])[:8]:
            xs = " ".join(f"{y}: nhập {x['nam'][y]['nh']:,.2f} xuất {x['nam'][y]['x']:,.2f}" for y in h.ky if x["nam"][y])
            print(f"    {x['ma']} | {x['ten'][:40]} | {x['dvt']} | đầu {x['ton_dau']:,.2f} | {xs} | cuối {x['ck']:,.2f} = {x['ckt']:,.0f}")
    print("không liên tục:", len(kq["lien"]), [(r[2], r[3][:25], f"{r[6]:,.0f}", f"{r[7]:,.0f}", f"{r[4]:,.2f}", f"{r[5]:,.2f}") for r in kq["lien"][:10]])
    print("tồn âm:", [(r[0], r[1], r[2][:30], f"{r[3]:,.2f}", f"{r[4]:,.0f}") for r in kq["am"]])
    if a.ghi:
        print("tệp:", ghi(h, kq))


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
