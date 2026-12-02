"""Lệnh 2: dựng KQ2.2 v2 cho THANH_SEN từ IN02, IN04, IN08-IN11, IN13 và sổ nguồn. Sao mẫu rồi điền."""
import datetime as dt
import re
import shutil
from collections import defaultdict
from copy import copy
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Font
import build_books as m
import hd_match

OUT = m.b.OUT
TPL = m.b.MAU / "KQ2.2_Phan_tich_ho_so_cty.xlsx"
DST = OUT / "KQ2.2_Phan_tich_ho_so_cty_3603403068_2024-2025_v2.xlsx"
K11 = OUT / "KQ1.1_Kiem_ke_CQT_3603403068_2024-2025_v2.xlsx"
K12 = OUT / "KQ1.2_Kiem_ke_ho_so_NNT_3603403068_2024-2025_v2.xlsx"
BCTC_FILE = {2024: "11320260415655721", 2025: "01012025_31122025"}  # bản BCTC nộp sau cùng
YEARS = (2024, 2025)
FONT = Font(name="Times New Roman", size=11)
MONEY = "#,##0;-#,##0;0"


def load(path, sheet):
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True)[sheet]
    it = ws.iter_rows(min_row=2, values_only=True)
    head = next(it)
    return [dict(zip(head, r)) for r in it if any(v not in (None, "") for v in r)]


def bctc():
    out = {}
    for x in load(K11, "IN04_BCTC_TNDN"):
        y = int(x["Nam"]) if str(x["Nam"]).isdigit() else None
        if y in YEARS and BCTC_FILE[y] in str(x["File_nguon"]) and x["Bao_cao"] in ("CDKT", "KQKD"):
            out.setdefault((y, x["Bao_cao"], str(x["Ma_so"]).zfill(2)), float(x["So_nam_nay"] or 0))
    return out


def put(ws, ref, value, fmt=None):
    c = ws[ref]
    c.value = value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        c.number_format = fmt or MONEY
    elif isinstance(value, (dt.date, dt.datetime)):
        c.number_format = "dd/mm/yyyy"
    elif fmt:
        c.number_format = fmt
    f = copy(c.font)
    c.font = Font(name="Times New Roman", size=11, bold=f.bold, color=f.color)


def style_row(ws, src_row, dst_row, ncol):
    for col in range(1, ncol + 1):
        ws.cell(dst_row, col)._style = copy(ws.cell(src_row, col)._style)


def placeholders(wb):
    today = dt.date.today().strftime("%d/%m/%Y")
    mp = {"[MST]": m.b.MST, "[KY]": m.b.KY, "[NGAY]": today, "[NGÀY]": today,
          "[TÊN DOANH NGHIỆP]": m.b.TEN, "[TEN DOANH NGHIEP]": m.b.TEN}
    left = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and not c.value.startswith("="):
                    s = c.value
                    for k, v in mp.items():
                        s = s.replace(k, v)
                    s = re.sub(r"Phiên bản kết quả:\s*\[[^\]]*\]", "Phiên bản kết quả: v2", s)
                    c.value = s
                    if re.search(r"\[[A-ZÀ-Ỹ ]{2,}\]", s):
                        left.append((ws.title, c.coordinate, s[:80]))
    return left


# ---------- 511 / 632 ----------
def sheet_511(ws, bc):
    table, dt_total, gv_total = hd_match.build()
    # gộp doanh thu theo hợp đồng chuẩn: mã trên 511 là dạng rút gọn của mã ở bảng chi phí
    def strip(k):
        return k[2:] if k.startswith("HĐ") else k
    costs = {}
    for y in YEARS:
        costs.update(hd_match.cost_by_contract(y))
    rows = {}
    for r in table:
        k = hd_match.key(r["ma"])
        note, canon = "", k
        if k not in costs:
            cand = [c for c in costs if len(strip(k)) >= 10 and strip(c).startswith(strip(k))]
            if len(cand) == 1:
                canon, note = cand[0], f"Mã trên sổ 511 ({r['ma']}) là dạng rút gọn của mã ở bảng chi phí"
        g = rows.setdefault((r["nam"], canon), dict(nam=r["nam"], ma=costs.get(canon, (r["ma"],))[0], kh=r["kh"], dt=0.0, gv=0.0, note=[]))
        g["dt"] += r["dt"]
        g["gv"] += r["gv"]
        g["kh"] = g["kh"] or r["kh"]
        if note and note not in g["note"]:
            g["note"].append(note)
    for y in YEARS:  # phần giá vốn không theo hợp đồng
        other = gv_total[y] - sum(g["gv"] for g in rows.values() if g["nam"] == y)
        if round(other):
            rows[(y, "KHAC")] = dict(nam=y, ma="Giá vốn ghi thẳng TK 632", kh="", dt=0.0, gv=other,
                                     note=["Các bút toán 632 không gắn mã hợp đồng"])
    names = {}
    for y in YEARS:
        p = m.find_file(m.F21, y, "chi_tiet_ban_hang")
        data = m.rows_of(p)
        h = next(i for i, r in enumerate(data) if m.col_of(r, "Số chứng từ") is not None)
        ci, ni = m.col_of(data[h], "Mã hàng"), m.col_of(data[h], "Tên khách hàng")
        for r in data[h + 1:]:
            if r[ci] not in (None, ""):
                names.setdefault(hd_match.key(r[ci]), m.txt(r[ni]))
    ordered = sorted(rows.items(), key=lambda kv: (kv[0][0], kv[0][1] == "KHAC", str(kv[1]["ma"])))

    start = 20
    last = start + len(ordered) - 1
    put(ws, "A18", "II. BẢNG CHI TIẾT ĐỐI CHIẾU THEO HỢP ĐỒNG (thêm theo yêu cầu cán bộ; giá vốn = nghiệm thu lũy kế trong năm theo bảng tổng hợp chi phí)")
    ws["A18"].font = Font(name="Times New Roman", size=11, bold=True)
    heads = ["Năm", "Mã hợp đồng", "Khách hàng", "Doanh thu TK 511", "Giá vốn theo hợp đồng", "Lãi gộp",
             "Trạng thái ghép", "Lãi gộp ≤ 0 (Có | Không | Chưa đủ nguồn)", "Ghi chú dữ liệu"]
    for i, h in enumerate(heads, 1):
        c = ws.cell(19, i, h)
        c._style = copy(ws["A5"]._style)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    for i, ((y, canon), g) in enumerate(ordered):
        r = start + i
        kh = g["kh"] or names.get(canon, "")
        if g["dt"] and g["gv"]:
            status, low = "KHỚP_HĐ", "Có" if g["dt"] - g["gv"] <= 0 else "Không"
        elif g["dt"]:
            status, low = "KHÔNG_CÓ_632", "Chưa đủ nguồn"
        else:
            status, low = "KHÔNG_CÓ_511", "Chưa đủ nguồn"
        near = {  # cặp mã gần giống cùng năm, KHÔNG tự gộp
            (2024, "HD12"): "12/HĐKT/TS/2021", (2024, "12/HĐKT/TS/2021"): "HD12",
            (2025, "04/2025/HĐKT/DHNSD-TS"): "04/2025/KĐKT/DHNSD-TS", (2025, "04/2025/KĐKT/DHNSD-TS"): "04/2025/HĐKT/DHNSD-TS",
            (2025, "24/2024/DHNĐL-TS"): "24/2024/DHNGL-TS hoặc 24/2024/DHMDL-TS",
            (2025, "24/2024/DHNGL-TS"): "24/2024/DHNĐL-TS", (2025, "24/2024/DHMDL-TS"): "24/2024/DHNĐL-TS",
            (2025, "704/HĐKT/TS-IPL/2023"): "PL02 và PL04/704/HĐKT/TS-IPL/2023",
            (2025, "PL02/704/HĐKT/TS-IPL/2023"): "704/HĐKT/TS-IPL/2023", (2025, "PL04/704/HĐKT/TS-IPL/2023"): "704/HĐKT/TS-IPL/2023",
        }.get((y, g["ma"]))
        if near and status != "KHỚP_HĐ":
            g["note"].append(f"Mã gần giống: {near}. Cán bộ xác nhận có cùng hợp đồng không (chưa gộp)")
        vals = [y, g["ma"], kh, g["dt"] or None, g["gv"] or None,
                f'=IF(COUNT(D{r},E{r})<2,"",D{r}-E{r})', status, low, "; ".join(g["note"]) or None]
        for col, v in enumerate(vals, 1):
            put(ws, f"{'ABCDEFGHI'[col - 1]}{r}", v, "0" if col == 1 else None)

    # bảng tổng hợp theo năm
    put(ws, "B5", "Tổng cộng (kỳ kiểm tra)")
    put(ws, "C5", 2024, "0")
    put(ws, "D5", 2025, "0")
    ws["E5"].value = ws["F5"].value = None
    for r in range(6, 17):
        for col in "BCDEFG":
            ws[f"{col}{r}"].value = None
    rng = lambda c: f"${c}${start}:${c}${last}"
    for col, y in zip("CD", YEARS):
        put(ws, f"{col}6", dt_total[y])
        put(ws, f"{col}7", gv_total[y])
        put(ws, f"{col}8", f"={col}6-{col}7", MONEY)
        put(ws, f"{col}9", f'=IF({col}6=0,"",{col}8/{col}6)', "0.00%")
        put(ws, f"{col}13", f'=COUNTIFS({rng("A")},{col}$5,{rng("G")},"KHÔNG_CÓ_632")', "0")
        put(ws, f"{col}14", f'=COUNTIFS({rng("A")},{col}$5,{rng("G")},"KHÔNG_CÓ_511")', "0")
        put(ws, f"{col}15", f'=COUNTIFS({rng("A")},{col}$5,{rng("H")},"Có")', "0")
        put(ws, f"{col}16", f'=IF({col}6=0,"",SUMIFS({rng("D")},{rng("A")},{col}$5,{rng("H")},"Có")/{col}6)', "0.00%")
    for r in (6, 7, 8, 13, 14, 15):
        put(ws, f"B{r}", f"=SUM(C{r}:D{r})", MONEY if r < 13 else "0")
    put(ws, "B9", '=IF(B6=0,"",B8/B6)', "0.00%")
    put(ws, "A17", "Dòng 10-12 để trống: sổ 632 không ghi hóa đơn, ngày hay mặt hàng theo từng dòng doanh thu; chỉ ghép được theo hợp đồng (bảng II).")
    ws["A17"].font = Font(name="Times New Roman", size=10, italic=True)
    for col, w in zip("ABCDEFGHI", (36, 30, 40, 18, 18, 18, 20, 22, 48)):
        ws.column_dimensions[col].width = w
    return start, last, ordered


# ---------- kho ----------
def sheet_kho(ws, bc, so_cai):
    for i, y in enumerate(YEARS):
        items, tot = m.parse_ton_kho(m.find_file(m.F22, y, "ton_kho"), y)
        r = 7 + i
        put(ws, f"A{r}", y, "0")
        for col, v in zip("BCDEFGHI", tot):
            put(ws, f"{col}{r}", v, MONEY if col in "CEGI" else "#,##0.00")
        ck152 = so_cai[y]["152"]["ck"][0]
        put(ws, f"L{r}", f"Theo dòng tổng báo cáo tồn kho (số lượng cộng nhiều đơn vị tính). TK 152 cuối năm trên sổ cái: {ck152:,.0f}")
        ws[f"L{20 + i}"].value = "Sổ cái không có TK 155 thành phẩm"
        # làm tròn để sai số dấu phẩy động của số lượng không bật cờ chênh giả
        ws[f"J{r}"] = f'=IF(COUNT(B{r},D{r},F{r},H{r})<4,"",ROUND(B{r}+D{r}-F{r}-H{r},3))'
        r3 = 34 + i
        put(ws, f"C{r3}", 0)
        put(ws, f"E{r3}", bc[(y, "CDKT", "140")])
        put(ws, f"G{r3}", bc[(y, "KQKD", "10")])
        ck154 = so_cai[y]["154"]["ck"][0]
        put(ws, f"J{r3}", f"Không có TK 155 (ghi 0). Công thức mẫu không gồm TK 154 dở dang: {ck154:,.0f}. "
                          f"152+154 = {ck152 + ck154:,.0f}; chênh so BCTC [140] = {ck152 + ck154 - bc[(y, 'CDKT', '140')]:,.0f}")
    ws.column_dimensions["L"].width = 60
    ws.column_dimensions["J"].width = 60


# ---------- giá thành ----------
def sheet_gia_thanh(ws, bc, so_cai):
    for i, y in enumerate(YEARS):
        s = so_cai[y]
        r = 7 + i
        put(ws, f"A{r}", y, "0")
        put(ws, f"C{r}", s["621"]["cs"][0])
        put(ws, f"E{r}", s["622"]["cs"][0])
        put(ws, f"G{r}", 0)
        put(ws, f"H{r}", s["154"]["cs"][0])
        put(ws, f"K{r}", "621, 622 và 154 lấy phát sinh Nợ sổ cái; sổ cái không có TK 627 (ghi 0); không có số lượng sản phẩm")
        r2 = 21 + i
        put(ws, f"B{r2}", s["632"]["cs"][0])
        put(ws, f"C{r2}", bc[(y, "KQKD", "11")])
        put(ws, f"E{r2}", bc[(y, "KQKD", "10")])
        put(ws, f"F{r2}", bc[(y, "KQKD", "20")])
        note = "Cột B lấy phát sinh Nợ TK 632 sổ cái (không có sổ XNT thành phẩm). BCTC lấy mã 11, 10, 20."
        if y == 2024:
            note += " BCTC 2024 nộp 2 lần; dùng bản nộp sau (11320260415655721)."
        put(ws, f"J{r2}", note)
    ws.column_dimensions["K"].width = 60
    ws.column_dimensions["J"].width = 60


# ---------- công nợ, ngân hàng, tiền mặt ----------
def sheet_cong_no(ws, bc, so_cai):
    for i, y in enumerate(YEARS):
        s = so_cai[y]
        r = 8 + i
        put(ws, f"A{r}", y, "0")
        d131, d331 = s["131"], s["331"]
        put(ws, f"B{r}", d131["dk"][0] - d131["dk"][1])
        put(ws, f"C{r}", d131["cs"][0])
        put(ws, f"D{r}", d131["cs"][1])
        put(ws, f"F{r}", d331["dk"][1] - d331["dk"][0])
        put(ws, f"G{r}", d331["cs"][1])
        put(ws, f"H{r}", d331["cs"][0])
        put(ws, f"K{r}", bc[(y, "KQKD", "10")])
    put(ws, "A18", "Số dư 131 và 331 ghi số thuần theo sổ cái: âm ở cột TK 131 là dư Có, âm ở cột TK 331 là dư Nợ.")
    ws["A18"].font = Font(name="Times New Roman", size=10, italic=True)

    in11 = load(K12, "IN11_Sao_ke_NH")
    banks = sorted({(str(x["Ngan_hang"]), str(x["So_TK"])) for x in in11})
    for i, (nh, stk) in enumerate(banks):
        r = 21 + i
        for col, v in zip("ABCDEFGH", (i + 1, nh, stk, "Tiền gửi thanh toán (theo sổ 112)", "2024-2025",
                                       "Sổ tiền gửi kế toán (xls)", "Chưa nạp", "Chưa có sao kê ngân hàng")):
            put(ws, f"{col}{r}", v, "0" if col == "A" else "@" if col == "C" else None)

    # 3a: phiếu chi đạt ngưỡng, bỏ phiếu chỉ nộp tiền vào ngân hàng
    p10, p11, p12 = ws["B31"].value, ws["D31"].value, ws["F31"].value
    groups = defaultdict(lambda: dict(tk=[], amt=0.0, dg="", dt="", nhom=[]))
    for x in load(K12, "IN10_Chi_tien_mat"):
        g = groups[(x["Ngay_CT"], x["So_phieu_chi"])]
        tk = str(x["TK_doi_ung"])
        if tk not in g["tk"]:
            g["tk"].append(tk)
        if x["Nhom_nghiep_vu"] not in g["nhom"]:
            g["nhom"].append(x["Nhom_nghiep_vu"])
        g["amt"] += float(x["So_tien"])
        g["dg"] = g["dg"] or x["Dien_giai"]
        g["dt"] = g["dt"] or (x["Ten_doi_tuong"] or "")
    cash = [(k, g) for k, g in groups.items()
            if g["amt"] >= (p11 if k[0] >= p12 else p10) and not all(t.startswith("112") for t in g["tk"])]
    cash.sort(key=lambda kv: (kv[0][0], str(kv[0][1])))

    # 3b: từ 2 hóa đơn mua vào trở lên cùng ngày, cùng NCC, tổng thanh toán đạt ngưỡng
    cl = defaultdict(list)
    for x in load(K12, "IN02_BangKe"):
        if x["Chieu"] == "MUA":
            cl[(x["Ngay_HD"], str(x["MST_chuan"]))].append(x)
    clusters = [(k, v) for k, v in cl.items()
                if len(v) >= 2 and sum(i["Tong_tien"] for i in v) >= (p11 if k[0] >= p12 else p10)]
    clusters.sort(key=lambda kv: (kv[0][0], kv[0][1]))

    extra = max(0, len(cash) - 15)
    if extra:
        ws.move_range("A50:L66", rows=extra, translate=True)
        for r in range(49, 34 + len(cash)):
            style_row(ws, 34, r, 12)
        ws.row_dimensions[50].height = None
    last_a = 34 + max(len(cash), 15) - 1
    for i, ((day, so), g) in enumerate(cash):
        r = 34 + i
        vals = [so or "(không số)", day, ", ".join(g["tk"]), g["amt"], g["dg"], g["dt"], "; ".join(g["nhom"])]
        for col, v in zip("ABCDEFG", vals):
            put(ws, f"{col}{r}", v)
        put(ws, f"I{r}", None)
        put(ws, f"J{r}", "Không")
        put(ws, f"L{r}", "Chi bằng tiền mặt theo sổ quỹ; gộp các dòng cùng phiếu chi")
        ws[f"H{r}"] = f'=IF(B{r}="","",IF(B{r}>=$F$31,$D$31,$B$31))'
        ws[f"H{r}"].number_format = MONEY
        ws[f"K{r}"] = (f'=IF(COUNTA(A{r}:G{r})=0,"",IF(OR(D{r}="",H{r}=""),"Chưa đủ nguồn",'
                       f'IF(D{r}>=H{r},"Vượt ngưỡng","Không vượt")))')

    head_b = 51 + extra
    first_b = 52 + extra
    n_b = max(len(clusters), 15)
    last_b = first_b + n_b - 1
    for r in range(first_b + 15, last_b + 1):
        style_row(ws, first_b, r, 12)
    for i, ((day, mst), inv) in enumerate(clusters):
        r = first_b + i
        vals = [i + 1, day, mst, inv[0]["Ten_DoiTac"], len(inv),
                sum(x["GT_chua_thue"] for x in inv), sum(x["Thue_GTGT"] for x in inv)]
        for col, v in zip("ABCDEFG", vals):
            put(ws, f"{col}{r}", v, "0" if col in "AE" else "@" if col == "C" else None)
        ws[f"H{r}"] = f'=IF(COUNT(F{r},G{r})<2,"",F{r}+G{r})'
        ws[f"H{r}"].number_format = MONEY
        put(ws, f"I{r}", "Chưa đối chiếu")
        ws[f"J{r}"] = (f'=IF(COUNTA(A{r}:G{r})=0,"",IF(OR(B{r}="",H{r}=""),"Chưa đủ nguồn",'
                       f'IF(H{r}>=IF(B{r}>=$F$31,$D$31,$B$31),"Vượt ngưỡng","Không vượt")))')
        put(ws, f"K{r}", "Gộp từ bảng kê mua vào; chưa đối chiếu chứng từ thanh toán")
    return dict(cash=len(cash), clusters=len(clusters), last_a=last_a, first_b=first_b, last_b=last_b, head_b=head_b)


def main():
    bc = bctc()
    so_cai = {y: m.parse_so_cai(m.find_file(m.F21, y, "s03b"), y) for y in YEARS}
    shutil.copy2(TPL, DST)
    wb = openpyxl.load_workbook(DST)
    start, last, ordered = sheet_511(wb["KQ2_511_632"], bc)
    sheet_kho(wb["KQ2_Kho_Gia_thanh"], bc, so_cai)
    sheet_gia_thanh(wb["KQ2_Gia_thanh_va_Dinh_muc"], bc, so_cai)
    info = sheet_cong_no(wb["KQ2_Cong_no_Tien_mat"], bc, so_cai)
    th = wb["KQ2_Tong_hop_co"]
    swaps = [
        ("KQ2_511_632!$G$5:$G$204", f"KQ2_511_632!$G${start}:$G${last}"),
        ("KQ2_511_632!$H$5:$H$204", f"KQ2_511_632!$H${start}:$H${last}"),
        ("KQ2_Cong_no_Tien_mat!$K$34:$K$48", f"KQ2_Cong_no_Tien_mat!$K$34:$K${info['last_a']}"),
        ("KQ2_Cong_no_Tien_mat!$J$52:$J$66", f"KQ2_Cong_no_Tien_mat!$J${info['first_b']}:$J${info['last_b']}"),
    ]
    changed = 0
    for row in th.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                s = c.value
                for a, z in swaps:
                    s = s.replace(a, z)
                changed += s != c.value
                c.value = s
    left = placeholders(wb)
    wb.save(DST)
    print("ghi:", DST.name)
    print("511/632 dòng chi tiết:", len(ordered), "| phiếu chi:", info["cash"], "| cụm HĐ:", info["clusters"],
          "| công thức tổng hợp đã đổi vùng:", changed, "| placeholder sót:", left[:5])


if __name__ == "__main__":
    main()
