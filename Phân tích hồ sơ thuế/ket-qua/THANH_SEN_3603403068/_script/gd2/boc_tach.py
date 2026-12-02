"""Sheet bóc tách nội dung cần đối chiếu và chi phí dự kiến không được trừ (Thành Sen), thêm vào KQ3_Ket_luan.

python boc_tach.py data.pkl <KQ3_Ket_luan.xlsx> <KQ2.2.xlsx>      (data.pkl do lay.py trích)
"""
import collections
import datetime as dt
import pickle
import re
import sys

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

SHEET = "Boc_tach_TNDN"
YEARS = (2024, 2025)
CAO, GT, CHO = "Khả năng cao", "Cần giải trình", "Chờ dữ liệu"
MUC = (CAO, GT, CHO)
GV, BH, QL, TC, CX, XD, B4, DT1, DT2 = ("Giá vốn hàng bán", "Chi phí bán hàng", "Chi phí quản lý doanh nghiệp", "Chi phí tài chính",
                                      "Chưa tách được mục", "XDCB dở dang (chưa vào chi phí)", "Chi phí khác 811 (công ty đã loại ở B4)",
                                      "Doanh thu có thể chưa ghi nhận", "Hợp đồng bán dưới giá vốn")
CHI_PHI = (GV, BH, QL, TC, CX)


def so_ngay(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return v.date() if isinstance(v, dt.datetime) else v
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", str(v))
    return dt.date(int(m[3]), int(m[2]), int(m[1])) if m else None


def muc_tk(tk):
    """(mục, kiểu) theo tài khoản ghi Nợ. kiểu: '152' qua kho, 'dd' qua dở dang, 'tt' thẳng chi phí, '' không vào chi phí."""
    if tk.startswith("152") or tk.startswith("153"):
        return GV, "152"
    if tk[:3] in ("621", "622", "627", "154"):
        return GV, "dd"
    if tk.startswith("632"):
        return GV, "tt"
    if tk.startswith("641"):
        return BH, "tt"
    if tk.startswith("642"):
        return QL, "tt"
    if tk.startswith("635"):
        return TC, "tt"
    if tk.startswith("241") or tk.startswith("211"):
        return XD, ""
    if tk.startswith("811"):
        return B4, ""
    return CX, ""


def tach_tk(d):
    """{(năm, chứng từ): {tk Nợ: số tiền}} lấy từ vế Có tiền mặt, ngân hàng, phải trả (bỏ thuế 133)."""
    out = collections.defaultdict(lambda: collections.defaultdict(float))
    for l in d["nkc"]:
        if l["co"] and l["tk"][:3] in ("111", "112", "331") and l["du"][:3] not in ("133", "111", "112", "331"):
            out[(l["y"], l["so"])][l["du"]] += l["co"]
    return out


def gom_mua(d):
    out = collections.defaultdict(lambda: dict(gt=0.0, hd=set(), mst="", ncc="", ngay=None))
    for x in d["mua"]:
        r = out[(x["y"], x["so"])]
        r["gt"] += x["gt"]
        r["hd"].add(x["hd"])
        r["mst"], r["ncc"], r["ngay"] = x["mst"], x["ncc"], x.get("ngay")
    return out


def dong_chi_tiet(d, truc_tiep_kho):
    tk, mua = tach_tk(d), gom_mua(d)
    ra, da_dung, trung = [], set(), collections.Counter()

    def them(muc, nhom, y, ct, hd, mst, ten, taikhoan, gia, ghi, muc_cp=None):
        mc, kieu = muc_tk(taikhoan) if muc_cp is None else (muc_cp, "tt" if muc_cp in CHI_PHI[:4] else "")
        ra.append(dict(muc=muc, nhom=nhom, y=y, ct=ct, hd=hd, mst=mst, ten=ten, tk=taikhoan, mc=mc, kieu=kieu, gt=round(gia), ghi=ghi))

    def chung_tu(muc, nhom, key, ghi, gia=None):
        """Một chứng từ chỉ vào một nhóm; chia giá trị theo tài khoản của chứng từ."""
        if key in da_dung:
            trung[nhom] += 1
            return
        m, a = mua.get(key), tk.get(key)
        tong = gia if gia is not None else (m["gt"] if m else sum(a.values()) if a else 0)
        if not tong:
            return
        da_dung.add(key)
        hd = ", ".join(sorted(m["hd"])) if m else ""
        phan = {t: v / sum(a.values()) for t, v in a.items()} if a and sum(a.values()) else {"?": 1.0}
        for t, p in phan.items():
            them(muc, nhom, key[0], key[1], hd, m["mst"] if m else "", m["ncc"] if m else "", t, tong * p, ghi)

    ty_622 = {2024: 2_578_089_995 / (2_578_089_995 + 828_834_298), 2025: 1_341_100_000 / (1_341_100_000 + 1_987_020_244 - 900_000_000)}

    def luong(muc, nhom, y, ct, ten, gia, ghi):
        a = round(gia * ty_622[y])
        cau = ghi + f". Tách ước tính 622 {ty_622[y]:.1%}, còn lại 642 (theo cơ cấu sổ cái)"
        them(muc, nhom, y, ct, "", "", ten, "622", a, cau)
        them(muc, nhom, y, ct, "", "", ten, "6421", gia - a, cau)

    # 1. Khả năng cao: mua hàng, dịch vụ trả tiền mặt đạt ngưỡng
    for c in d["cash_buy"]:
        y = c["ngay"].year
        key = (y, c["so"])
        a = tk.get(key, {})
        if not a:
            them(CAO, "Mua hàng trả tiền mặt đạt ngưỡng", y, c["so"], "", "", c.get("doi") or "", "?", c["tien"], "Chưa tách được thuế: lấy tổng phiếu chi")
            da_dung.add(key)
            continue
        da_dung.add(key)
        m = mua.get(key)
        for t, v in a.items():
            them(CAO, "Mua hàng trả tiền mặt đạt ngưỡng", y, c["so"], ", ".join(sorted(m["hd"])) if m else "", m["mst"] if m else "",
                 m["ncc"] if m else (c.get("doi") or c["nd"]), t, v, "Điều kiện thanh toán không dùng tiền mặt. Cần: phiếu chi, hóa đơn, chứng từ chuyển khoản nếu có")
    # 2. Cần giải trình
    trang_thai = {m: s for m, s in d["status"].items() if s["status"] and s["status"] != "NNT đang hoạt động"
                  and ("chưa hoàn thành" in s["status"] or "hoàn thành thủ tục chấm dứt" not in s["status"])}
    for key, m in sorted(mua.items()):
        s = trang_thai.get(m["mst"])
        if s:
            chung_tu(GT, "Nhà cung cấp trạng thái đăng ký thuế bất thường", key,
                     f"{s['status']}. Hóa đơn trước ngày đổi trạng thái không mặc nhiên bị loại. Cần: hợp đồng, giao nhận, thanh toán qua ngân hàng")
    for (y, so), gia in sorted(truc_tiep_kho.items()):
        chung_tu(GT, "Mua vật tư không qua kho", (y, so), "Chỉ lấy phần mã vật tư không qua kho. Cần: biên bản giao hàng, nơi sử dụng, hợp đồng nhận vật tư", gia)
    for l in d["nkc"]:
        if l["no"] and l["tk"].startswith("154") and l["du"][:3] not in ("621", "622", "627"):
            chung_tu(GT, "Ghi thẳng chi phí dở dang TK 154", (l["y"], l["so"]), "Cần: hợp đồng dịch vụ, nghiệm thu, hợp đồng được phục vụ")
    thang = collections.defaultdict(float)
    for l in d["nkc"]:
        if l["no"] and l["tk"].startswith("632") and not l["du"].startswith("154"):
            thang[(l["y"], l["so"], l["nd"])] += l["no"]
    for (y, so, nd), v in sorted(thang.items()):
        if (y, so) in da_dung:
            trung["Giá vốn ghi thẳng TK 632"] += 1
            continue
        them(GT, "Giá vốn ghi thẳng TK 632, không gắn hợp đồng", y, so, "", "", nd[:90], "632", v, "Cần: hợp đồng, doanh thu tương ứng")
    for x in d["only_bk"]:
        them(GT, "Chỉ có trên bảng kê, không thấy hóa đơn điện tử", x["Nam"], "Bảng kê", "" if str(x["So_HD"]) == "None" else str(x["So_HD"]), x["MST_chuan"],
             x["Ten_DoiTac"], "?", float(x["GT_chua_thue"] or 0), "Cần: hóa đơn gốc; xác định đã ghi vào chi phí nào", CX)
    them(GT, "Chi lương tiền mặt ghi thẳng chi phí quản lý", 2025, "PC0298", "", "", "Phiếu ghi 'chi lương'", "6421", 900_000_000,
         "Không qua TK 334. Cần: bảng lương, người nhận, quyết toán TNCN, quy chế chi")
    for p, ten in (("Nguyễn Bá Phong", 49_507_000), ("Dương Tấn Phát", 79_907_000)):
        luong(GT, "Lao động có định danh không khớp", 2024, "05-2", p, ten, "Căn cước đứng tên người khác. Cần: hợp đồng, chấm công, chứng từ chi trả")
    # 3. Chờ dữ liệu
    cum = {(c["mst"], so_ngay(c["ngay"])) for c in d["clusters"]}
    for key, m in sorted(mua.items()):
        if (m["mst"], so_ngay(m["ngay"])) in cum and key not in da_dung:
            chung_tu(CHO, "Cụm hóa đơn cùng ngày đạt ngưỡng, chưa có sao kê", key, "Chỉ là rủi ro nếu không thanh toán qua ngân hàng. Cần: sao kê, ủy nhiệm chi")
    gap24 = 9_514_162_270 - 9_425_200_270
    gap25 = 23_610_303_582 - 18_727_225_495
    for y, gap in ((2024, gap24), (2025, gap25)):
        da_co = sum(r["gt"] for r in ra if r["y"] == y and r["tk"].startswith("621"))
        them(CHO, "Chi phí TK 621 lớn hơn xuất kho, chưa rõ chứng từ", y, "Sổ cái 621", "", "", "Chênh lệch sau khi trừ các chứng từ đã liệt kê ghi 621",
             "621", max(gap - da_co, 0), "Cần: bảng đối chiếu 621 theo nguồn. Số này có thể đã gồm mua thẳng khác")
    luong(CHO, "Phụ lục 05-2 không khấu trừ thuế TNCN (đã trừ 2 người ở trên)", 2024, "05-2", "19 người", 1_775_827_763 - 129_414_000,
          "Là vấn đề TNCN; chỉ loại chi phí nếu không chứng minh được lao động, chi trả thật")
    luong(CHO, "Phụ lục 05-1 không có bảo hiểm được trừ", 2025, "05-1", "15 người", 1_656_800_000,
          "Không đóng bảo hiểm chưa phải căn cứ loại. Cần: hợp đồng, chấm công, bảng lương, chứng từ chi")
    for y, v in ((2024, 236_822_333), (2025, 209_261_152)):
        v -= sum(r["gt"] for r in ra if r["y"] == y and r["tk"].startswith("635"))
        them(CHO, "Chi phí lãi vay TK 635", y, "Sổ cái 635", "", "", "Phát sinh thuần trừ chứng từ đã liệt kê", "635", v,
             "Cần: hợp đồng vay, tiến độ góp vốn điều lệ, lãi suất cho vay của cá nhân, mục đích vay")
    return ra, trung


DOANH_THU = [
    (CHO, DT1, 2024, "CÔNG TY TNHH TÂN TÀI LỘC (HĐ 01/TTL-TS)", 4_320_258_380 / 1.08,
     "Nhận trước 4.320.258.380 (quy về chưa thuế, giả định 8%); chi phí HĐ lũy kế 4,28 tỷ chưa nghiệm thu. Cần: tiến độ, nghiệm thu, bàn giao"),
    (CHO, DT1, 2025, "Nhóm DHN (người mua trả trước cuối 2025)", 4_452_911_204 / 1.08,
     "Số dư 4.452.911.204 (quy về chưa thuế, giả định 8%). Cần: tiến độ từng hợp đồng, nghiệm thu"),
    (GT, DT2, 2024, "HĐ 12/HĐKT/TS/2021", 31_290_948, "Giá vốn lớn hơn doanh thu. Cần: giá hợp đồng, phụ lục, nghiệm thu"),
    (GT, DT2, 2025, "HĐ 23/2024/DHNGL-TS", 163_162_451, "Giá vốn lớn hơn doanh thu. Xét quan hệ liên kết, giá thị trường"),
]


F = "Times New Roman"
VIEN = Side(style="thin", color="BFBFBF")
KHUNG = Border(left=VIEN, right=VIEN, top=VIEN, bottom=VIEN)
NEN = {CAO: "FCE4D6", GT: "FFF2CC", CHO: "E7E6E6"}


def o(ws, r, c, v, dam=False, nen=None, so=False, wrap=True, mau="000000", co=10, nghieng=False, giua=False, vien=True, pt=False):
    x = ws.cell(r, c, v)
    x.font = Font(name=F, size=co, bold=dam, color=mau, italic=nghieng)
    x.alignment = Alignment(wrap_text=wrap, vertical="center" if giua else "top", horizontal="center" if giua else None)
    if vien:
        x.border = KHUNG
    if nen:
        x.fill = PatternFill("solid", fgColor=nen)
    if so:
        x.number_format = "#,##0;-#,##0;-"
    if pt:
        x.number_format = "0.00%"
    return x


def gop(ws, r, text, cuoi=15, cao=None, **kw):
    o(ws, r, 1, text, vien=False, **kw)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cuoi)
    if cao:
        ws.row_dimensions[r].height = cao


def ghi_sheet(wb, ra):
    if SHEET in wb.sheetnames:
        del wb[SHEET]
    ws = wb.create_sheet(SHEET)
    for i, w in enumerate((30, 17, 17, 17, 17, 17, 17, 34, 16, 28, 15, 15, 15, 15, 52), 1):
        ws.column_dimensions[L(i)].width = w
    gop(ws, 1, "BÓC TÁCH NỘI DUNG CẦN ĐỐI CHIẾU VÀ CHI PHÍ DỰ KIẾN KHÔNG ĐƯỢC TRỪ KHI TÍNH THUẾ TNDN (nếu công ty không giải trình được)",
        dam=True, co=13, mau="1F4E78")
    gop(ws, 2, "MST 3603403068 | Kỳ 2024-2025 | Lập theo KQ3 v9, sổ mua hàng, nhật ký chung. Giá trị chưa thuế GTGT. Đây là dự kiến để yêu cầu giải trình, KHÔNG phải số truy thu. "
        "Ba mức cộng riêng, không cộng gộp. Một chứng từ chỉ xếp vào một nhóm (ưu tiên mức cao hơn).", cao=30, nghieng=True)

    # tham số
    r = 4
    gop(ws, r, "A. TỶ LỆ VÀO GIÁ VỐN (ước tính theo sổ cái; ô vàng sửa được khi công ty có bảng phân bổ theo hợp đồng)", dam=True)
    r += 1
    for c, t in enumerate(("Chỉ tiêu", "2024", "2025"), 1):
        o(ws, r, c, t, True, "DDEBF7", giua=True)
    o(ws, r + 1, 1, "Tỷ lệ xuất kho TK 152 / (tồn đầu + nhập)")
    o(ws, r + 1, 2, "=9425200270/(2513684741+13372874104)", nen="FFF2CC", pt=True)
    o(ws, r + 1, 3, "=18727225495/(6461358575+12265866920)", nen="FFF2CC", pt=True)
    o(ws, r + 2, 1, "Tỷ lệ kết chuyển TK 154 sang giá vốn")
    o(ws, r + 2, 2, "=6558010622/(0+12092252265)", nen="FFF2CC", pt=True)
    o(ws, r + 2, 3, "=18391042566/(5534241643+25127051730)", nen="FFF2CC", pt=True)
    s24, s25, w24, w25 = (f"$B${r+1}", f"$C${r+1}", f"$B${r+2}", f"$C${r+2}")
    he_so = {("152", 2024): (f"{s24}*{w24}", f"({s24}*(1-{w24})+(1-{s24}))*{w25}"),
             ("152", 2025): ("0", f"{s25}*{w25}"),
             ("dd", 2024): (w24, f"(1-{w24})*{w25}"),
             ("dd", 2025): ("0", w25),
             ("tt", 2024): ("1", "0"), ("tt", 2025): ("0", "1"),
             ("", 2024): ("0", "0"), ("", 2025): ("0", "0")}
    r += 4

    n = len(ra)
    # vị trí bảng chi tiết: 3 bảng tổng hợp x 9 dòng + doanh thu
    dau_ct = r + 3 * (len(CHI_PHI) + 5) + 12
    cuoi_ct = dau_ct + n - 1
    vung = lambda c: f"${c}${dau_ct}:${c}${cuoi_ct}"

    def bang(r, tieu_de, muc_dong, cot_gia, co_tong=True):
        gop(ws, r, tieu_de, dam=True)
        r += 1
        o(ws, r, 1, "Mục", True, "1F4E78", mau="FFFFFF", giua=True)
        ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=1)
        for i, m in enumerate(MUC):
            o(ws, r, 2 + 2 * i, m, True, NEN[m], giua=True)
            o(ws, r, 3 + 2 * i, None, nen=NEN[m])
            ws.merge_cells(start_row=r, start_column=2 + 2 * i, end_row=r, end_column=3 + 2 * i)
            for j, y in enumerate(YEARS):
                o(ws, r + 1, 2 + 2 * i + j, f"Năm {y}", True, NEN[m], giua=True)
        r += 2
        d0 = r
        for mc in muc_dong:
            o(ws, r, 1, mc)
            for i, m in enumerate(MUC):
                for j, y in enumerate(YEARS):
                    if cot_gia == "gt":
                        f = f'=SUMIFS({vung("K")},{vung("A")},"{m}",{vung("J")},"{mc}",{vung("D")},{y})'
                    else:
                        f = f'=SUMIFS({vung("L" if y == 2024 else "M")},{vung("A")},"{m}",{vung("J")},"{mc}")'
                    o(ws, r, 2 + 2 * i + j, f, so=True)
            r += 1
        if co_tong:
            o(ws, r, 1, "Tổng chi phí", True, "D9E1F2")
            for c in range(2, 8):
                o(ws, r, c, f"=SUM({L(c)}{d0}:{L(c)}{r-1})", True, "D9E1F2", so=True)
            r += 1
        return r + 1

    r = bang(r, "B. THEO GIÁ TRỊ HÀNG HÓA, DỊCH VỤ CHƯA THUẾ (năm mua, năm hạch toán)", CHI_PHI, "gt")
    r = bang(r, "C. PHẦN ĐÃ VÀO CHI PHÍ TRONG KỲ: số dự kiến loại (ước tính theo tỷ lệ ở mục A; năm là năm tính vào chi phí)", CHI_PHI, "cp")
    for cau in ("Phần chưa vào chi phí (còn dở dang, tồn kho, XDCB, 811 đã loại, chưa tách được mục) không nằm trong bảng C; xem cột N bảng chi tiết.",
                "Tờ khai 2025 đang lỗ 403.892.313: chi phí bị loại sẽ bù lỗ trước khi phát sinh thuế. Từ kỳ 2025 xét thuế suất 17% (skill giam-thue-tndn). Sheet này không tính số thuế."):
        o(ws, r, 1, cau, nghieng=True, vien=False, wrap=False)
        r += 1
    r += 1

    # doanh thu
    gop(ws, r, "D. DOANH THU CẦN XEM (làm TĂNG thu nhập, không cộng với chi phí; hợp đồng dưới giá vốn là số lỗ của hợp đồng)", dam=True)
    r += 1
    for c, t in enumerate(("Nhóm", "Mức", "Năm", "Giá trị chưa thuế"), 1):
        o(ws, r, c, t, True, "DDEBF7", giua=True)
    o(ws, r, 5, "Đối tượng và hồ sơ cần", True, "DDEBF7", giua=True)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=15)
    r += 1
    for muc, nhom, y, ten, gia, ghi in DOANH_THU:
        o(ws, r, 1, nhom)
        o(ws, r, 2, muc, nen=NEN[muc])
        o(ws, r, 3, y)
        o(ws, r, 4, round(gia), so=True)
        o(ws, r, 5, f"{ten}. {ghi}")
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=15)
        ws.row_dimensions[r].height = 28
        r += 1

    assert r + 3 <= dau_ct, (r, dau_ct)
    gop(ws, dau_ct - 2, "E. CHI TIẾT TỪNG CHỨNG TỪ (nguồn cho bảng B, C; lọc theo cột Mức, Nhóm, Mục)", dam=True)
    H = ("Mức", "Nhóm cần đối chiếu", "Chứng từ", "Năm", "Số hóa đơn", "MST", "TK ghi Nợ", "Đối tượng", "STT", "Mục", "Giá trị chưa thuế",
         "Vào chi phí 2024", "Vào chi phí 2025", "Chưa vào chi phí", "Vì sao cần xem, hồ sơ cần")
    for c, t in enumerate(H, 1):
        o(ws, dau_ct - 1, c, t, True, "1F4E78", mau="FFFFFF", giua=True)
    for i, x in enumerate(ra):
        k = dau_ct + i
        h24, h25 = he_so[(x["kieu"], x["y"])]
        v = (x["muc"], x["nhom"], x["ct"], x["y"], x["hd"][:40], x["mst"], x["tk"], x["ten"], i + 1, x["mc"], x["gt"],
             f"=ROUND(K{k}*{h24},0)", f"=ROUND(K{k}*{h25},0)", f"=K{k}-L{k}-M{k}", x["ghi"])
        for c, val in enumerate(v, 1):
            o(ws, k, c, val, so=c in (11, 12, 13, 14), nen=NEN[x["muc"]] if c == 1 else None, wrap=c in (2, 8, 10, 15))
    ws.auto_filter.ref = f"A{dau_ct-1}:O{cuoi_ct}"
    ws.freeze_panes = "B4"
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 8
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return dau_ct, cuoi_ct


def main(pkl, kq3, kq22):
    d = pickle.load(open(pkl, "rb"))
    ws = openpyxl.load_workbook(kq22, read_only=True, data_only=True)["KQ2_NhapKho_HoaDon"]
    kho, bat = collections.defaultdict(float), False
    for r in ws.iter_rows(values_only=True):
        a = str(r[0] or "")
        if a.startswith("B. "):
            bat = True
        elif a.startswith("C. "):
            break
        elif bat and isinstance(r[0], (int, float)):
            kho[(int(r[0]), str(r[2]))] += r[7]
    assert abs(sum(kho.values()) - 2_944_444_944) < 5, sum(kho.values())
    ra, trung = dong_chi_tiet(d, kho)
    ra.sort(key=lambda x: (MUC.index(x["muc"]), x["nhom"], x["y"], x["ct"], x["tk"]))
    wb = openpyxl.load_workbook(kq3)
    print("vung chi tiet", ghi_sheet(wb, ra), "| dong", len(ra), "| chung tu trung bo qua", dict(trung))
    wb.save(kq3)
    for m in MUC:
        for y in YEARS:
            s = [x for x in ra if x["muc"] == m and x["y"] == y]
            print(m, y, f"{sum(x['gt'] for x in s):,.0f}")
    g = collections.defaultdict(float)
    for x in ra:
        g[(x["muc"], x["nhom"], x["mc"])] += x["gt"]
    for k, v in sorted(g.items()):
        print("  ", k, f"{v:,.0f}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main(*sys.argv[1:4])
