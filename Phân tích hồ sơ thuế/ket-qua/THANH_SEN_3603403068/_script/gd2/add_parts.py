"""Thêm ba bảng (Phần V, VI, VII) vào cuối sheet KQ2_TNCN_LD2. Không đụng các phần đã có."""
import shutil
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import build_kq22 as k
import tncn_parts

SCR = Path(__file__).parent
DST = k.OUT / "KQ2.1_Phan_tich_CQT_3603403068_2024-2025_v2.xlsx"
THIN = Side(style="thin", color="A6A6A6")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
RED, ORANGE = ("F8CBAD", "9C0006"), ("FFF2CC", "7F4F00")
NCOL = 14

with open(DST, "r+b"):
    pass
shutil.copy2(DST, SCR / "KQ2.1_truoc_phan567.xlsx")
d = tncn_parts.compute()
wb = openpyxl.load_workbook(DST)
ws = wb["KQ2_TNCN_LD2"]
assert not any(str(ws.cell(r, 1).value or "").startswith("PHẦN V.") for r in range(1, ws.max_row + 1)), "đã có Phần V"
last = max(r for r in range(1, ws.max_row + 1) if any(ws.cell(r, c).value not in (None, "") for c in range(1, ws.max_column + 1)))
title_style = ws["A22"]._style


def put(r, c, v, bold=False, color="000000", fill=None, fmt=None, wrap=True, border=True, italic=False):
    x = ws.cell(r, c)
    x.value = v
    x.font = Font(name="Times New Roman", size=10, bold=bold, color=color, italic=italic)
    x.alignment = Alignment(wrap_text=wrap, vertical="center")
    x.border = BORDER if border else Border()
    x.fill = PatternFill("solid", fgColor=fill) if fill else PatternFill()
    x.number_format = fmt or "General"


def section(r, title, note):
    for c in range(1, NCOL + 1):
        ws.cell(r, c)._style = title_style
    ws.cell(r, 1).value = title
    put(r + 1, 1, note, italic=True, wrap=False, border=False)
    return r + 2


def table(r, headers, data, tone=None, money=(), text=(), tall=()):
    for c, h in enumerate(headers, 1):
        put(r, c, h, True, "FFFFFF", "1F4E78")
        ws.cell(r, c).alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[r].height = 32
    if not data:
        put(r + 1, 1, "Không phát hiện trường hợp nào", wrap=False)
        return r + 3
    for i, line in enumerate(data, r + 1):
        t = tone(line) if tone else None
        for c, v in enumerate(line, 1):
            put(i, c, v, fill=t[0] if t and c in (2, 3, 4) else None, color=t[1] if t and c in (2, 3, 4) else "000000",
                fmt="#,##0" if c in money else "@" if c in text else None)
        longest = max((len(str(line[c - 1] or "")) // w + 1 for c, w in tall), default=1)
        ws.row_dimensions[i].height = max(15, 13.5 * longest)
    return r + len(data) + 2


r = last + 2
# ---------- Phần V ----------
r = section(r, "PHẦN V. CÓ MÃ SỐ THUẾ NHƯNG SAI HOẶC KHÔNG THỐNG NHẤT THÔNG TIN NGƯỜI LAO ĐỘNG",
            "So quyết toán công ty (05-1, 05-2 năm 2024-2025) với tra cứu đa nguồn cùng năm và với tên đã khai các năm 2023-2025. "
            "MST bằng số CCCD không bị coi là sai. Cần xác minh, chưa phải kết luận.")
data = []
for i, w in enumerate(d["wrong"], 1):
    ref = w["ref"]
    data.append([i, w["ten"], w["mst"], w["cccd"], w["nam"], w["bk"], w["tnct"], ref["ten"] if ref else None, ref["mst"] if ref else None,
                 ref["cccd"] if ref else None, "; ".join(w["errs"])])
r = table(r, ["STT", "Họ và tên (quyết toán)", "MST (quyết toán)", "CCCD (quyết toán)", "Năm", "Phụ lục", "Thu nhập chịu thuế",
              "Họ tên theo tra cứu", "MST theo tra cứu", "CCCD theo tra cứu", "Nội dung sai lệch"], data,
          tone=lambda x: RED if "đứng tên" in x[10] or "tên khác nhau" in x[10] else ORANGE, money=(7,), text=(3, 4, 9, 10), tall=((11, 28),))
ws.merge_cells  # giữ ô rời để lọc được
v_rows = (r - len(data) - 1, r - 2)

# ---------- Phần VI ----------
r = section(r, "PHẦN VI. CÓ THÔNG TIN NGƯỜI LAO ĐỘNG NHƯNG CHƯA ĐĂNG KÝ MÃ SỐ THUẾ TẠI THỜI ĐIỂM XÉT",
            "Cách nhận diện (cán bộ chốt): bảng thu nhập nhiều nơi cùng năm không có thông tin người lao động đang xét "
            "(không khớp đồng thời họ tên với CCCD hoặc MST). Cần tra cứu đăng ký thuế để khẳng định.")
data = [[i, w["ten"], w["mst"] or "(không ghi)", w["cccd"], w["nam"], w["bk"], w["tnct"], w["thue"], w["why"]]
        for i, w in enumerate(d["missing"], 1)]
r = table(r, ["STT", "Họ và tên", "MST trên quyết toán", "CCCD", "Năm", "Phụ lục", "Thu nhập chịu thuế", "Thuế đã khấu trừ", "Dấu hiệu"], data,
          tone=lambda x: RED, money=(7, 8), text=(3, 4), tall=((9, 20),))

# ---------- Phần VII ----------
risk = sorted(d["risk"], key=lambda x: (x["nam"], x["bk"], -(x["other"] or 0), -x["tnct"]))
r = section(r, "PHẦN VII. RỦI RO: 05-1 KHÔNG CÓ BẢO HIỂM ĐƯỢC TRỪ; 05-2 KHÔNG CÓ SỐ THUẾ TNCN ĐÃ KHẤU TRỪ",
            "05-1 không bảo hiểm: xem hợp đồng lao động, thời gian làm việc, danh sách đóng BHXH. 05-2 không khấu trừ 10%: xem cam kết 02/CK-TNCN; "
            "người có thu nhập nơi khác cùng năm cần xét lại điều kiện cam kết (đối chiếu Điều 25 Thông tư 111/2013/TT-BTC).")
summary = []
for y in (2024, 2025):
    for bk, label in (("05-1", "05-1 không có bảo hiểm được trừ"), ("05-2", "05-2 không khấu trừ thuế TNCN")):
        s = [x for x in risk if x["nam"] == y and x["bk"] == bk]
        total_bk = sum(1 for x in d["rows"] if x["nam"] == y and x["bk"] == bk)
        summary.append([y, label, total_bk, len(s), sum(x["tnct"] for x in s), sum(1 for x in s if x["other"])])
r = table(r, ["Năm", "Dấu hiệu", "Số người trên phụ lục", "Số người có dấu hiệu", "Thu nhập chịu thuế", "Trong đó có thu nhập nơi khác"], summary,
          money=(5,), tall=((2, 28),))
data = []
for i, x in enumerate(risk, 1):
    data.append([i, x["ten"], x["mst"], x["cccd"], x["nam"], x["bk"], x["kind"], x["tnct"], x["bh"], x["thue"],
                 x["other"] if x["other"] is not None else "Chưa thấy trong tra cứu", x["total"],
                 "Có" if x["other"] else "Không" if x["other"] == 0 else "Chưa đủ nguồn"])
table(r, ["STT", "Họ và tên", "MST", "CCCD", "Năm", "Phụ lục", "Dấu hiệu", "Thu nhập chịu thuế tại công ty", "Bảo hiểm được trừ",
          "Thuế đã khấu trừ", "Thu nhập tại nơi khác", "Tổng thu nhập toàn quốc", "Có thu nhập nơi khác?"], data,
      tone=lambda x: RED if x[12] == "Có" and x[5] == "05-2" else ORANGE if x[12] != "Không" else None,
      money=(8, 9, 10, 11, 12), text=(3, 4), tall=((7, 20),))
wb.save(DST)
print("Phan V:", len(d["wrong"]), "| Phan VI:", len(d["missing"]), "| Phan VII:", len(risk), "| bat dau tu dong", last + 2)
