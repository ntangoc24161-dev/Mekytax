"""Vá bộ dựng sang v6 và tạo các bước hậu kỳ cho file giải trình (bảng trạng thái, sheet 2, sheet 7)."""
from pathlib import Path

D = Path(__file__).parent
p = D / "build_kq3.py"
s = p.read_text(encoding="utf-8")
(D / "build_kq3_v5.py.bak").write_text(s, encoding="utf-8")
for old, new in (('SUF.replace("_v2.", "_v5.")', 'SUF.replace("_v2.", "_v6.")'), ("SUF.replace('_v2.', '_v4.')", "SUF.replace('_v2.', '_v5.')"),
                 ("với bản v4", "với bản v5"), ('"Đổi so v4: "', '"Đổi so v5: "'), ('"Không đổi so v4"', '"Không đổi so v5"'), ('"A4": "v5"', '"A4": "v6"')):
    assert old in s, old
    s = s.replace(old, new)
p.write_text(s, encoding="utf-8")

a = (D / "add_status_v5.py").read_text(encoding="utf-8")
assert "2024-2025_v5.xlsx" in a
(D / "add_status_v6.py").write_text(a.replace("Giai_trinh_Chi_tiet_3603403068_2024-2025_v5.xlsx", "Giai_trinh_Chi_tiet_3603403068_2024-2025_v6.xlsx"), encoding="utf-8")

u = (D / "upd_13.py").read_text(encoding="utf-8")
part = u[u.index("# ---------- sheet 2"):]
head = u[:u.index("rules = {}")]
head = head[:head.index("for p in (KQ13, GT):")] + "with open(str(GT).replace('_v5.', '_v6.'), 'r+b'):\n    pass\n"
head = head.replace('GT = k.OUT / "KQ3_NNT_Giai_trinh_Chi_tiet_3603403068_2024-2025_v5.xlsx"', 'GT = k.OUT / "KQ3_NNT_Giai_trinh_Chi_tiet_3603403068_2024-2025_v6.xlsx"')
head = head.replace("str(GT).replace('_v5.', '_v6.')", "GT")
(D / "post_gt_v6.py").write_text(head + part, encoding="utf-8")

f = (D / "fix_s7.py").read_text(encoding="utf-8").replace("2024-2025_v5.xlsx", "2024-2025_v6.xlsx")
f += '''
g = openpyxl.load_workbook(GT)
w = g["7_Lech_HDDT_BangKe"]
for row in w.iter_rows():
    a_, note_ = row[0], w.cell(row[0].row, 9)
    if str(a_.value or "").startswith(("HĐ cùng số", "Dòng mua vào")):
        a_.alignment = Alignment(wrap_text=False, vertical="top")
    if isinstance(note_.value, str) and note_.value.startswith("HĐĐT không có"):
        note_.value = note_.value.replace("chưa thuế. tổng", "chưa thuế, tổng")
    elif str(a_.value) == "829" and w.cell(a_.row, 6).value == 0:
        note_.value = "File HĐĐT ghi giá trị 0, cần xem hóa đơn gốc"
    elif str(a_.value) == "515" and w.cell(a_.row, 4).value == "3002166133":
        note_.value = "HĐĐT là hóa đơn bán hàng, lấy tổng thanh toán làm giá trị; bảng kê thấp hơn"
g.save(GT)
'''
(D / "fix_s7_v6.py").write_text(f, encoding="utf-8")
print("ok")
