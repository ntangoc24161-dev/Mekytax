import json, openpyxl, build_kq22 as k
from openpyxl.styles import Alignment
p = k.OUT / "KQ2.1_Phan_tich_CQT_3603403068_2024-2025_v2.xlsx"
issues = json.load(open("multi.json", encoding="utf-8"))["issues"]
wb = openpyxl.load_workbook(p)
ws = wb["KQ2_TNCN_LD2"]
assert str(ws["A71"].value).startswith("CẢNH BÁO")
parts = []
for i in issues:
    amount = f"{i['tnct']:,.0f}".replace(",", ".")
    parts.append(f"{i['nam']}: quyết toán công ty ghi {i['ten']} (CCCD {i['cccd']}, MST {i['mst']}, thu nhập {amount}) "
                 f"nhưng tra cứu ghi CCCD này là {i['tra_cuu']}")
ws["A71"] = "CẢNH BÁO ĐỊNH DANH: " + " | ".join(parts) + ". Cần xác minh người nhận thu nhập thực tế."
ws["A71"].alignment = Alignment(wrap_text=False, vertical="center")
ws.column_dimensions["C"].width = 28
ws.column_dimensions["E"].width = 52
ws.column_dimensions["G"].width = 34
for r in range(24, 71):
    e, g = str(ws[f"E{r}"].value or ""), str(ws[f"G{r}"].value or "")
    if e:
        lines = max(len(e) // 44 + 1, len(g) // 30 + 1)
        ws.row_dimensions[r].height = max(15, 13.5 * lines)
        for col in "EFG":
            ws[f"{col}{r}"].alignment = Alignment(wrap_text=True, vertical="center")
n = 0
r = 74
while isinstance(ws[f"A{r}"].value, (int, float)):
    n += 1
    r += 1
print("Phan III so nguoi:", n, "| dong sau:", ws[f"A{r}"].value)
wb.save(p)
