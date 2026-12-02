"""Đặt lại định dạng số sau bước Excel (tránh Excel hiểu mã định dạng theo vùng Việt Nam)."""
import json
import os
from pathlib import Path
import openpyxl
import build_kq22 as k

SCR = Path(__file__).parent
DST = Path(os.environ.get("KQ_DIR") or k.OUT) / "KQ2.1_Phan_tich_CQT_3603403068_2024-2025_v2.xlsx"
wb = openpyxl.load_workbook(DST)
ws = wb["KQ2_Doi_chieu_GTGT"]
for row in ws["K156:R165"]:
    for c in row:
        c.number_format = "#,##0;-#,##0;0"
t = wb["KQ2_TNCN_LD2"]
data = json.loads((SCR / "com.json").read_text(encoding="utf-8"))
for w in data["tncn"]["cells"]:
    t[w["ref"]].number_format = w["fmt"] or "General"
for r in range(52, 52 + max(len(data["tncn"]["persons"]), 25)):
    for col in "GHIJ":
        t[f"{col}{r}"].number_format = "#,##0;-#,##0;0"
wb.save(DST)
print("da dat dinh dang so")
