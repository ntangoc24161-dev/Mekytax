"""Điền IN07 và cột J, K của KQ2_NCC_mua_vao từ hai sổ chỉ định (risk.json). Sửa tại chỗ, giữ định dạng."""
import json
import shutil
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment
import build_kq22 as k
import match_risk as mr

SCR = Path(__file__).parent
DST = k.OUT / "KQ2.1_Phan_tich_CQT_3603403068_2024-2025_v2.xlsx"
risk = json.loads((SCR / "risk.json").read_text(encoding="utf-8"))


def supplier_summary():
    """Mỗi NCC một dòng: F0 nếu có bất kỳ nguồn F0, ngược lại F1 (luật T6)."""
    out = {}
    for m, lst in risk["hits"].items():
        if m not in risk["mua"]:
            continue
        group = "F0" if any(h["nhom"] == "F0" for h in lst) else "F1"
        srcs = sorted({"Công an" if h["nguon"] == "CA" else f"CVCBRR sheet {h['sheet']}" for h in lst})
        cvs, dates, nds = [], [], []
        for h in lst:
            cv = str(h["socv"]) if h["socv"] not in (None, "None", "") else ""
            if cv and cv not in cvs:
                cvs.append(cv)
                dates.append(h["ngay"] if h["ngay"] != "None" else "")
            nd = str(h["nd"]) if h["nd"] not in (None, "None", "") else ""
            if nd and nd not in nds:
                nds.append(nd)
        cqs = sorted({str(h["cq"]).strip() for h in lst if h["cq"] not in (None, "None", "")})
        out[m] = dict(mst=m, ten=risk["mua"][m], group=group, f0src=("CA" if any(h["nguon"] == "CA" for h in lst) else ""),
                      src="; ".join(srcs), cv="; ".join(cvs) or "(sổ không ghi số)", ngay="; ".join(d for d in dates if d),
                      cq="; ".join(cqs), nd="; ".join(nds)[:300], both=len({h["nhom"] for h in lst}) > 1)
    return out


def main():
    sup = supplier_summary()
    shutil.copy2(DST, SCR / "KQ2.1_truoc_IN07.xlsx")
    wb = openpyxl.load_workbook(DST)
    w7, wn = wb["IN07_NCC_CanhBao"], wb["KQ2_NCC_mua_vao"]
    for r in range(3, max(w7.max_row, 3) + 1):
        for c in range(1, w7.max_column + 1):
            w7.cell(r, c).value = None
    for i, s in enumerate(sorted(sup.values(), key=lambda x: (x["group"], x["mst"]))):
        r = 3 + i
        note = "Vừa F0 vừa F1, ghi F0" if s["both"] else ("Sổ công an: cán bộ xem nội dung công văn để xác nhận nhóm" if s["f0src"] else "")
        vals = [s["mst"], s["ten"], "Danh sách công an" if s["f0src"] else "Cảnh báo rủi ro", s["group"], s["f0src"] or None,
                s["cv"], s["ngay"], s["cq"], s["nd"], "Chưa tra", None, None, None, None, None,
                s["src"], note or None, f"CVCBRR (sửa {risk['modified']['CVCBRR']}); Công an (sửa {risk['modified']['CA']})"]
        for c, v in enumerate(vals, 1):
            cell = w7.cell(r, c, v)
            cell.font = Font(name="Times New Roman", size=10)
            cell.alignment = Alignment(wrap_text=c in (2, 6, 8, 9, 16, 17, 18), vertical="top")
            if c == 1:
                cell.number_format = "@"
    for col, w in zip("ABCDEFGHIJPQR", (16, 40, 20, 9, 10, 30, 22, 30, 60, 12, 26, 30, 30)):
        w7.column_dimensions[col].width = w

    last = 7
    flagged = 0
    for r in range(8, wn.max_row + 1):
        mst = wn[f"B{r}"].value
        if mst in (None, ""):
            continue
        last = r
        key = (mr.msts(mst) or [""])[0]
        s = sup.get(key)
        wn[f"J{r}"].value = f"Có - {s['cv']}" if s else "Không"
        wn[f"K{r}"].value = s["group"] if s else "Không"
        flagged += bool(s)
    wn["E5"] = f'=IFERROR((SUMIF($K$8:$K${last},"F0",$G$8:$G${last})+SUMIF($K$8:$K${last},"F1",$G$8:$G${last}))/SUM($G$8:$G${last}),"")'
    wn["E5"].number_format = "0.00%"
    wn["F5"] = '=IF(E5="","Chưa đủ nguồn",IF(E5>$B$4,"Vượt ngưỡng","Không vượt"))'
    wb.save(DST)
    print("IN07:", len(sup), "NCC | F0:", sum(s["group"] == "F0" for s in sup.values()),
          "| F1:", sum(s["group"] == "F1" for s in sup.values()), "| dong hoa don bi co:", flagged)


if __name__ == "__main__":
    main()
