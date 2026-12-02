"""Đối chiếu NCC, người mua và NNT với sổ CVCBRR (F0, F1) và sổ công an (nguồn chỉ định, chỉ đọc)."""
import datetime as dt
import json
import re
from collections import defaultdict
from pathlib import Path
import openpyxl
import build_kq22 as k

SCR = Path(__file__).parent
F_CV = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\2- HOA DON\1. XU LY RUI RO\00_SO THEO DOI & BAO CAO\Theo doi CVCBRR\SoTheoDoi_CV_CanhBaoRuiRo_Thue.xlsx"
F_CA = r"I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\Bao_cao_cong_van.xlsx"
NNT = "3603403068"


def msts(v):
    """Tách mọi MST trong một ô; bổ sung số 0 đầu cho chuỗi 9 hoặc 12 số."""
    s = str(v or "").strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    out = []
    for t in re.findall(r"\d{9,10}(?:\s*-?\s*\d{3})?", s):
        d = re.sub(r"\D", "", t)
        if len(d) in (9, 12):
            d = "0" + d
        out.append(d)
    return out


def day(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%d/%m/%Y")
    return str(v or "").strip()[:10]


def main():
    inv = []
    for x in k.load(k.K11, "IN01_HDDT"):
        if str(x["Nam"]) in ("2024", "2025") and str(x["Tinh_vao_tong"]).startswith("Có"):
            inv.append((x["Chieu"], msts(x["MST_DoiTac_chuan"]), x["Ten_NB"] if x["Chieu"] == "MUA" else x["Ten_NM"],
                        float(x["GT_chua_thue"] or 0), int(x["Nam"])))
    for x in k.load(k.K12, "IN02_BangKe"):
        inv.append((x["Chieu"], msts(x["MST_chuan"]), x["Ten_DoiTac"], 0.0, int(x["Nam"])))
    mua, ban = {}, {}
    for chieu, m, ten, _, _ in inv:
        if m:
            (mua if chieu == "MUA" else ban).setdefault(m[0], str(ten or ""))
    want = set(mua) | set(ban) | {NNT}

    hits = defaultdict(list)
    wb = openpyxl.load_workbook(F_CV, read_only=True, data_only=True)
    nnt_f1 = []
    for r in wb["F0"].iter_rows(min_row=8, values_only=True):
        for m in msts(r[1]):
            if m in want:
                hits[m].append(dict(nhom="F0", nguon="CANH_BAO", ten=r[2], socv=r[3], ngay=day(r[4]), cq=r[5], nd=r[6], sheet="F0"))
    for r in wb["F1"].iter_rows(min_row=8, values_only=True):
        for m in msts(r[8]):
            if m in want:
                rec = dict(nhom="F1", nguon="CANH_BAO", ten=r[7], socv=r[3], ngay=day(r[4]), cq=r[5], nd=r[6], sheet="F1",
                           mst_ban=str(r[1]), ten_ban=r[2], so_hd=r[11])
                hits[m].append(rec)
                if m == NNT:
                    nnt_f1.append(rec)
    wa = openpyxl.load_workbook(F_CA, read_only=True, data_only=True)
    for name, cols in (("NHAP_HO_SO", (9,)), ("XL KET LUAN", (9, 11))):
        for r in wa[name].iter_rows(min_row=5, values_only=True):
            for c in cols:
                if c < len(r):
                    for m in msts(r[c]):
                        if m in want:
                            hits[m].append(dict(nhom="F0", nguon="CA", ten=r[10], socv=r[2], ngay=day(r[3]), cq=r[4], nd=r[7],
                                                sheet=name, cot="MST bán HĐ" if c == 11 else "MST"))
    out = dict(mua={m: mua[m] for m in mua}, ban=ban, hits=hits,
               modified={"CVCBRR": dt.datetime.fromtimestamp(Path(F_CV).stat().st_mtime).strftime("%d/%m/%Y"),
                         "CA": dt.datetime.fromtimestamp(Path(F_CA).stat().st_mtime).strftime("%d/%m/%Y")})
    (SCR / "risk.json").write_text(json.dumps(out, ensure_ascii=False, default=str), encoding="utf-8")
    print("NCC:", len(mua), "| nguoi mua:", len(ban), "| ngay so:", out["modified"])
    val = defaultdict(lambda: defaultdict(float))
    for chieu, m, ten, gt, y in inv:
        if chieu == "MUA" and m and gt:
            val[m[0]][y] += gt
    for m, lst in hits.items():
        role = "NNT" if m == NNT else ("NCC" if m in mua else "") + ("+MUA" if m in ban else "")
        kinds = sorted({(h["nhom"], h["nguon"], h["sheet"]) for h in lst})
        print(f"  {role:8s} {m} {str(mua.get(m) or ban.get(m) or '')[:42]:42s} {kinds} CV: {[(str(h['socv'])[:22], h['ngay']) for h in lst][:3]} "
              f"mua: { {y: round(v) for y, v in val.get(m, {}).items()} }")
    print("NNT trong F1 (bên mua):", len(nnt_f1))


if __name__ == "__main__":
    main()
