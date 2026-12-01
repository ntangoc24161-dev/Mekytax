"""So tỷ suất lợi nhuận hoạt động trên doanh thu thuần của doanh nghiệp với bảng ngành. Chỉ để SÀNG LỌC.

    python so_sanh.py --nhom 21 --bctc 2024=<BCTC.xml> --bctc 2025=<BCTC.xml>
    python so_sanh.py --nhom 21 --so 2025=<doanh thu thuần>,<giá vốn>,<CP bán hàng>,<CP quản lý>
    python so_sanh.py --liet-ke

Tỷ suất = (Doanh thu thuần - Giá vốn - CP bán hàng - CP quản lý) / Doanh thu thuần
(không gồm hoạt động tài chính và thu nhập, chi phí khác).
"""
import argparse
import csv
import sys
from pathlib import Path
from xml.etree import ElementTree as ET

BANG = Path(__file__).resolve().parents[1] / "references" / "ty-suat-nganh.csv"


def doc_bang():
    with BANG.open(encoding="utf-8-sig") as f:
        return [dict(r, stt=int(r["stt"]), nam=int(r["nam"]), ty_suat=float(r["ty_suat_pct"])) for r in csv.DictReader(f)]


def ty_suat(dtt, gv, cpbh=0.0, cpql=0.0):
    if not dtt:
        return None
    return (dtt - gv - cpbh - cpql) / dtt * 100


def chuan(bang, nhom, nam):
    """{nguồn: (năm dùng, tỷ suất)}. Thiếu năm thì lấy năm gần nhất trước đó và ghi rõ năm dùng."""
    out = {}
    for nguon in ("CCT", "VPC"):
        co = {r["nam"]: r["ty_suat"] for r in bang if r["nguon"] == nguon and r["stt"] == nhom}
        truoc = [y for y in co if y <= nam]
        if truoc:
            y = max(truoc)
            out[nguon] = (y, co[y])
    return out


def danh_gia(thuc, chuan_pct):
    """Nhãn gợi ý ưu tiên. Mốc 20% và 50% là quy ước sàng lọc của skill, không phải ngưỡng pháp lý."""
    if thuc < 0:
        return "Lỗ hoạt động - cần xem"
    lech = (thuc - chuan_pct) / chuan_pct * 100
    if lech < -50:
        return "Thấp hơn ngành trên 50% - ưu tiên xem"
    if lech < -20:
        return "Thấp hơn ngành 20-50% - cần xem"
    if lech > 20:
        return "Cao hơn ngành trên 20% - không phải dấu hiệu giảm thu, xem cơ cấu nếu cần"
    return "Trong khoảng 20% quanh ngành"


def doc_bctc(path):
    kq = {}
    for e in ET.parse(path).getroot().iter():
        if e.tag.split("}")[-1] == "PL_KQHDSXKD":
            for phan in e:
                if phan.tag.split("}")[-1] == "NamNay":
                    for x in phan:
                        kq[x.tag.split("}")[-1][2:]] = float(x.text or 0)
    if not kq.get("10"):
        raise SystemExit(f"{path}: không đọc được doanh thu thuần (mã 10); nhập tay bằng --so")
    if "25" in kq or "26" in kq:  # chế độ doanh nghiệp thường: 25 bán hàng, 26 quản lý
        return kq["10"], kq.get("11", 0), kq.get("25", 0), kq.get("26", 0)
    return kq["10"], kq.get("11", 0), 0.0, kq.get("24", 0)  # doanh nghiệp nhỏ và vừa: 24 quản lý kinh doanh


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--nhom", type=int, help="số thứ tự nhóm ngành 1-36")
    ap.add_argument("--bctc", action="append", default=[], help="NĂM=đường dẫn XML BCTC")
    ap.add_argument("--so", action="append", default=[], help="NĂM=DTT,GV[,CPBH[,CPQL]]")
    ap.add_argument("--liet-ke", action="store_true")
    a = ap.parse_args(argv)
    bang = doc_bang()
    ten = {r["stt"]: r["nhom_nganh"] for r in bang if r["nguon"] == "CCT"}
    if a.liet_ke or not a.nhom:
        for k in sorted(ten):
            print(k, ten[k])
        return
    du_lieu = {}
    for x in a.bctc:
        y, p = x.split("=", 1)
        du_lieu[int(y)] = doc_bctc(p)
    for x in a.so:
        y, v = x.split("=", 1)
        du_lieu[int(y)] = tuple(float(t) for t in v.split(","))
    print(f"Nhóm {a.nhom}: {ten[a.nhom]} (nhóm ngành do cán bộ xác định)")
    for y in sorted(du_lieu):
        t = ty_suat(*du_lieu[y])
        if t is None:
            print(y, "Doanh thu thuần bằng 0, không tính được")
            continue
        print(f"{y}: tỷ suất doanh nghiệp {t:.2f}%")
        nhan = set()
        for nguon, (yc, c) in chuan(bang, a.nhom, y).items():
            tam = "" if yc == y else f" (TẠM: chưa có chuẩn {y}, dùng {yc})"
            d = danh_gia(t, c)
            nhan.add(d)
            print(f"   {nguon} {yc}: {c:.2f}% | lệch {t - c:+.2f} điểm | {d}{tam}")
        if len(nhan) > 1:
            print("   Hai nguồn cho kết luận khác nhau: không dùng để ưu tiên, nêu cả hai.")
    print("Chỉ dùng để sàng lọc và đặt câu hỏi. Không dùng để tính số thuế truy thu.")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
