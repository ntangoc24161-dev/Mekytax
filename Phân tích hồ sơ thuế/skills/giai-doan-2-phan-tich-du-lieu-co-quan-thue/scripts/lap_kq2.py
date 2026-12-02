"""Lệnh 2: lập KQ2.1 và KQ2.2 cho MỘT hồ sơ theo cau_hinh_ho_so.json. Chỉ đọc nguồn; không ghi đè bản đã có.

    python lap_kq2.py <cau_hinh_ho_so.json> --ver v2

Nhận xét viết riêng cho từng hồ sơ, ghi vào nhan_xet.json rồi chạy dien_giai_kq2.py (xem SKILL.md).
"""
import argparse
import json
import sys

sys.dont_write_bytecode = True
import kq21  # noqa: E402
import kq22  # noqa: E402
from kq2_chung import DuLieu  # noqa: E402


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cau_hinh")
    ap.add_argument("--ver", required=True)
    a = ap.parse_args(argv)
    d = DuLieu(a.cau_hinh)
    ky = f"{d.ky[0]}-{d.ky[-1]}"
    t1 = d.h.kq / f"KQ2.1_Phan_tich_CQT_{d.h.mst}_{ky}_{a.ver}.xlsx"
    t2 = d.h.kq / f"KQ2.2_Phan_tich_ho_so_cty_{d.h.mst}_{ky}_{a.ver}.xlsx"
    co = [p.name for p in (t1, t2) if p.exists()]
    if co:
        raise SystemExit(f"Đã có tệp, chọn --ver khác: {co}")
    r1 = kq21.dung(d, t1, a.ver)
    r2 = kq22.dung(d, t2, a.ver)

    cfg = json.loads(d.h.path.read_text(encoding="utf-8-sig"))
    cfg.setdefault("tep_ket_qua", {}).update(kq2_1=t1.name, kq2_2=t2.name)
    d.h.path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    f = lambda v: "?" if v is None else f"{v:,.0f}"
    print("tệp:", t1.name, "|", t2.name)
    for q in r1["quy"]:
        print(f"  Q{q['q']}/{q['y']} bán HĐĐT {f(q['B'])} BK {f(q['D'])} TK34 {f(q['F'])} | mua HĐĐT {f(q['U'])} BK {f(q['V'])} TK23 {f(q['W'])}"
              f" | thuế BK {f(q['AB'])} TK24 {f(q['AC'])} 133 {f(q['AG'])}")
    for y in d.ky:
        print(f"  {y}: TNDN04 {f(d.doanh_thu_tndn(y))} BCTC01 {f(d.bc(y, 'KQKD', '01'))}")
    n = r1["ncc"]
    print("NCC:", n["n"], "| tổng", f(n["tong"]), "| top5", f"{n['top5']:.1%}", "| trùng F0", n["trung_f0"], "| HĐ một nguồn", n["mot_nguon"])
    for s in n["xau"]:
        print("   ", s["mst"], s["ten"], f(sum(s["nam"].values())), s["tt"], s.get("ngay_doi"), "HĐ từ ngày đó", s.get("sau"))
    for y, v in r1["tncn"].items():
        print("TNCN", y, "LĐ", v["ct16"], "TNCT", f(v["ct23"]), "05-1", len(v["a"]), "không BH", sum(1 for x in v["a"] if not x["bh"]), "05-2", len(v["c"]), "trùng CCCD", v["trung"])
    t = r2["dt"]
    print("511/632: chứng từ", t["n"], {y: [f(x) for x in v] for y, v in t["tong"].items()})
    print("   dưới giá vốn:", {y: (v[0], f(v[1]), f(v[2])) for y, v in t["duoi"].items()}, "| lệch cặp:", dict(t["khong"]))
    for y, v in r2["kho"].items():
        print(f"kho {y}: XNT CK {f(v['xnt'][7]) if v['xnt'] else '?'} sổ {f(v['so'][0]) if v['so'] else '?'} BCTC140 {f(v['htk'])} | nhập XNT {f(v['nhap'])} nợ kho {f(v['no_kho'])}"
              f" | 632 {f(v['gv'])} BCTC11 {f(v['gv_bc'])}")
    c = r2["cn"]
    print("chi tiền mặt đạt ngưỡng:", len(c["chi"]), f(sum(p["tong"] for p in c["chi"])), "| cụm:", len(c["cum"]), f(sum(x["gt"] + x["thue"] for x in c["cum"])))
    print("công nợ chênh BCTC:", [(y, t_, f(v), f(b)) for y, t_, v, b in c["chenh"]])
    for tk, ds in c["lech"].items():
        print(f"lệch HĐĐT TK{tk}:", len(ds), [(y, m, f(v)) for y, m, _, v in sorted(ds, key=lambda x: -abs(x[3]))[:8]])
    print("chi trả khách:", c["chi_131"], "| NCC trả lại:", c["thu_331"])
    print("lương chủ:", r1["chu"])
    print("mặt hàng lỗ:", {y: v[:3] for y, v in r2["mh"]["lo"].items()}, "| chứng từ khớp HĐ", r2["mh"]["khop"], "| lệch ngày:", [(y, so, str(a), str(b)) for y, so, a, b, _ in r2["mh"]["lech"]])
    print("ghi chú:", d.ghi_chu, "| nguồn thiếu:", d.h.thieu or "không")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
