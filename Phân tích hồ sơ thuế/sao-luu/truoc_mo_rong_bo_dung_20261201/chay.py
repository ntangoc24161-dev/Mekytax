"""Dựng bóc tách TNDN và bản gửi công ty cho MỘT hồ sơ theo cau_hinh_ho_so.json.

    python chay.py <cau_hinh_ho_so.json> [--thu <thư mục thử>] [--chi boc-tach|ban-gui]

Không có --thu: thêm hai sheet vào KQ3 của hồ sơ (sao lưu trước) và ghi bản gửi vào thư mục kết quả. Có --thu: chỉ ghi vào thư mục thử.
Sau khi chạy, mở Excel tính lại, lưu; rồi chạy kiem_ban_gui.py cho bản gửi.
"""
import argparse
import datetime as dt
import shutil
import sys
from pathlib import Path

import openpyxl

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).parent))
import ban_gui  # noqa: E402
import boc_tach  # noqa: E402
import nguon as N  # noqa: E402


def chi_bang_ke(bang_ke, hddt):
    """Dòng chỉ có trên bảng kê, ghép bằng hàm đã kiểm thử của cổng kiểm (gộp dòng, loại ghi nhầm số)."""
    return N.tv.ghep_hoa_don(hddt, bang_ke)["chi_bang_ke"] if hddt and bang_ke else []


def gom(h):
    h.kiem_dung_ho_so()
    d = dict(nkc=h.nkc(), so_cai=h.so_cai())
    d["hddt"], d["bang_ke"] = h.hoa_don_mua()
    ten = {}
    for x in d["hddt"]:
        ten.setdefault(x["mst"], x["ten"])
    d["ten_theo_mst"] = ten
    d["so_mua"] = h.so_mua({N.tv.ten_chuan(v): k for k, v in ten.items() if v})
    for x in d["so_mua"]:
        ten.setdefault(x["mst"], x["ncc"])
    d["tien_mat"] = N.chi_tien_mat(d["nkc"], h.tc)
    d["cum"] = N.cum_cung_ngay(d["bang_ke"] or d["hddt"], h.tc)
    d["chi_bang_ke"] = chi_bang_ke(d["bang_ke"], d["hddt"])
    d["kq2"] = h.tu_kq2()
    d["do_dang"] = h.chi_phi_do_dang()
    ps = h.tep("to_khai_xml", nhieu=True)
    d["to_khai"] = N.tv.doc_to_khai_gtgt(ps) if ps else {}
    return d


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cau_hinh")
    ap.add_argument("--thu")
    ap.add_argument("--chi", choices=["boc-tach", "ban-gui"])
    a = ap.parse_args(argv)
    h = N.HoSo(a.cau_hinh)
    d = gom(h)
    ra_dir = Path(a.thu).resolve() if a.thu else h.kq
    ra_dir.mkdir(parents=True, exist_ok=True)
    ky = f"{h.ky[0]}-{h.ky[-1]}"
    print(f"{h.ten} - MST {h.mst} - kỳ {ky}")
    if a.chi != "ban-gui":
        goc = h.tep_kq("kq3")
        dich = ra_dir / goc.name
        if a.thu:
            shutil.copy2(goc, dich)
        else:
            bk = ra_dir / "_sao_luu" / f"{dt.datetime.now():%Y%m%d_%H%M%S}"
            bk.mkdir(parents=True)
            shutil.copy2(goc, bk / goc.name)
        wb = openpyxl.load_workbook(dich)
        ra, trung = boc_tach.chi_tiet(h, d)
        boc_tach.ghi(wb, h, d, ra, boc_tach.doanh_thu(h, d))
        wb.save(dich)
        print("bóc tách:", dich, "| dòng", len(ra), "| trùng bỏ qua", dict(trung))
        for m in boc_tach.MUC:
            print("  ", m, {y: f"{sum(x['gt'] for x in ra if x['muc'] == m and x['y'] == y):,}" for y in h.ky})
    if a.chi != "boc-tach":
        xuat = ra_dir / f"KQ3_Gui_NNT_Giai_trinh_{h.mst}_{ky}.xlsx"
        if xuat.exists():
            xuat = xuat.with_name(f"{xuat.stem}_{dt.datetime.now():%Y%m%d_%H%M}.xlsx")  # không ghi đè bản công ty có thể đã điền
        cau = ban_gui.dung(h, d, xuat)
        print("bản gửi:", xuat, "| câu", len(cau))
        for q in cau:
            print(f"   {q['so']:2d} {q['nhom']} dòng {q['so_dong']:3d} | {'-' if q['so_tien'] is None else format(round(q['so_tien']), ',')}")
    print("NGUỒN CÒN THIẾU:", sorted(set(h.thieu)) or "không")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
