"""Chép bộ kết quả hiện hành sang hồ sơ và chuyển bản cũ vào sao-luu. Không xóa, không ghi đè.

    python chep_ket_qua.py <cau_hinh_ho_so.json>                xem trước, không ghi gì
    python chep_ket_qua.py <cau_hinh_ho_so.json> --ghi          thực hiện
    python chep_ket_qua.py <cau_hinh_ho_so.json> --ghi --don-brain   thêm: bản cũ trong thư mục kết quả vào sao-luu

Bản hiện hành của mỗi tệp = số `_vN` lớn nhất trong thư mục kết quả (tệp không có `_vN` là một bản).
Nơi nhận: `thu_muc_giao` trong cấu hình, mặc định `<thu_muc_ho_so>/4. KET QUA PHAN TICH`.
Ở nơi nhận, tệp cùng gốc tên (kể cả bản cán bộ đã bỏ tiền tố `KQ3_`) mà khác nội dung được chuyển vào
`sao-luu/ket-qua-cu_<ngày>/`, ghi nhật ký NHAT_KY_CHUYEN.csv kèm mã băm. Tệp đang mở trong Excel thì bỏ qua và báo.
"""
import argparse
import csv
import datetime as dt
import hashlib
import json
import re
import shutil
import sys
from collections import defaultdict
from pathlib import Path

RV = re.compile(r"_v(\d+)(?=\.[^.]+$)")


def bam(p):
    return hashlib.sha256(p.read_bytes()).hexdigest()


def goc_ten(ten):
    t = RV.sub("", ten)
    return t[4:] if t.startswith("KQ3_") else t


def phien_ban(ten):
    m = RV.search(ten)
    return int(m[1]) if m else 0


def dang_mo(p):
    return any((p.parent / f"~${x}").exists() for x in (p.name, p.name[2:]))


def ket_qua(kq):
    nhom = defaultdict(list)
    for p in kq.iterdir():
        if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm", ".docx", ".pdf") and not p.name.startswith("~$"):
            nhom[goc_ten(p.name)].append(p)
    return {g: sorted(ds, key=lambda p: (phien_ban(p.name), p.stat().st_mtime)) for g, ds in nhom.items()}


def chuyen(p, thu_muc, nhat_ky, ghi):
    dich = thu_muc / p.name
    i = 2
    while dich.exists():
        dich = thu_muc / f"{p.stem}_{i}{p.suffix}"
        i += 1
    if ghi:
        thu_muc.mkdir(parents=True, exist_ok=True)
        h = bam(p)
        p.rename(dich)
        moi = not nhat_ky.exists()
        with open(nhat_ky, "a", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            if moi:
                w.writerow(("thoi_gian", "tu", "den", "sha256"))
            w.writerow((f"{dt.datetime.now():%Y-%m-%d %H:%M:%S}", str(p), str(dich), h))
    return dich


def lam(cfg_path, ghi=False, don_brain=False, hom_nay=None):
    p = Path(cfg_path).resolve()
    cfg = json.loads(p.read_text(encoding="utf-8"))
    kq = Path(cfg.get("thu_muc_ket_qua", "."))
    kq = kq if kq.is_absolute() else (p.parent / kq).resolve()
    giao = Path(cfg.get("thu_muc_giao") or Path(cfg["thu_muc_ho_so"]) / "4. KET QUA PHAN TICH")
    if not giao.is_dir():
        raise SystemExit(f"Không thấy nơi nhận: {giao}")
    ngay = hom_nay or f"{dt.date.today():%Y%m%d}"
    sl_giao = giao / "sao-luu" / f"ket-qua-cu_{ngay}"
    sl_brain = kq / "sao-luu" / f"ban-cu_{ngay}"
    o_giao = defaultdict(list)
    for x in giao.iterdir():
        if x.is_file() and not x.name.startswith("~$"):
            o_giao[goc_ten(x.name)].append(x)
    bao = []
    for g, ds in sorted(ket_qua(kq).items()):
        moi = ds[-1]
        cu_giao = o_giao.get(g, [])
        if any(dang_mo(x) for x in cu_giao):
            bao.append(("BỎ QUA", moi.name, "tệp ở nơi nhận đang mở trong Excel: đóng rồi chạy lại"))
            continue
        h = bam(moi)
        sua_tay = [x for x in cu_giao if x.stat().st_mtime > moi.stat().st_mtime + 60 and bam(x) != h]
        if sua_tay:
            bao.append(("BỎ QUA", moi.name, "ở nơi nhận có bản mới hơn bản trong brain (có thể cán bộ đã sửa hoặc Excel đã lưu): "
                        + ", ".join(x.name for x in sua_tay) + ". Xem rồi tự quyết"))
            continue
        da_co = [x for x in cu_giao if x.name == moi.name and bam(x) == h]
        for x in cu_giao:
            if x not in da_co:
                d = chuyen(x, sl_giao, sl_giao / "NHAT_KY_CHUYEN.csv", ghi)
                bao.append(("SAO LƯU", x.name, f"→ {d.relative_to(giao)}"))
        if da_co:
            bao.append(("ĐÃ CÓ", moi.name, "giống hệt, không chép"))
        else:
            if ghi:
                shutil.copy2(moi, giao / moi.name)
                assert bam(giao / moi.name) == h, moi.name
            bao.append(("CHÉP", moi.name, "→ nơi nhận"))
        if don_brain:
            for x in ds[:-1]:
                d = chuyen(x, sl_brain, sl_brain / "NHAT_KY_CHUYEN.csv", ghi)
                bao.append(("DỌN BRAIN", x.name, f"→ {d.relative_to(kq)}"))
    return giao, bao


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("cau_hinh")
    ap.add_argument("--ghi", action="store_true")
    ap.add_argument("--don-brain", action="store_true")
    a = ap.parse_args(argv)
    giao, bao = lam(a.cau_hinh, a.ghi, a.don_brain)
    print("Nơi nhận:", giao)
    for r in bao:
        print(" | ".join(r))
    if not a.ghi:
        print("XEM TRƯỚC: chưa ghi gì. Thêm --ghi để thực hiện.")
    return 1 if any(r[0] == "BỎ QUA" for r in bao) else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
