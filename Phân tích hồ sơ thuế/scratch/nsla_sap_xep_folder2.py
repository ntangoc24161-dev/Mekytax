"""Di chuyển hồ sơ NNT Lưu Hoài Anh vào 2.1-2.5. Chỉ chuyển, không xóa nguồn khi còn file."""
from __future__ import annotations

import csv
import hashlib
import shutil
from datetime import date
from pathlib import Path

ROOT = Path(
    r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA"
    r"\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Bo sung"
    r"\NONG_SAN_LUU_HOAI_ANH_3603057410"
)
NNT = ROOT / "2. HO SO NNT CUNG CAP"
D21 = NNT / "2.1. So ke toan tong hop va chi tiet"
D22 = NNT / "2.2. Kho - Chi phi - Gia thanh"
D23 = NNT / "2.3. Ngan hang & Dong tien"
D24 = NNT / "2.4. Lao dong - Tien luong - TSCD"
D25 = NNT / "2.5. Bang ke mua vao ban ra"
LOG = ROOT / "4. KET QUA PHAN TICH" / f"NHAT_KY_CHUYEN_TEP_{date.today():%Y-%m-%d}.csv"
LOG_2025 = ROOT / "4. KET QUA PHAN TICH" / f"NHAT_KY_CHUYEN_TEP_{date.today():%Y-%m-%d}_2025.csv"


def bam(p: Path) -> str:
    h = hashlib.sha256()
    with p.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def dich_so(ten: str) -> Path | None:
    n = ten.lower()
    if ten.startswith("~$"):
        return None
    if "bk mua vao" in n or "bk ban ra" in n:
        return D25
    if "the kho" in n or n.startswith("phieu nhap") or n.startswith("phieu xuat"):
        return D22
    return D21


def chuyen(src: Path, dst: Path, rows: list) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    if dst.exists():
        rows.append((str(src), str(dst), "", "BỎ QUA - đích đã có"))
        return
    shutil.move(str(src), str(dst))
    rows.append((str(src), str(dst), bam(dst), "CHUYỂN"))


def main() -> None:
    rows: list[tuple[str, str, str, str]] = []
    for nam in (2022, 2023, 2024, 2025):
        goc = NNT / f"LHA SO KT {nam}"
        if not goc.is_dir():
            continue
        for p in sorted(goc.iterdir()):
            if not p.is_file():
                continue
            dest_root = dich_so(p.name)
            if dest_root is None:
                rows.append((str(p), "", "", "BỎ QUA - tệp khóa Excel"))
                continue
            chuyen(p, dest_root / str(nam) / p.name, rows)
        leftover = list(goc.rglob("*"))
        files_left = [x for x in leftover if x.is_file()]
        if not files_left:
            shutil.rmtree(goc, ignore_errors=True)
            rows.append((str(goc), "", "", "XÓA THƯ MỤC RỖNG"))
        else:
            rows.append((str(goc), "", "", f"CÒN {len(files_left)} tệp"))

    for nam in (2022, 2023, 2024, 2025):
        goc = NNT / f"SAO KE {nam}"
        if not goc.is_dir():
            continue
        dest = D23 / goc.name
        if dest.exists():
            rows.append((str(goc), str(dest), "", "BỎ QUA - đích đã có"))
            continue
        shutil.move(str(goc), str(dest))
        rows.append((str(goc), str(dest), "", "CHUYỂN THƯ MỤC"))

    LOG.parent.mkdir(parents=True, exist_ok=True)
    log_path = LOG_2025 if any("2025" in r[0] for r in rows) and LOG.exists() else LOG
    moi = not log_path.exists()
    with log_path.open("a", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        if moi:
            w.writerow(["cu", "moi", "sha256", "trang_thai"])
        w.writerows(rows)
    ok = sum(1 for r in rows if r[3].startswith("CHUYỂN"))
    skip = [r for r in rows if not r[3].startswith("CHUYỂN") and r[3] != "XÓA THƯ MỤC RỖNG"]
    print(f"chuyen={ok} skip={len(skip)} log={log_path}")
    for r in skip:
        print("SKIP", r[3], r[0])


if __name__ == "__main__":
    main()
