"""Một lệnh chạy lại cả hồ sơ: dò nguồn, KQ1-KQ3, bản gửi, kiểm tra, chép kết quả. Tự tăng phiên bản, tự sao lưu.

    python chay_ho_so.py <cau_hinh_ho_so.json>           chạy và chép sang hồ sơ
    python chay_ho_so.py <cau_hinh_ho_so.json> --khong-chep

Dùng khi lập hồ sơ (sau khi đã có cau_hinh_ho_so.json) và mỗi khi có tệp mới (danh bạ, sổ, tra cứu).
Lỗi ở bước nào thì dừng, khôi phục cấu hình và chuyển tệp vừa sinh vào sao-luu.
"""
import argparse
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

SKILLS = Path(__file__).resolve().parents[2]
G1 = SKILLS / "giai-doan-1-kiem-ke-danh-gia/scripts"
G2 = SKILLS / "giai-doan-2-phan-tich-du-lieu-co-quan-thue/scripts"
G3 = SKILLS / "giai-doan-3-hoan-chinh-ho-so/scripts"
P = SKILLS / "phan-tich-ho-so-thue/scripts"
RV = re.compile(r"_[vt](\d+)$")


def chay(tep, *doi_so, bo_qua=None):
    """Chạy một bước; trả (mã thoát, chữ in ra). bo_qua: chuỗi trong thông báo thì coi là bước không áp dụng."""
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONWARNINGS="ignore", PYTHONDONTWRITEBYTECODE="1")
    r = subprocess.run([sys.executable, str(tep), *map(str, doi_so)], capture_output=True, text=True, encoding="utf-8", errors="replace", env=env)
    ra = r.stdout + r.stderr
    if r.returncode and bo_qua and bo_qua in ra:
        print(f"-- {tep.name}: không áp dụng ({bo_qua})")
        return r.returncode, ra
    if r.returncode:
        raise RuntimeError(f"{tep.name} lỗi:\n{ra[-2500:]}")
    print(f"ok {tep.name}")
    return 0, ra


def tinh_lai(ds):
    """Mở bằng Excel để tính công thức. Không có Excel thì báo, không dừng."""
    lenh = ("$x=New-Object -ComObject Excel.Application; $x.Visible=$false; $x.DisplayAlerts=$false; try { "
            "foreach($f in ($env:DS_TEP -split '\\|')){ $w=$x.Workbooks.Open($f); $x.CalculateFull(); $w.Save(); $w.Close($false) } } finally { $x.Quit() }")
    r = subprocess.run(["powershell", "-NoProfile", "-Command", lenh], capture_output=True, text=True, errors="replace",
                       env=dict(os.environ, DS_TEP="|".join(map(str, ds))))
    print("ok tính lại bằng Excel" if r.returncode == 0 else f"-- KHÔNG tính lại được bằng Excel: {r.stderr[-300:]}")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cau_hinh")
    ap.add_argument("--khong-chep", action="store_true")
    a = ap.parse_args(argv)
    cp = Path(a.cau_hinh).resolve()
    goc_cfg = cp.read_text(encoding="utf-8-sig")
    cfg = json.loads(goc_cfg)
    kq = cp.parent
    mst, ky = cfg["mst"], f"{cfg['ky'][0]}-{cfg['ky'][-1]}"
    cu = [p for p in kq.glob("*.xlsx") if not p.name.startswith("~$")]
    n = 1 + max([int(m[1]) for p in kq.rglob("KQ*.xlsx") if (m := RV.search(p.stem))] or [0])
    luu = kq / "sao-luu" / f"truoc_v{n}_{dt.datetime.now():%Y%m%d_%H%M%S}"
    luu.mkdir(parents=True)
    for p in [*cu, cp]:
        shutil.copy2(p, luu / p.name)
    print(f"== Phiên bản v{n}; sao lưu: {luu.name}")
    print(chay(P / "do_nguon.py", cp)[1])

    def dat(**ten):
        c = json.loads(cp.read_text(encoding="utf-8-sig"))
        c["tep_ket_qua"].update(ten)
        cp.write_text(json.dumps(c, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    def tep(khoa):
        return kq / json.loads(cp.read_text(encoding="utf-8-sig"))["tep_ket_qua"][khoa]

    try:
        ten = {k: re.sub(r"(_[vt]\d+)?\.xlsx$", f"_v{n}.xlsx", v) for k, v in cfg["tep_ket_qua"].items() if k != "kq3_ban_gui"}
        dat(**ten)
        chay(G1 / "lap_kq1.py", cp, "--ver", f"v{n}")
        chay(G2 / "lap_kq2.py", cp, "--ver", f"v{n}")
        nx = kq / "nhan_xet_kq2.json"
        for k in ("kq2_1", "kq2_2"):
            chay(P / "dien_giai_kq2.py", "ghi", tep(k), *(["--nhan-xet", nx] if nx.is_file() else []), "--ngay", f"{dt.date.today():%d/%m/%Y}")
        chay(G3 / "lap_kq3.py", cp, "--ver", f"v{n}")
        chay(P / "bo_dung/chay.py", cp)
        goc_gui = kq / f"KQ3_Gui_NNT_Giai_trinh_{mst}_{ky}.xlsx"
        ma, _ = chay(G3 / "bo_sung_nop_lai.py", cp, "--gui", goc_gui.name, "--ver", f"v{n + 1}", "--ver-gui", f"t{n}",
                     bo_qua="Không có kỳ nào nộp lại")
        if ma:
            goc_gui.replace(goc_gui.with_name(f"{goc_gui.stem}_t{n}.xlsx"))
            dat(kq3_ban_gui=f"{goc_gui.stem}_t{n}.xlsx")
        else:
            goc_gui.replace(luu / "ban_gui_chua_bo_sung.xlsx")
        print(chay(G3 / "bo_sung_ncc_tncn.py", cp)[1])
        tam = tep("kq3_ban_gui")
        chay(G3 / "gop_sheet_ban_gui.py", cp, "--ver", f"v{n}")
        tam.replace(luu / tam.name)
        if cfg.get("kinh_doanh_van_tai"):
            chay(G3 / "them_bang_don_gia_xe.py", tep("kq3_ban_gui"), "--ra", tep("kq3_ban_gui"))
        tinh_lai([tep(k) for k in json.loads(cp.read_text(encoding="utf-8-sig"))["tep_ket_qua"]])
        print(chay(G3 / "doi_chieu_cau_hoi.py", cp)[1])
        print(chay(G3 / "ncc_chua_tra.py", cp)[1])
        ma_bl, ra_bl = chay(G3 / "phan_tich_bang_luong.py", cp, bo_qua="StopIteration")  # không có thư mục lương thì bỏ qua
        print(ra_bl[:200])
        print(chay(P / "kiem_ban_gui.py", tep("kq3_ban_gui"))[1][-300:])
        kiem = chay(SKILLS / "kiem-tra-cong-ho-so/scripts/kiem_doc_lap.py", cp)[1]
        print("\n".join(x for x in kiem.splitlines() if "KẾT LUẬN" in x or "| LỖI" in x))
    except (RuntimeError, OSError) as e:
        cp.write_text(goc_cfg, encoding="utf-8")
        hong = luu / "dang_do"
        hong.mkdir(exist_ok=True)
        for p in kq.glob("*.xlsx"):
            if p.name not in {x.name for x in cu}:
                p.replace(hong / p.name)
        raise SystemExit(f"DỪNG, đã khôi phục cấu hình.\n{e}")

    # bản cũ trong thư mục kết quả của brain chuyển vào sao-luu
    hien = set(json.loads(cp.read_text(encoding="utf-8-sig"))["tep_ket_qua"].values())
    cu_di = luu / "da-thay"
    for p in kq.glob("*.xlsx"):
        if RV.search(p.stem) and p.name.startswith("KQ") and p.name not in hien:
            cu_di.mkdir(exist_ok=True)
            p.replace(cu_di / p.name)
    if a.khong_chep or "KẾT LUẬN: KHÔNG GIAO" in kiem:
        print("== KHÔNG chép sang hồ sơ")
    else:
        print(chay(P / "chep_ket_qua.py", cp, "--ghi")[1][-1500:])
    print(f"== Xong v{n}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
