"""Dò thư mục hồ sơ, đối chiếu với `nguon` trong cấu hình: nguồn nào có, thiếu năm nào, tệp nào chưa khai.

    python do_nguon.py <cau_hinh_ho_so.json>

Chỉ đọc, không sửa cấu hình. Chạy trước khi phân tích; cán bộ xem các dòng THIẾU và CHƯA KHAI.
"""
import fnmatch
import hashlib
import json
import re
import sys
import unicodedata
from pathlib import Path

# khóa nguồn -> (mô tả, mẫu tìm trong tên đường dẫn đã bỏ dấu, có theo năm)
LOAI = {
    "hddt_mua": ("Hóa đơn điện tử mua vào", r"hddt.*mua", False),
    "hddt_ban": ("Hóa đơn điện tử bán ra", r"hddt.*ban", False),
    "to_khai_xml": ("Tờ khai XML", r"to khai.*\.xml$", False),
    "bang_ke": ("Bảng kê mua vào, bán ra", r"bang.?ke", False),
    "bctc": ("Báo cáo tài chính", r"bctc[^/]*\.xml$", True),
    "nkc": ("Sổ nhật ký chung", r"(sonkc|nhat[ _]ky|nkc|sctk111)[^/]*\.xls", True),
    "so_cai": ("Sổ cái, sổ chi tiết", r"(so cai|sctk|socai)[^/]*\.xls", True),
    "tncn_da_nguon": ("Tra cứu thu nhập nhiều nơi", r"3\.3[^/]*/20\d\d\.xlsx$", True),
    "danh_ba": ("Danh bạ trạng thái NNT", r"danh ?ba[^/]*\.xls", False),
    "sao_ke": ("Sao kê ngân hàng", r"sao ?ke", True),
    "ton_kho": ("Sổ kho", r"(nxt|xnt|ton kho|so kho)", True),
    "chi_phi": ("Giá thành, chi phí theo hợp đồng", r"(gia thanh|hop dong)[^/]*\.xls", False),
}


def khong_dau(s):
    s = unicodedata.normalize("NFD", s.lower().replace("đ", "d"))
    return "".join(c for c in s if not unicodedata.combining(c))


def nam_cua(ten):
    return {int(y) for y in re.findall(r"(?<!\d)20(?:1[6-9]|2[0-9])(?!\d)", ten)}


def do(cfg):
    goc, ky, nguon = Path(cfg["thu_muc_ho_so"]), cfg["ky"], cfg["nguon"]
    tep = [(p, khong_dau(p.relative_to(goc).as_posix())) for p in goc.rglob("*") if p.is_file() and not p.name.startswith("~$")
           and not re.match(r"(4\.|7\.|0\.|ket-qua)", p.relative_to(goc).parts[0])]
    ra = []
    for khoa, (mo_ta, rx, theo_nam) in LOAI.items():
        thay = [(p, t) for p, t in tep if re.search(rx, t)]
        khai = nguon.get(khoa)
        # tên tệp trước, không có năm thì lấy năm trong tên thư mục chứa
        nam = sorted(set().union(*[nam_cua(p.name) or nam_cua(p.parent.name) for p, _ in thay]) & set(ky)) if thay else []
        thieu = [y for y in ky if y not in (sorted(int(k) for k in khai) if isinstance(khai, dict) else nam)] if theo_nam else []
        if khai:
            tt = "THIẾU NĂM" if thieu else "CÓ"
        else:
            tt = "CHƯA KHAI" if thay else "THIẾU"
        ghi = f"{len(thay)} tệp"
        if theo_nam and thieu:
            co_tep = [y for y in thieu if y in nam]
            ghi += f"; thiếu năm {', '.join(map(str, thieu))}" + (f"; trong đó thư mục CÓ tệp mang năm {', '.join(map(str, co_tep))}, kiểm lại" if co_tep else "")
        if not khai and thay:
            ghi += "; ví dụ " + thay[0][0].relative_to(goc).as_posix()
        ra.append((tt, khoa, mo_ta, ghi))
    # bảng kê của công ty nằm ngoài mẫu đã khai (ví dụ để lẫn trong thư mục sổ) thì năm đó mất khỏi bảng kê chuẩn hóa
    mau = nguon.get("bang_ke_cty") or []
    mau = [khong_dau(m) for m in ([mau] if isinstance(mau, str) else mau)]
    bam = lambda p: hashlib.md5(p.read_bytes()).hexdigest()
    da_khai = {bam(p) for p, t in tep if any(fnmatch.fnmatch(t, m) for m in mau)}  # bản chép giống hệt thì không báo
    for p, t in tep:
        if re.search(r"bang ?ke ?hoa ?don[^/]*\.xls", t) and not any(fnmatch.fnmatch(t, m) for m in mau) and bam(p) not in da_khai:
            ra.append(("CHƯA KHAI", "bang_ke_cty", "Bảng kê của công ty ngoài mẫu đã khai", p.relative_to(goc).as_posix()))
    return ra


def main(argv=None):
    cfg = json.loads(Path((argv or sys.argv[1:])[0]).read_text(encoding="utf-8-sig"))
    ra = do(cfg)
    for tt, khoa, mo_ta, ghi in ra:
        print(f"{tt:10} {khoa:14} {mo_ta}: {ghi}")
    return ra


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
