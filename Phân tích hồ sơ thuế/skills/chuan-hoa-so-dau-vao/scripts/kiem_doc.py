"""Kiểm đọc và đối khớp mọi nguồn của MỘT hồ sơ theo cau_hinh_ho_so.json. Chỉ đọc nguồn, không sửa.

    python kiem_doc.py <cau_hinh_ho_so.json> [--khong-ghi]

Trạng thái: ĐẠT (đọc được, khớp), LỆCH (đọc được nhưng không khớp), LỖI (có tệp mà không đọc được), THIẾU (không có tệp).
Ghi báo cáo vào <thư mục kết quả>/_kiem/. Mã thoát 1 khi còn LỖI. Không suy ra 0 từ nguồn thiếu.
"""
import argparse
import collections
import datetime as dt
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

sys.dont_write_bytecode = True
SKILLS = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(SKILLS / "phan-tich-ho-so-thue" / "scripts" / "bo_dung"))
import nguon as N  # noqa: E402
from nkc import doc_nkc  # noqa: E402

tv = N.tv
DAT, LECH, LOI, THIEU = "ĐẠT", "LỆCH", "LỖI", "THIẾU"
TK_SO = ("111", "112", "133", "152", "154", "156", "511", "621", "632", "635", "641", "642")


def vn(v):
    return f"{v:,.0f}".replace(",", ".")


class Kiem:
    def __init__(self, h):
        self.h, self.rows = h, []

    def ghi(self, nguon, nam, muc, noi_dung):
        self.rows.append((nguon, nam or "", muc, noi_dung))

    def thu(self, ten, key, nam, ham, nhieu=False, mau=None):
        """Tìm tệp theo cấu hình rồi đọc. Trả kết quả đọc hoặc None; luôn ghi một dòng."""
        try:
            m = mau if mau is not None else self.h.nguon.get(key)
            if isinstance(m, dict):
                m = m.get(str(nam))
            if not m:
                self.ghi(ten, nam, THIEU, f"Chưa khai '{key}' trong tệp cấu hình")
                return None
            p = tv.tim(self.h.goc, m.replace("{nam}", str(nam or "")), nhieu)
            if not p:
                self.ghi(ten, nam, THIEU, f"Không thấy tệp theo mẫu: {m}")
                return None
            ra, mo_ta = ham(p)
            self.ghi(ten, nam, DAT, mo_ta)
            return ra
        except Exception as e:  # một nguồn hỏng không che các nguồn khác
            self.ghi(ten, nam, LOI, f"{type(e).__name__}: {e}"[:300])
            return None

    def so_khop(self, ten, nam, a_ten, a, b_ten, b, sai_so=5, mo_ta_lech=""):
        muc = DAT if abs(a - b) <= sai_so else LECH
        self.ghi(ten, nam, muc, f"{a_ten} {vn(a)} | {b_ten} {vn(b)}" + ("" if muc == DAT else f" | chênh {vn(a - b)}. {mo_ta_lech}"))

    # ------------------------------------------------------------
    def chay(self):
        h = self.h
        try:
            h.kiem_dung_ho_so()
            self.ghi("Đúng hồ sơ", "", DAT, f"MST trong tờ khai XML là {h.mst}")
        except SystemExit as e:
            self.ghi("Đúng hồ sơ", "", LOI, str(e))
            return self.rows  # sai hồ sơ thì không đọc tiếp
        hd = {}
        for ban, key, ten in ((False, "hddt_mua", "HĐĐT mua vào"), (True, "hddt_ban", "HĐĐT bán ra")):
            def f(p, ban=ban):
                ds, loai = tv.doc_hddt(p, h.ky, ban)
                if not ds:
                    raise ValueError("đọc ra 0 hóa đơn trong kỳ")
                return ds, f"{len(ds)} hóa đơn trong kỳ, loại {loai}"
            hd[ban] = self.thu(ten, key, None, f)
        bk = {}
        for ban, ten in ((False, "Bảng kê mua vào"), (True, "Bảng kê bán ra")):
            def f(ps, ban=ban):
                ds = tv.doc_bang_ke(ps, h.ky, ban)
                if not ds:
                    raise ValueError("đọc ra 0 dòng trong kỳ")
                return ds, f"{len(ds)} dòng, giá trị {vn(sum(x['gt'] for x in ds))}"
            bk[ban] = self.thu(ten, "bang_ke", None, f, nhieu=True)
        to_khai = self.thu("Tờ khai GTGT", "to_khai_xml", None, lambda ps: self._to_khai(ps), nhieu=True) or {}

        for y in h.ky:
            self._nam(y)
            for ban, ct, ten in ((False, "ct23", "mua vào"), (True, "ct34", "bán ra")):
                if bk.get(ban) and hd.get(ban):
                    self.so_khop(f"Bảng kê {ten} so HĐĐT", y, "bảng kê", sum(x["gt"] for x in bk[ban] if x["ngay"].year == y),
                                 "HĐĐT", sum(x["gt"] for x in hd[ban] if x["ngay"].year == y), 1000, "Xem hóa đơn chỉ có ở một phía.")
                quy = [v for (n, _), v in to_khai.items() if n == y]
                if bk.get(ban) and len(quy) == 4:
                    self.so_khop(f"Bảng kê {ten} so tờ khai [{ct[2:]}]", y, "bảng kê", sum(x["gt"] for x in bk[ban] if x["ngay"].year == y),
                                 f"tờ khai", sum(tv.so_tien(v.get(ct)) for v in quy), 1000, "Xét kỳ kê khai, hóa đơn chưa kê khai.")
                elif bk.get(ban) and to_khai:
                    self.ghi(f"Tờ khai GTGT {ten}", y, THIEU, f"Chỉ đọc được {len(quy)}/4 quý, không đối khớp năm")
        return self.rows

    def _to_khai(self, ps):
        tk = tv.doc_to_khai_gtgt(ps)
        if not tk:
            raise ValueError("không đọc được tờ khai quý nào (kê khai tháng chưa hỗ trợ)")
        return tk, f"{len(tk)} quý: " + ", ".join(f"Q{q}/{y}" for y, q in sorted(tk) if y in self.h.ky)

    def _nam(self, y):
        h = self.h

        def nkc(p):
            k = [l for l in doc_nkc(p) if l["gs"].year == y]
            if not k:
                raise ValueError("không có bút toán nào trong năm")
            return k, f"{len(k)} dòng"
        k = self.thu("Nhật ký chung", "nkc", y, nkc)
        if k:
            self.so_khop("Nhật ký chung: Nợ bằng Có", y, "Nợ", sum(l["no"] for l in k), "Có", sum(l["co"] for l in k))

        so = {}
        if "so_cai" in h.nguon:
            so = self.thu("Sổ cái", "so_cai", y, lambda p: (lambda s: (s, f"{len(s)} tài khoản"))(self._co(tv.doc_so_cai(p)))) or {}
        elif h.nguon.get("so_chi_tiet"):
            for tk in h.cfg.get("tk_so_chi_tiet", TK_SO):
                m = h.nguon["so_chi_tiet"].replace("{tk}", tk)
                if not tv.tim(h.goc, m.replace("{nam}", str(y)), True):
                    continue
                so.update(self.thu(f"Sổ chi tiết TK {tk}", "so_chi_tiet", y, lambda p, tk=tk: (tv.doc_so_chi_tiet(p, tk), "đọc được"), mau=m) or {})
                thieu = (so.get(tk) or {}).get("thieu_dong")
                if thieu:
                    self.ghi(f"Sổ chi tiết TK {tk}: dòng chi tiết", y, LECH,
                             f"Tệp thiếu dòng so với dòng Cộng của chính nó (Nợ {vn(thieu[0])}, Có {vn(thieu[1])}); dùng dòng Cộng. Đề nghị kết xuất lại sổ")
            if not so:
                self.ghi("Sổ chi tiết tài khoản", y, THIEU, "Không thấy sổ chi tiết tài khoản nào")
        else:
            self.ghi("Sổ cái", y, THIEU, "Chưa khai 'so_cai' hoặc 'so_chi_tiet'")
        if k:
            lech, dem = [], 0
            for tk in h.cfg.get("tk_so_chi_tiet", TK_SO):
                cs = (so.get(tk) or {}).get("cs")
                if not cs:
                    continue
                dem += 1
                for ben, i in (("no", 0), ("co", 1)):
                    v = sum(l[ben] for l in k if l["tk"].startswith(tk))
                    if abs(v - cs[i]) > 5:
                        lech.append(f"TK {tk} {'Nợ' if i == 0 else 'Có'}: nhật ký {vn(v)}, sổ {vn(cs[i])}")
            if dem:
                self.ghi("Sổ tài khoản so nhật ký chung", y, LECH if lech else DAT, "; ".join(lech)[:400] or f"{dem} tài khoản khớp phát sinh")

        def so_mua(p):
            ds, tong = tv.doc_so_mua(p)
            if not ds:
                raise ValueError("đọc ra 0 dòng")
            return (ds, tong), f"{len(ds)} dòng" + ("" if tong is not None else ", tệp không có dòng tổng")
        r = self.thu("Sổ chi tiết mua hàng", "so_mua", y, so_mua)
        if r and r[1] is not None:
            self.so_khop("Sổ mua: cộng dòng so dòng tổng", y, "cộng dòng", sum(x["gt"] for x in r[0]), "dòng tổng", r[1])

        def kho(p):
            items, tong = tv.doc_ton_kho(p)
            if not items:
                raise ValueError("đọc ra 0 mặt hàng")
            return (items, tong), f"{len(items)} mặt hàng"
        r = self.thu("Nhập xuất tồn", "ton_kho", y, kho)
        if r and r[1]:
            for ten, j in (("đầu kỳ", 1), ("nhập", 3), ("xuất", 5), ("cuối kỳ", 7)):
                self.so_khop(f"Tồn kho {ten}", y, "cộng mặt hàng", sum(i["so"][j] for i in r[0]), "dòng tổng", r[1][j])

        for tk, ten in (("131", "phải thu"), ("331", "phải trả")):
            def cn(p, tk=tk):
                ds, tong = tv.doc_cong_no(p, tk)
                if not ds:
                    raise ValueError("đọc ra 0 đối tượng")
                return (ds, tong), f"{len(ds)} đối tượng"
            r = self.thu(f"Công nợ {ten}", f"cong_no_{tk}", y, cn)
            if r and r[1]:
                lech = [i for i in range(6) if abs(sum(x["so"][i] for x in r[0]) - r[1][i]) > 5]
                self.ghi(f"Công nợ {ten}: cộng đối tượng so dòng tổng", y, LECH if lech else DAT, f"{6 - len(lech)}/6 cột khớp")
        self.thu("BCTC XML", "bctc", y, lambda p: (tv.doc_bctc(p), "đọc được"))

    @staticmethod
    def _co(s):
        if not s:
            raise ValueError("đọc ra 0 tài khoản (không đúng bố cục sổ cái)")
        return s


def xuat(h, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Kiem_doc"
    ws.append([f"KIỂM ĐỌC NGUỒN - {h.ten} - MST {h.mst} - kỳ {h.ky[0]}-{h.ky[-1]} - {dt.datetime.now():%d/%m/%Y %H:%M}"])
    ws.append(["Nguồn", "Năm", "Trạng thái", "Chi tiết"])
    mau = {DAT: "E2EFDA", LECH: "FFF2CC", LOI: "F4B6B6", THIEU: "E7E6E6"}
    for r in rows:
        ws.append(list(r))
        ws.cell(ws.max_row, 3).fill = PatternFill("solid", fgColor=mau[r[2]])
    for i, w in enumerate((44, 8, 12, 120), 1):
        ws.column_dimensions["ABCD"[i - 1]].width = w
    for row in ws.iter_rows():
        for c in row:
            c.font = Font(name="Times New Roman", size=10, bold=c.row <= 2)
            c.alignment = Alignment(wrap_text=c.row > 1, vertical="top")
    d = h.kq / "_kiem"
    d.mkdir(parents=True, exist_ok=True)
    p = d / f"Kiem_doc_{h.mst}_{dt.datetime.now():%Y%m%d_%H%M%S}.xlsx"
    wb.save(p)
    return p


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cau_hinh")
    ap.add_argument("--khong-ghi", action="store_true")
    a = ap.parse_args(argv)
    h = N.HoSo(a.cau_hinh)
    rows = Kiem(h).chay()
    print(f"{h.ten} - MST {h.mst}")
    for r in rows:
        if r[2] != DAT:
            print(f"  {r[2]:6s} | {r[1]} | {r[0]} | {r[3][:160]}")
    dem = collections.Counter(r[2] for r in rows)
    print("TỔNG:", dict(dem))
    if not a.khong_ghi:
        print("Báo cáo:", xuat(h, rows))
    return 1 if dem[LOI] else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
