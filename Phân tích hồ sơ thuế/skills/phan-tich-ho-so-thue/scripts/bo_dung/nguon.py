"""Đọc dữ liệu của ĐÚNG MỘT hồ sơ theo cau_hinh_ho_so.json. Không có số liệu viết sẵn, không giữ gì giữa các hồ sơ.

Nguồn thiếu thì ghi vào `self.thieu` (hiện trên kết quả), không thay bằng 0 giả hay số của hồ sơ khác.
"""
import collections
import datetime as dt
import json
import re
import sys
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl

sys.dont_write_bytecode = True
SKILLS = Path(__file__).resolve().parents[3]
sys.path.insert(0, str(SKILLS / "kiem-tra-cong-ho-so" / "scripts"))
sys.path.insert(0, str(SKILLS / "nhat-ky-chung-chuan-hoa" / "scripts"))
import thu_vien as tv  # noqa: E402
from nkc import doc_nkc  # noqa: E402

TRA_TIEN = ("111", "112", "331")


class SaiHoSo(SystemExit):
    pass


def loc_so(v):
    return v if isinstance(v, (int, float)) else 0


class HoSo:
    def __init__(self, cfg_path):
        self.path = Path(cfg_path).resolve()
        self.cfg = json.loads(self.path.read_text(encoding="utf-8-sig"))
        self.mst, self.ten = str(self.cfg["mst"]).strip(), self.cfg["ten"].strip()
        if not re.fullmatch(r"\d{10}(-?\d{3})?", self.mst) or self.ten.startswith("<"):
            raise SaiHoSo("Tệp cấu hình chưa điền MST hoặc tên người nộp thuế")
        self.ky = sorted(int(y) for y in self.cfg["ky"])
        self.goc = Path(self.cfg["thu_muc_ho_so"])
        if not self.goc.is_dir():
            raise SaiHoSo(f"Không thấy thư mục hồ sơ: {self.goc}")
        kq = Path(self.cfg.get("thu_muc_ket_qua", "."))
        self.kq = kq if kq.is_absolute() else (self.path.parent / kq).resolve()
        self.nguon = self.cfg["nguon"]
        self.tc = self.cfg.get("boc_tach", {})
        self.thieu = []

    # ------------------------------------------------------------ tệp
    def tep(self, key, nam=None, nhieu=False, bat_buoc=False):
        mau = self.nguon.get(key)
        if isinstance(mau, dict):
            mau = mau.get(str(nam))
        ra = tv.tim(self.goc, mau.replace("{nam}", str(nam or "")), nhieu) if mau else ([] if nhieu else None)
        if not ra:
            if bat_buoc:
                raise SaiHoSo(f"Thiếu nguồn bắt buộc '{key}' {nam or ''}: khai lại trong tệp cấu hình")
            self.thieu.append(f"{key} {nam or ''}".strip())
        return ra

    def tep_kq(self, key):
        ten = self.cfg.get("tep_ket_qua", {}).get(key)
        p = self.kq / ten if ten else None
        if not p or not p.is_file():
            raise SaiHoSo(f"Thiếu tệp kết quả '{key}' trong {self.kq}")
        if self.mst not in p.name:
            raise SaiHoSo(f"Tên tệp {p.name} không chứa MST {self.mst}: có thể là tệp của công ty khác")
        return p

    def kiem_dung_ho_so(self):
        """Chặn lẫn hồ sơ: MST trong tờ khai XML phải là MST của cấu hình."""
        ds = self.tep("to_khai_xml", nhieu=True, bat_buoc=True)
        thay = set()
        for p in ds:
            for e in ET.parse(p).getroot().iter():
                if e.tag.split("}")[-1] == "mst" and e.text:
                    thay.add(e.text.strip())
                    break
        la = {m for m in thay if tv.mst(m) != tv.mst(self.mst)}
        if la or not thay:
            raise SaiHoSo(f"Tờ khai trong thư mục hồ sơ có MST {sorted(la) or 'không đọc được'}, khác {self.mst}")

    # ------------------------------------------------------------ sổ sách
    def nkc(self):
        """Sổ nhật ký chung các năm. Khai {năm: mẫu} mà bỏ năm nào thì năm đó ghi thiếu sổ, không dừng (công ty chưa nộp sổ năm đó)."""
        ra, mau = [], self.nguon.get("nkc")
        self.nam_nkc = set()
        for y in self.ky:
            if not mau or (isinstance(mau, dict) and str(y) not in mau):  # không khai: công ty chưa nộp sổ năm đó
                self.thieu.append(f"nkc {y}")
                continue
            ra += sua_doi_ung(tach_phieu_lap([dict(l, y=y) for l in doc_nkc(self.tep("nkc", y, bat_buoc=True)) if l["gs"].year == y]))
            self.nam_nkc.add(y)
        return ra

    def so_cai(self):
        """Sổ cái tổng hợp; công ty chỉ xuất sổ chi tiết từng tài khoản thì khai `so_chi_tiet` (mẫu có {nam} và {tk})."""
        if "so_cai" in self.nguon:
            return {y: tv.doc_so_cai(self.tep("so_cai", y, bat_buoc=True)) for y in self.ky}
        mau = self.nguon.get("so_chi_tiet")
        if not mau:
            raise SaiHoSo("Cần khai 'so_cai' hoặc 'so_chi_tiet' trong tệp cấu hình")
        ra = {}
        for y in self.ky:
            ra[y] = {}
            for tk in self.cfg.get("tk_so_chi_tiet", ["156", "152", "154", "621", "635"]):
                p = tv.tim(self.goc, mau.replace("{nam}", str(y)).replace("{tk}", tk))
                if p:
                    ra[y].update(tv.doc_so_chi_tiet(p, tk))
            if not ra[y]:
                raise SaiHoSo(f"Không đọc được sổ chi tiết tài khoản nào của năm {y}")
        return ra

    def hoa_don_mua(self):
        """Hóa đơn mua: bảng kê của công ty (cơ sở khấu trừ) nếu có, nếu không thì HĐĐT. Tên người bán lấy từ HĐĐT."""
        hddt = []
        p = self.tep("hddt_mua")
        if p:
            hddt = tv.doc_hddt(p, self.ky)[0]
        ps = self.tep("bang_ke", nhieu=True)
        bk = tv.doc_bang_ke(ps, self.ky) if ps else []
        return hddt, bk

    def so_mua(self, ten_mst):
        ra = []
        for y in self.ky:
            p = self.tep("so_mua", y)
            if not p:
                continue
            rows = tv.cac_sheet(p)[0][1]
            h = next(i for i, r in enumerate(rows[:30]) if any(tv.chuan(c) == "mã hàng" for c in r))
            H = rows[h]
            c = {k: tv.cot(H, v) for k, v in dict(ngay="Ngày hóa đơn", ghi="Ngày hạch toán", ct="Số chứng từ", so="Số hóa đơn", mst="Mã số thuế",
                                                 ncc="Tên nhà cung cấp", ma="Mã hàng", ten="Tên hàng", gt="Giá trị mua", ck="Chiết khấu",
                                                 tra="Giá trị trả lại", giam="Giá trị giảm giá").items()}
            for r in rows[h + 1:]:
                if not tv.ngay(r[c["ghi"]]):
                    continue
                v = lambda k: tv.so_tien(r[c[k]]) if c[k] is not None else 0
                ncc = tv.chu(r[c["ncc"]])
                m = tv.mst(r[c["mst"]]) or ten_mst.get(tv.ten_chuan(ncc), "")
                ra.append(dict(y=y, so=tv.chu(r[c["ct"]]), hd=tv.chu(r[c["so"]]), mst=m, thieu_mst=not tv.mst(r[c["mst"]]), ncc=ncc,
                               ghi=tv.ngay(r[c["ghi"]]), ngay=tv.ngay(r[c["ngay"]]), ten=tv.chu(r[c["ten"]]), gt=v("gt") - v("ck") - v("tra") - v("giam")))
        return ra

    def chi_phi_do_dang(self):
        """[(hợp đồng, khách hàng, chi phí chưa nghiệm thu)] từ bảng tổng hợp chi phí năm cuối, nếu có."""
        if "chi_phi" not in self.nguon:
            self.thieu.append("chi_phi (bảng tổng hợp chi phí theo hợp đồng): chưa khai, không lập câu dở dang")
        p = self.tep("chi_phi", self.ky[-1]) if "chi_phi" in self.nguon else None
        if not p:
            return []
        rows = tv.cac_sheet(p)[0][1]
        h = next(i for i, r in enumerate(rows[:30]) if any(tv.chuan(c) == "số hợp đồng" for c in r))
        H = rows[h]
        a, b, c = tv.cot(H, "Số hợp đồng"), tv.cot(H, "Khách hàng"), tv.cot(H, "Số chưa nghiệm thu")
        ra = {}
        for r in rows[h + 1:]:
            ma = tv.chu(r[a])
            if ma and not re.match(r"[\d.,]+ ?$", ma) and tv.so_tien(r[c]) > 0:
                ra[ma] = (ma, tv.chu(r[b]), tv.so_tien(r[c]))
        return list(ra.values())

    # ------------------------------------------------------------ bảng đã lập ở KQ2 (bố cục chuẩn)
    def _mo(self, key):
        wb = openpyxl.load_workbook(self.tep_kq(key), read_only=True, data_only=True)
        dau = " ".join(str(x) for ws in wb.worksheets[:3] for r in ws.iter_rows(max_row=4, values_only=True) for x in r if x)
        if self.mst not in dau:
            raise SaiHoSo(f"Nội dung {key} không ghi MST {self.mst}")
        return wb

    def _bang(self, wb, sheet, cot_bat_buoc, ten_nguon):
        """Các dòng dữ liệu (dict theo tiêu đề) sau dòng tiêu đề có đủ cot_bat_buoc, đến dòng không còn dữ liệu."""
        if sheet not in wb.sheetnames:
            self.thieu.append(f"{ten_nguon}: không có sheet {sheet}")
            return []
        rows = list(wb[sheet].iter_rows(values_only=True))
        for i, r in enumerate(rows):
            ten = [str(x).strip() if x else "" for x in r]
            if all(any(t.startswith(c) for t in ten) for c in cot_bat_buoc):
                break
        else:
            self.thieu.append(f"{ten_nguon}: không thấy bảng có cột {', '.join(cot_bat_buoc)}")
            return []
        ra = []
        for r in rows[i + 1:]:
            if isinstance(r[0], (int, float)):
                d = {}
                for t, v in zip(ten, r):
                    d.setdefault(t, v)
                d["_"] = r
                ra.append(d)
            elif ra:
                break
        return ra

    def tu_kq2(self):
        k1, k2 = self._mo("kq2_1"), self._mo("kq2_2")
        o = dict(
            bao_hiem=self._bang(k1, "KQ2_TNCN_LD2", ("Dấu hiệu", "Bảo hiểm được trừ"), "phụ lục 05 không bảo hiểm, không khấu trừ"),
            dinh_danh=self._bang(k1, "KQ2_TNCN_LD2", ("Họ và tên (quyết toán)", "Nội dung sai lệch"), "định danh lao động"),
            hop_dong=self._bang(k2, "KQ2_511_632", ("Mã hợp đồng", "Trạng thái ghép"), "đối chiếu 511-632"),
            khong_qua_kho=self._bang(k2, "KQ2_NhapKho_HoaDon", ("TK ghi Nợ", "Mặt hàng"), "mua không qua kho"),
            phai_tra=self._bang(k2, "KQ2_CongNo_DoiTuong", ("Mã đối tượng", "Dư Có cuối năm", "PS Có - "), "công nợ phải trả"),
            phai_thu=self._bang(k2, "KQ2_CongNo_DoiTuong", ("Mã đối tượng", "Dư Có cuối năm", "PS Nợ - HĐĐT"), "công nợ phải thu"),
        )
        o["ncc_trang_thai"] = self._ncc_trang_thai(k1)
        return o

    def _ncc_trang_thai(self, wb):
        if "KQ2_NCC_mua_vao" not in wb.sheetnames:
            self.thieu.append("trạng thái người bán: không có sheet KQ2_NCC_mua_vao")
            return {}
        rows = list(wb["KQ2_NCC_mua_vao"].iter_rows(values_only=True))
        i = next((i for i, r in enumerate(rows) if r[:2] == ("STT", "MST") and "Ngày đổi trạng thái" in [str(x) for x in r]), None)
        if i is None:
            self.thieu.append("trạng thái người bán: không thấy bảng chi tiết theo trạng thái")
            return {}
        ten_tt = [str(x or "") for x in rows[i]]
        ra = {}
        for r in rows[i + 1:]:  # bố cục có hay không có dòng tiêu đề phụ
            if isinstance(r[0], int):
                cot = next((c for c in range(6, len(r)) if isinstance(r[c], (int, float)) and r[c]), None)
                trang_thai = next((ten_tt[c] for c in range(cot, 5, -1) if ten_tt[c]), "").removesuffix(" - Giá trị") if cot else ""
                ra[tv.mst(r[1])] = dict(ten=r[2], trang_thai=trang_thai, ngay=r[4])
            elif ra:
                break
        return ra


def tach_phieu_lap(dong):
    """Số phiếu (PC01, PT01, PKT.001...) đánh lại mỗi tháng thì thêm ngày vào số, để không cộng nhiều tháng thành một chứng từ."""
    ngay = collections.defaultdict(set)
    for l in dong:
        ngay[l["ct"]].add(l["gs"])
    lap = {c for c, v in ngay.items() if len(v) > 1 and re.match(r"[A-Za-z]{2,4}\W?\d", str(c))}
    for l in dong:
        if l["ct"] in lap:
            l["ct"] = f"{l['ct']} ({l['gs']:%d/%m})"
    return dong


def sua_doi_ung(dong):
    """Sổ ghi cột đối ứng trùng chính tài khoản của dòng (lỗi kết xuất): lấy lại từ sổ tài khoản bên kia, cùng chứng từ, cùng ngày."""
    theo = collections.defaultdict(list)
    for l in dong:
        theo[(l["ct"], l["gs"])].append(l)
    for l in dong:
        if not l["du"] or l["du"][:3] != l["tk"][:3]:
            continue
        ben, kia = ("no", "co") if l["no"] else ("co", "no")
        ung = [x for x in theo[(l["ct"], l["gs"])] if x["tk"][:3] != l["tk"][:3] and x["du"][:3] == l["tk"][:3] and x[kia]]
        dung = [x for x in ung if abs(x[kia] - l[ben]) <= 1] or ung
        if len({x["tk"] for x in dung}) == 1:
            l["du"] = dung[0]["tk"]
    return dong


def tach_tai_khoan(nkc):
    """{(năm, chứng từ): {tài khoản Nợ: tiền}} lấy từ vế Có tiền mặt, ngân hàng, phải trả (bỏ thuế 133)."""
    ra = collections.defaultdict(lambda: collections.defaultdict(float))
    for l in nkc:
        if l["co"] and l["tk"][:3] in TRA_TIEN and l["du"][:3] not in ("133",) + TRA_TIEN:
            ra[(l["y"], l["ct"])][l["du"]] += l["co"]
    return ra


def nguong_ngay(tc, ngay):
    """Ngưỡng thanh toán không dùng tiền mặt theo ngày (mặc định 20 triệu; 5 triệu từ 01/07/2025)."""
    muc = 20_000_000
    for tu, v in tc.get("nguong_tien_mat", [["2025-07-01", 5_000_000]]):
        if ngay >= dt.date.fromisoformat(tu):
            muc = v
    return muc


def chi_tien_mat(nkc, tc):
    """Phiếu chi tiền mặt đạt ngưỡng: [dict(y, ct, ngay, nd, tong, thue, du)]. Bỏ nộp tiền vào ngân hàng.

    Phần chi lương, bảo hiểm (334, 338) trong phiếu gộp không tính vào tổng và ngưỡng: không phải mua hàng, đã hỏi ở câu lương."""
    ph = {}
    for l in nkc:
        if l["tk"].startswith("111") and l["co"] and not l["du"].startswith(("112", "111", "334", "338")):
            p = ph.setdefault((l["y"], l["ct"]), dict(y=l["y"], ct=l["ct"], ngay=l["gs"], nd=l["dg"], tong=0, thue=0, du=collections.defaultdict(float)))
            p["tong"] += l["co"]
            if l["du"].startswith("133"):
                p["thue"] += l["co"]
            else:
                p["du"][l["du"]] += l["co"]
    return [p for p in ph.values() if p["tong"] >= nguong_ngay(tc, p["ngay"])]


def cum_cung_ngay(hoa_don, tc):
    """Cụm từ 2 hóa đơn cùng ngày, cùng người bán, tổng thanh toán đạt ngưỡng."""
    g = collections.defaultdict(list)
    for x in hoa_don:
        if x["mst"] and x["ngay"]:
            g[(x["mst"], x["ngay"])].append(x)
    ra = []
    for (m, ngay), ds in g.items():
        gt, thue = sum(x["gt"] for x in ds), sum(x.get("thue", 0) for x in ds)
        if len(ds) >= 2 and gt + thue >= nguong_ngay(tc, ngay):
            ra.append(dict(mst=m, ngay=ngay, n=len(ds), gt=gt, thue=thue))
    return sorted(ra, key=lambda c: (c["ngay"], c["mst"]))
