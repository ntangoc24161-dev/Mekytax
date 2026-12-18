"""Phần dùng chung cho bộ dựng KQ2. Không có số liệu của công ty nào ở đây; mọi thứ đọc theo cau_hinh_ho_so.json."""
import collections
import datetime as dt
import sys
from copy import copy
from functools import cached_property
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

sys.dont_write_bytecode = True
BRAIN = Path(__file__).resolve().parents[3]
sys.path.insert(0, str(Path(__file__).resolve().parent))
for _p in ("phan-tich-ho-so-thue/scripts/bo_dung", "giai-doan-1-kiem-ke-danh-gia/scripts", "tong-hop-hddt-bang-ke-4-sheet/scripts"):
    sys.path.insert(0, str(BRAIN / "skills" / _p))
import lap_kq1 as K1  # noqa: E402
import nguon as N  # noqa: E402
import tong_hop_bang_ke as TH  # noqa: E402
import da_nguon as DN  # noqa: E402
import danh_ba as DB  # noqa: E402

tv = N.tv
MAU = K1.MAU
MONEY = "#,##0;-#,##0;0"
NA = "Chưa đủ nguồn"
tag = tv.tag


def so(v):
    try:
        return float(v or 0)
    except ValueError:
        return 0.0


def quy(d):
    return (d.month - 1) // 3 + 1


class DuLieu:
    def __init__(self, cfg):
        self.h = N.HoSo(cfg)
        self.h.kiem_dung_ho_so()
        self.ky = self.h.ky
        if len(self.ky) > 10 or self.ky[0] < 2016 or self.ky[-1] > 2025:
            raise SystemExit("Bộ dựng KQ2 nhận tối đa 10 năm trong khoảng 2016-2025")
        self.ghi_chu = []  # điều chưa làm được, in ra cuối

    @cached_property
    def sua_mst(self):
        """MST ghi sai trên bảng kê, hóa đơn: MST đúng do cán bộ xác định (không sửa dữ liệu gốc)."""
        return DB.doc_sua_mst(self.h.goc, lambda v: tv.mst(TH.bt6(v)))

    def _mst(self, v):
        m = tv.mst(TH.bt6(v))
        return tv.mst(TH.bt6(self.sua_mst[m])) if m in self.sua_mst else m

    def _mst_hien(self, v):
        m = tv.mst(TH.bt6(v))
        return self.sua_mst.get(m, TH.bt6(v))  # giữ đúng chuỗi cán bộ ghi (số căn cước 12 số)

    @cached_property
    def hddt(self):
        ra = []
        for x in K1.in01(self.h):
            if x["Tinh_vao_tong"] != "Có":
                continue
            ra.append(dict(chieu=x["Chieu"], nam=x["Nam"], ngay=x["Ngay_HD"], so=tv.so_hd(x["So_HD"]), mst=self._mst(x["MST_DoiTac_chuan"]),
                           mst_hien=self._mst_hien(x["MST_DoiTac_chuan"]), ten=x["Ten_NB"] if x["Chieu"] == "MUA" else x["Ten_NM"], hang=x["Mat_hang"],
                           gt=x["GT_chua_thue"] or x["Tong_TT"], thue=x["Thue_GTGT"], tt=x["Tong_TT"]))
        return ra

    @cached_property
    def bang_ke(self):
        return [dict(chieu=x["Chieu"], nam=x["Nam"], ngay=x["Ngay_HD"], so=x["So_HD"], mst=self._mst(x["MST_chuan"]), mst_hien=self._mst_hien(x["MST_chuan"]),
                     ten=x["Ten_DoiTac"] or "", gt=x["GT_chua_thue"], thue=x["Thue_GTGT"], tt=x["GT_chua_thue"] + x["Thue_GTGT"]) for x in K1.in02(self.h)]

    def co_so(self, chieu):
        """Cơ sở hóa đơn theo đối tác: HĐĐT; chiều MUA cộng thêm hóa đơn chỉ có trên bảng kê (xét từng hóa đơn).
        Cấu hình `co_so_mua: "bang_ke"` khi muốn lấy riêng bảng kê."""
        if self.h.cfg.get("co_so_mua") == "bang_ke":
            return [x for x in self.bang_ke if x["chieu"] == chieu]
        ds = [x for x in self.hddt if x["chieu"] == chieu]
        return ds + self.mua_chi_bang_ke if chieu == "MUA" else ds

    @cached_property
    def mua_chi_bang_ke(self):
        """Dòng bảng kê mua vào của hóa đơn không có trên HĐĐT. Bỏ: hóa đơn đã hủy, bị thay thế; hóa đơn đã có trên HĐĐT
        nhưng bảng kê ghi MST khác (cùng số, ngày, tiền) để không cộng hai lần."""
        hd = [x for x in self.hddt if x["chieu"] == "MUA"]
        co = {(x["mst"], x["so"], x["nam"]) for x in hd}
        tien = {(x["so"], x["ngay"], round(x["gt"])) for x in hd}
        huy = {(tv.so_hd(x["So_HD"]), self._mst(x["MST_DoiTac_chuan"]), x["Ngay_HD"])
               for x in K1.in01(self.h) if x["Chieu"] == "MUA" and x["Tinh_vao_tong"] != "Có"}
        nhom = collections.defaultdict(list)
        for x in self.bang_ke:
            if x["chieu"] == "MUA":
                nhom[(x["mst"], tv.so_hd(x["so"]), x["ngay"])].append(x)
        ra = []
        for (mst, so, ngay), dong in nhom.items():
            if (mst, so, dong[0]["nam"]) in co or (so, mst, ngay) in huy or (so, ngay, round(sum(x["gt"] for x in dong))) in tien:
                continue
            ra += [dict(x, so=so) for x in dong]
        return ra

    @cached_property
    def ten_co_so(self):
        return "bảng kê" if self.h.cfg.get("co_so_mua") == "bang_ke" else "HĐĐT"

    @cached_property
    def so_tk(self):
        """{năm: {tài khoản: số dư, phát sinh}} từ sổ chi tiết hoặc sổ cái; năm không có sổ thì để trống."""
        ra = {}
        for y in self.ky:
            ra[y] = {}
            if "so_cai" in self.h.nguon:
                sc_mau = self.h.nguon["so_cai"]
                p_sc = self.h.tep("so_cai", y, bat_buoc=not isinstance(sc_mau, dict)) if (not isinstance(sc_mau, dict) or str(y) in sc_mau) else None
                if p_sc:
                    ra[y] = tv.doc_so_cai(p_sc)
                    continue
            mau_raw = self.h.nguon.get("so_chi_tiet", "")
            mau = mau_raw.get(str(y), "") if isinstance(mau_raw, dict) else mau_raw
            for tk in self.h.cfg.get("tk_so_chi_tiet", ["156", "152", "154", "621", "635"]):
                p = tv.tim(self.h.goc, mau.replace("{nam}", str(y)).replace("{tk}", tk)) if mau else None
                if p:
                    ra[y].update(tv.doc_so_chi_tiet(p, tk))
        return ra

    def ps_nkc(self, y, tk, ben="no"):
        return sum(l[ben] for l in self.nkc if l["y"] == y and l["tk"].startswith(tk) and not l["du"].startswith("911"))

    @cached_property
    def to_khai_gtgt(self):
        return tv.doc_to_khai_gtgt(self.h.tep("to_khai_xml", nhieu=True, bat_buoc=True))

    @cached_property
    def nkc(self):
        return self.h.nkc()

    @cached_property
    def nam_nkc(self):
        """Năm có sổ nhật ký chung. Năm không có: ô để trống, không ghi 0."""
        self.nkc  # noqa: B018 (đọc sổ để biết năm)
        return self.h.nam_nkc

    @cached_property
    def bctc(self):
        """{năm: (CĐKT cuối năm, KQKD)} theo mã số, lấy từ tệp khai ở nguon.bctc."""
        ra = {}
        for y in self.ky:
            p = self.h.tep("bctc", y)
            if not p:
                continue
            t = K1.parse_xml(p)
            if t is None or K1.nam_cua(t) != y:
                raise SystemExit(f"BCTC khai cho năm {y} không đọc được hoặc khác năm: {p.name}")
            doi = lambda d: {str(k).replace("ct", "").zfill(2): so(v) for k, v in d.items()}
            ra[y] = (doi(t.bctc_cdkt_cuoi), doi(t.bctc_kqkd))
        return ra

    def bc(self, y, loai, ma):
        return self.bctc.get(y, ({}, {}))[0 if loai == "CDKT" else 1].get(ma)

    @cached_property
    def to_khai_nam(self):
        """{(mã tờ khai, năm): (số lần, gốc XML, tên tệp)} của bản có số lần cao nhất."""
        ra = {}
        for p in self.h.tep("to_khai_xml", nhieu=True, bat_buoc=True):
            goc = ET.parse(p).getroot()
            info = {tag(e): (e.text or "").strip() for e in goc.iter() if tag(e) in ("maTKhai", "kyKKhai", "soLan")}
            if info.get("kyKKhai", "").isdigit():
                k, lan = (info.get("maTKhai"), int(info["kyKKhai"])), int(info.get("soLan") or 0)
                if k not in ra or (lan, p.name) > (ra[k][0], ra[k][2]):
                    ra[k] = (lan, goc, p.name)
        return ra

    def qtt_tncn(self, y):
        """Quyết toán TNCN nộp sau cùng năm y (mã 953 TT80 hoặc 395 TT92)."""
        return self.to_khai_nam.get(("953", y)) or self.to_khai_nam.get(("395", y))

    def nld(self, y):
        """Người lao động trên phụ lục 05-1, 05-2 của quyết toán TNCN nộp sau cùng năm y: [dict(ten, mst, cccd, tnct, uq, bk)]."""
        k = self.qtt_tncn(y)
        if not k:
            return []
        _, ds = K1.nld_tncn(k[1])
        return [dict(ten=x["Ho_ten"], mst=x.get("MST_CN") or "", cccd=x.get("CCCD") or "", tnct=x.get("Tong_TNCT") or 0.0,
                     uq=x.get("Ghi_chu") == "Ủy quyền quyết toán thay", bk=x["Nguon_BK"]) for x in ds]

    @cached_property
    def da_nguon(self):
        """{năm: da_nguon.phan_tich(...)} cho năm có tệp tra cứu thu nhập nhiều nơi (nguồn "tncn_da_nguon"). Không khai nguồn: {}."""
        if not self.h.nguon.get("tncn_da_nguon"):
            return {}
        ra = {}
        for y in self.ky:
            p = self.h.tep("tncn_da_nguon", nam=y)
            if not p:
                continue
            rows = tv.cac_sheet(p)[0][1]
            ra[y] = DN.phan_tich(DN.doc_tra_cuu(rows), self.nld(y), self.h.mst)
        return ra

    def doanh_thu_tndn(self, y):
        """Chỉ tiêu doanh thu trên phụ lục 03-1A của tờ khai TNDN nộp sau cùng ([04] TT80 hoặc [01] TT156)."""
        for (ma, nam), (_, goc, _) in sorted(self.to_khai_nam.items(), reverse=True):
            if nam != y or ma not in ("892", "03"):
                continue
            for pl_tag, ct_tag in (("PLuc_03_1A_TNDN", "ct04"), ("PL03_1A_TNDN", "ct01")):
                pl = next((e for e in goc.iter() if tag(e) == pl_tag), None)
                if pl is not None:
                    v = next((x.text for x in pl.iter() if tag(x) == ct_tag), None)
                    if v:
                        return so(v)
        return None

    def cong_no(self, tk, y):
        """(đối tượng, tổng) từ bảng tổng hợp công nợ; None nếu không có tệp."""
        p = self.h.tep(f"cong_no_{tk}", y)
        if not p:
            return None
        ds, tong = tv.doc_cong_no(p, tk)
        if tong is None:
            tong = [sum(x["so"][i] for x in ds) for i in range(6)]
        for i in (2, 3):
            if abs(sum(x["so"][i] for x in ds) - tong[i]) > 5:
                raise SystemExit(f"Công nợ {tk} năm {y}: cộng đối tượng khác dòng tổng")
        return ds, tong

    @cached_property
    def danh_ba(self):
        """{MST: {tên cột: giá trị}} gộp từ mọi tệp danh bạ của hồ sơ (tệp mới hơn thắng); None nếu không có."""
        mau = self.h.nguon.get("danh_ba")
        khai = tv.tim(self.h.goc, mau) if mau else None
        ra, self.nhat_ky_danh_ba = DB.doc(self.h.goc, khai, lambda v: tv.mst(TH.bt6(v)))
        if not ra:
            self.ghi_chu.append("Không có danh bạ trạng thái NNT")
            return None
        return ra

    @cached_property
    def trang_thai_tam(self):
        """Trạng thái cán bộ nhập tạm cho người bán chưa có trong danh bạ; chỉ dùng cho tệp nội bộ."""
        return DB.doc_tam(self.h.goc, self.h.mst, lambda v: tv.mst(TH.bt6(v)))

    @cached_property
    def f0(self):
        ra, ngay = TH.so_f0(self.h)
        self.ngay_f0 = ngay
        return ra


# ------------------------------------------------------------------ ghi ô
def put(ws, ref, v, fmt=None):
    c = ws[ref]
    c.value = v
    if fmt:
        c.number_format = fmt
    elif isinstance(v, (dt.date, dt.datetime)):
        c.number_format = "dd/mm/yyyy"
    elif isinstance(v, (int, float)) and not isinstance(v, bool):
        c.number_format = MONEY
    f = c.font
    c.font = Font(name="Times New Roman", size=f.size or 11, bold=f.bold, italic=f.italic, color=copy(f.color))
    return c


def hang(ws, r, vals, cot="ABCDEFGHIJKLMN", dang=None, ke=True):
    """Ghi một dòng; None thì giữ nguyên ô (để công thức của mẫu)."""
    canh = Side(style="thin", color="BFBFBF")
    for i, v in enumerate(vals):
        if v is None:
            continue
        c = put(ws, f"{cot[i]}{r}", v, (dang or {}).get(cot[i]))
        if ke:
            c.border = Border(left=canh, right=canh, top=canh, bottom=canh)


def tieu_de(ws, r, text, cot=None):
    if text:
        ws.cell(r, 1, text).font = Font(name="Times New Roman", size=11, bold=True)
    for i, h in enumerate(cot or [], 1):
        c = ws.cell(r + 1, i, h)
        c.font = Font(name="Times New Roman", size=11, bold=True)
        c.fill = PatternFill("solid", fgColor="D9E1F2")
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")


def ghi_chu(ws, ref, text):
    c = ws[ref]
    c.value = text
    c.font = Font(name="Times New Roman", size=10, italic=True)
    c.alignment = Alignment(wrap_text=False, vertical="top")


def xoa_tu(ws, tu):
    """Xóa mọi nội dung, định dạng, ô gộp từ dòng `tu` trở xuống để ghi lại các phần xếp chồng."""
    for m in [m for m in ws.merged_cells.ranges if m.max_row >= tu]:
        ws.unmerge_cells(str(m))
    if ws.max_row >= tu:
        ws.delete_rows(tu, ws.max_row - tu + 1)


def thay_vung(wb, doi):
    """Đổi vùng trong công thức tổng hợp: {chuỗi cũ: chuỗi mới}."""
    ws = wb["KQ2_Tong_hop_co"]
    da = collections.Counter()
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                s = c.value
                for a, z in doi.items():
                    if a in s:
                        da[a] += 1
                        s = s.replace(a, z)
                c.value = s
    return da


def dau_trang(wb, d, ver):
    h, today = d.h, dt.date.today().strftime("%d/%m/%Y")
    ky = f"{d.ky[0]}-{d.ky[-1]}"
    mp = {"[MST]": h.mst, "[KY]": ky, "[NGAY]": today, "[NGÀY]": today, "[TÊN DOANH NGHIỆP]": h.ten, "[TEN DOANH NGHIEP]": h.ten,
          "[Đủ | Một phần | Chưa có]": "Một phần", "Phiên bản KQ: v1": f"Phiên bản KQ: {ver}", "Phiên bản kết quả: v1": f"Phiên bản kết quả: {ver}"}
    for ws in wb.worksheets:
        for row in ws.iter_rows(max_row=6):
            for c in row:
                if isinstance(c.value, str) and not c.value.startswith("="):
                    s = c.value
                    for a, z in mp.items():
                        s = s.replace(a, z)
                    c.value = s


def mo_mau(ten):
    return openpyxl.load_workbook(MAU / f"{ten}.xlsx")
